import prisma from "../db.server";
import { getPreorderLocationSettings, locationForMarket } from "./preorder-locations.server";
import {
  getOfflineToken,
  releaseOrderPreorderHolds,
  addOrderTags,
  removeOrderTags,
  holdOrderOpenFulfillmentOrders,
  resplitHeldOrderPreorderLines,
  holdAllReservedPreorderLines,
} from "./preorder-fulfillment.server";
import { getPreorderCombineWindowDays } from "./preorder-storefront-settings.server";
import type { PreorderMarket } from "./preorder-rules.server";
import { readVariantShelf } from "./preorder-shelf.server";

const numericVariant = (v: string) => String(v ?? "").split("/").pop()?.replace(/[^0-9]/g, "") ?? "";

// Backfill for the "combine mixed orders" feature: hold the in-stock items of
// EXISTING open pre-order orders (whose pre-order is due within the combine
// window) so they ship together when the batch lands. Idempotent — an order
// whose in-stock lines are already held (no OPEN fulfilment orders) is a no-op,
// and shipped lines (CLOSED) are never touched. The existing stock-aware
// release then releases everything when the inventory is loaded into Shopify.
export async function combineExistingPreorderOrders(): Promise<{ scannedOrders: number; heldOrders: number; errors: number; skippedNoScope: boolean; windowDays: number }> {
  const windowDays = await getPreorderCombineWindowDays();
  if (windowDays <= 0) return { scannedOrders: 0, heldOrders: 0, errors: 0, skippedNoScope: false, windowDays };
  const pending = await prisma.preorderReservation.findMany({
    where: { status: "reserved", readyAt: null },
    select: { shop: true, shopifyOrderId: true, expectedShipDate: true },
  });
  // Earliest promised dispatch per (shop, order).
  const orders = new Map<string, { shop: string; orderId: string; earliest: number | null }>();
  for (const r of pending) {
    if (!r.shopifyOrderId) continue;
    const key = `${r.shop}::${r.shopifyOrderId}`;
    const t = r.expectedShipDate ? new Date(r.expectedShipDate).getTime() : NaN;
    const cur = orders.get(key) ?? { shop: r.shop, orderId: r.shopifyOrderId, earliest: null };
    if (Number.isFinite(t) && (cur.earliest === null || t < cur.earliest)) cur.earliest = t;
    orders.set(key, cur);
  }
  const cutoff = Date.now() + windowDays * 86400000;
  const tokenByShop = new Map<string, string | null>();
  let scannedOrders = 0, heldOrders = 0, errors = 0, skippedNoScope = false;
  for (const { shop, orderId, earliest } of orders.values()) {
    if (earliest === null || earliest > cutoff) continue; // not due within the window
    scannedOrders += 1;
    if (!tokenByShop.has(shop)) tokenByShop.set(shop, await getOfflineToken(shop));
    const token = tokenByShop.get(shop);
    if (!token) { skippedNoScope = true; continue; }
    try {
      const held = await holdOrderOpenFulfillmentOrders(shop, token, orderId, "Held to ship with the pre-order item in this order (combine window)");
      if (held > 0) {
        await addOrderTags(shop, token, orderId, ["pre-order-hold"]);
        heldOrders += 1;
        console.log(`[preorder combine backfill] ${shop} order ${orderId}: held ${held} in-stock fulfilment order(s).`);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (/access denied|not approved|scope/i.test(message)) skippedNoScope = true;
      console.warn(`[preorder combine backfill] ${shop} order ${orderId} failed:`, message);
      errors += 1;
    }
  }
  return { scannedOrders, heldOrders, errors, skippedNoScope, windowDays };
}

// One-off backfill: fix EXISTING held pre-order orders so only the pre-order
// line stays held and the in-stock lines ship now (older orders were held whole).
// Dry-run by default (counts pending pre-order orders); apply does the re-split.
export async function resplitHeldPreorderOrders(opts: { apply?: boolean } = {}): Promise<{ scanned: number; fixed: number; errors: number; skippedNoScope: boolean; applied: boolean; fixedOrders: string[]; errorDetails: Array<{ order: string; error: string }> }> {
  const pending = await prisma.preorderReservation.findMany({
    where: { status: "reserved", readyAt: null },
    select: { shop: true, shopifyOrderId: true, shopifyOrderName: true, shopifyLineItemId: true },
  });
  const byOrder = new Map<string, { shop: string; orderId: string; name: string; lineIds: string[] }>();
  for (const r of pending) {
    if (!r.shopifyOrderId) continue;
    const key = `${r.shop}::${r.shopifyOrderId}`;
    const cur = byOrder.get(key) ?? { shop: r.shop, orderId: r.shopifyOrderId, name: r.shopifyOrderName || r.shopifyOrderId, lineIds: [] };
    if (r.shopifyLineItemId) cur.lineIds.push(r.shopifyLineItemId);
    byOrder.set(key, cur);
  }
  const tokenByShop = new Map<string, string | null>();
  let scanned = 0, fixed = 0, errors = 0, skippedNoScope = false;
  const fixedOrders: string[] = [];
  const errorDetails: Array<{ order: string; error: string }> = [];
  for (const { shop, orderId, name, lineIds } of byOrder.values()) {
    if (!lineIds.length) continue;
    scanned += 1;
    if (!opts.apply) continue;
    if (!tokenByShop.has(shop)) tokenByShop.set(shop, await getOfflineToken(shop));
    const token = tokenByShop.get(shop);
    if (!token) { skippedNoScope = true; continue; }
    try {
      const { changed } = await resplitHeldOrderPreorderLines(shop, token, orderId, lineIds);
      if (changed) { fixed += 1; fixedOrders.push(name); }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (/access denied|not approved|scope/i.test(message)) skippedNoScope = true;
      console.warn(`[preorder resplit] ${shop} order ${orderId} failed:`, message);
      errors += 1;
      errorDetails.push({ order: name, error: message });
    }
  }
  return { scanned, fixed, errors, skippedNoScope, applied: opts.apply === true, fixedOrders, errorDetails };
}

// ─── Shelf sync: the ONE place that decides held vs released ─────────────────
// For every size (variant + market location) that has open pre-order
// reservations, read the shelf (on_hand) and every unshipped order line, then
// apply FIFO: the oldest lines the shelf fully covers SHIP, the rest WAIT.
//   • reservation still held + its line ships → RELEASE the order (only when every
//     held pre-order line of that order ships — never half-ship);
//   • reservation released + its line waits   → RE-HOLD the order;
//   • reservation whose line is no longer unshipped (fulfilled / refunded /
//     removed / cancelled) → close it in the ledger so it stops eating capacity.
// Release and re-hold come from the SAME allocation, so they can never fight.
// Any Shopify read error for a size → that size is skipped (change nothing).
export async function syncPreorderHoldsWithShelf(opts: { orderId?: string; variantNums?: string[] } = {}): Promise<{ releasedOrders: number; reheldOrders: number; closedStale: number; errors: number; skippedNoScope: boolean }> {
  const result = { releasedOrders: 0, reheldOrders: 0, closedStale: 0, errors: 0, skippedNoScope: false };
  // "reserved" = waiting on its batch (counts against batch room).
  // "stock"    = released because a SHELF piece covers it (no longer uses the
  //              batch's room) but not shipped yet — still watched, so it can be
  //              re-held (and re-booked to the batch) if the shelf comes up short.
  const all = await prisma.preorderReservation.findMany({
    where: { status: { in: ["reserved", "stock"] }, releasedAt: null, fulfilledAt: null },
    select: { id: true, shop: true, shopifyOrderId: true, shopifyLineItemId: true, supplierOrderId: true, variantId: true, market: true, quantity: true, readyAt: true, status: true },
  });
  // Event-driven run (one size changed): only that size, plus every other size
  // of the orders it touches, so a multi-size order is still judged whole.
  let open = all;
  if (opts.variantNums?.length) {
    const want = new Set(opts.variantNums.map((v) => numericVariant(v)));
    const orders = new Set(all.filter((r) => want.has(numericVariant(r.variantId))).map((r) => `${r.shop}::${r.shopifyOrderId}`));
    const sizes = new Set(all.filter((r) => orders.has(`${r.shop}::${r.shopifyOrderId}`)).map((r) => numericVariant(r.variantId)));
    open = all.filter((r) => sizes.has(numericVariant(r.variantId)));
  }
  if (!open.length) return result;
  const locations = await getPreorderLocationSettings();
  const tokenByShop = new Map<string, string | null>();

  // Group reservations by size (shop + variant + market).
  const groups = new Map<string, typeof open>();
  for (const r of open) {
    const k = `${r.shop}::${numericVariant(r.variantId)}::${r.market}`;
    const a = groups.get(k) ?? []; a.push(r); groups.set(k, a);
  }

  // lineId → "ships" | "waits" | "gone"
  const verdict = new Map<string, "ships" | "waits" | "gone">();
  for (const rows of groups.values()) {
    // Gentle on Shopify's API limit when many products are on pre-order.
    if (verdict.size) await new Promise((r) => setTimeout(r, 250));
    const { shop, variantId, market } = rows[0];
    if (!tokenByShop.has(shop)) tokenByShop.set(shop, await getOfflineToken(shop));
    const token = tokenByShop.get(shop);
    if (!token) { result.skippedNoScope = true; continue; }
    const locationId = locationForMarket(locations, market as PreorderMarket);
    if (!locationId) continue;
    try {
      const shelf = await readVariantShelf(shop, token, variantId, locationId);
      for (const r of rows) {
        const lid = String(r.shopifyLineItemId ?? "").replace(/[^0-9]/g, "");
        verdict.set(lid, shelf.allocation.get(lid) ?? "gone");
      }
    } catch (error) {
      result.errors += 1;
      console.warn(`[preorder shelf] read failed (${shop} ${variantId}) — size skipped:`, error instanceof Error ? error.message : error);
      for (const r of rows) verdict.delete(String(r.shopifyLineItemId ?? "").replace(/[^0-9]/g, "")); // unknown → untouched
    }
  }

  // Close ledger rows whose line no longer needs shipping. Check the order to
  // tell "shipped" from "refunded/removed/cancelled".
  const gone = open.filter((r) => verdict.get(String(r.shopifyLineItemId).replace(/[^0-9]/g, "")) === "gone");
  for (const r of gone) {
    const token = tokenByShop.get(r.shop);
    if (!token) continue;
    try {
      const state = await readLineState(r.shop, token, r.shopifyOrderId, r.shopifyLineItemId);
      if (state === "unknown") continue;
      await prisma.preorderReservation.update({
        where: { id: r.id },
        data: state === "fulfilled" ? { status: "fulfilled", fulfilledAt: new Date() } : { status: "released", releasedAt: new Date() },
      });
      result.closedStale += 1;
    } catch (error) {
      result.errors += 1;
      console.warn(`[preorder shelf] could not close stale reservation ${r.id}:`, error instanceof Error ? error.message : error);
    }
  }

  // Decide per ORDER.
  const byOrder = new Map<string, typeof open>();
  for (const r of open) {
    if (opts.orderId && r.shopifyOrderId !== opts.orderId) continue;
    const k = `${r.shop}::${r.shopifyOrderId}`;
    const a = byOrder.get(k) ?? []; a.push(r); byOrder.set(k, a);
  }
  for (const rows of byOrder.values()) {
    const { shop, shopifyOrderId: orderId } = rows[0];
    const token = tokenByShop.get(shop);
    if (!token) continue;
    const live = rows.filter((r) => { const v = verdict.get(String(r.shopifyLineItemId).replace(/[^0-9]/g, "")); return v === "ships" || v === "waits"; });
    if (!live.length) continue;
    const anyUnknown = rows.some((r) => !verdict.has(String(r.shopifyLineItemId).replace(/[^0-9]/g, "")));
    const held = live.filter((r) => !r.readyAt);
    const released = live.filter((r) => r.readyAt);
    const allShip = live.every((r) => verdict.get(String(r.shopifyLineItemId).replace(/[^0-9]/g, "")) === "ships");
    const readyTags = Array.from(new Set(live.map((r) => `pre-order-ready-batch-${r.supplierOrderId}`)));
    try {
      // Older releases (before this change) kept status "reserved" and kept
      // using batch room. If their piece is on the shelf, move them to "stock".
      const legacy = released.filter((r) => r.status === "reserved" && verdict.get(String(r.shopifyLineItemId).replace(/[^0-9]/g, "")) === "ships");
      if (legacy.length && !held.length) {
        await prisma.preorderReservation.updateMany({ where: { id: { in: legacy.map((r) => r.id) } }, data: { status: "stock" } });
      }
      if (held.length && allShip && !anyUnknown) {
        await releaseOrderPreorderHolds(shop, token, orderId);
        await addOrderTags(shop, token, orderId, readyTags);
        await removeOrderTags(shop, token, orderId, ["pre-order-hold"]);
        // The piece comes off the shelf, not out of the batch → free the batch room.
        await prisma.preorderReservation.updateMany({ where: { id: { in: held.map((r) => r.id) } }, data: { readyAt: new Date(), status: "stock" } });
        result.releasedOrders += 1;
        console.log(`[preorder shelf] ${shop} order ${orderId}: RELEASED — shelf covers it (FIFO).`);
      } else if (released.length && !allShip) {
        await prisma.preorderReservation.updateMany({ where: { id: { in: live.map((r) => r.id) } }, data: { readyAt: null, status: "reserved" } });
        const { wholeOrderHeld } = await holdAllReservedPreorderLines(shop, token, orderId);
        await removeOrderTags(shop, token, orderId, readyTags).catch(() => undefined);
        if (wholeOrderHeld) await addOrderTags(shop, token, orderId, ["pre-order-hold"]);
        result.reheldOrders += 1;
        console.log(`[preorder shelf] ${shop} order ${orderId}: RE-HELD — shelf doesn't cover it yet (FIFO).`);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (/access denied|not approved|scope/i.test(message)) result.skippedNoScope = true;
      result.errors += 1;
      console.warn(`[preorder shelf] ${shop} order ${orderId} failed:`, message);
    }
  }
  return result;
}

async function readLineState(shop: string, token: string, orderId: string, lineId: string): Promise<"fulfilled" | "removed" | "unknown"> {
  const res = await fetch(`https://${shop}/admin/api/2025-10/graphql.json`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
    body: JSON.stringify({ query: `#graphql
      query KELineState($id: ID!) { order(id: $id) { cancelledAt lineItems(first: 100) { nodes { id currentQuantity unfulfilledQuantity } } } }`,
      variables: { id: `gid://shopify/Order/${String(orderId).replace(/[^0-9]/g, "")}` } }),
    signal: AbortSignal.timeout(15_000),
  });
  if (!res.ok) return "unknown";
  const json = await res.json() as { data?: { order?: { cancelledAt?: string | null; lineItems?: { nodes?: Array<{ id: string; currentQuantity: number; unfulfilledQuantity: number }> } } | null } };
  const order = json.data?.order;
  if (!order) return "unknown";
  if (order.cancelledAt) return "removed";
  const li = order.lineItems?.nodes?.find((n) => numericVariant(n.id) === String(lineId).replace(/[^0-9]/g, ""));
  if (!li) return "unknown";
  if (Number(li.currentQuantity) <= 0) return "removed";
  if (Number(li.unfulfilledQuantity) <= 0) return "fulfilled";
  return "unknown"; // still has units to ship but not at the market location — leave it
}

// Kept for the existing endpoints / callers: both now run the single shelf sync.
export async function releaseArrivedPreorders(): Promise<{ releasedOrders: number; errors: number; skippedNoScope: boolean }> {
  const r = await syncPreorderHoldsWithShelf();
  return { releasedOrders: r.releasedOrders, errors: r.errors, skippedNoScope: r.skippedNoScope };
}
export async function reholdPrematurelyReleased(opts: { orderId?: string } = {}): Promise<{ reheld: number; groups: number; errors: number; skippedNoScope: boolean }> {
  const r = await syncPreorderHoldsWithShelf(opts);
  return { reheld: r.reheldOrders, groups: r.reheldOrders, errors: r.errors, skippedNoScope: r.skippedNoScope };
}

// ─── Instant, event-driven runs ──────────────────────────────────────────────
// Webhooks (stock changed, order cancelled / refunded / edited) call this with
// the sizes involved. Runs within seconds; bursts are coalesced (a short wait,
// one run at a time, anything that arrived meanwhile runs right after).
const eventState = globalThis as unknown as { __keShelfPending?: Set<string>; __keShelfRunning?: boolean; __keShelfTimer?: ReturnType<typeof setTimeout> | null };
export function requestShelfSync(variantIds: string[], reason: string) {
  const nums = variantIds.map((v) => numericVariant(v)).filter(Boolean);
  if (!nums.length) return;
  const pending = (eventState.__keShelfPending ??= new Set<string>());
  for (const n of nums) pending.add(n);
  if (eventState.__keShelfTimer || eventState.__keShelfRunning) return;
  eventState.__keShelfTimer = setTimeout(() => { eventState.__keShelfTimer = null; void drainShelfQueue(reason); }, 3000);
}
async function drainShelfQueue(reason: string) {
  if (eventState.__keShelfRunning) return;
  eventState.__keShelfRunning = true;
  try {
    while (eventState.__keShelfPending?.size) {
      const batch = Array.from(eventState.__keShelfPending);
      eventState.__keShelfPending.clear();
      const r = await syncPreorderHoldsWithShelf({ variantNums: batch }).catch((e) => { console.warn("[preorder shelf event] failed:", e instanceof Error ? e.message : e); return null; });
      if (r && (r.releasedOrders || r.reheldOrders || r.closedStale || r.errors)) console.log(`[preorder shelf event] ${reason}:`, r);
    }
  } finally {
    eventState.__keShelfRunning = false;
  }
}

/** Inventory-item ids of every size that has an open pre-order booking — so the
 *  (very frequent) inventory webhook can ignore everything else without a
 *  Shopify call. Refreshed every 5 minutes and whenever a new size is booked. */
const invState = globalThis as unknown as { __keInvMap?: Map<string, string>; __keInvAt?: number; __keInvLoading?: Promise<void> | null };
export async function variantForWatchedInventoryItem(shop: string, inventoryItemId: string): Promise<string | null> {
  const fresh = invState.__keInvMap && Date.now() - (invState.__keInvAt ?? 0) < 5 * 60_000;
  if (!fresh) {
    invState.__keInvLoading ??= (async () => {
      try {
        const rows = await prisma.preorderReservation.findMany({ where: { status: "reserved", releasedAt: null, fulfilledAt: null }, select: { variantId: true }, distinct: ["variantId"] });
        const token = await getOfflineToken(shop);
        const map = new Map<string, string>();
        if (token && rows.length) {
          const ids = rows.map((r) => `gid://shopify/ProductVariant/${numericVariant(r.variantId)}`);
          for (let i = 0; i < ids.length; i += 100) {
            const res = await fetch(`https://${shop}/admin/api/2025-10/graphql.json`, {
              method: "POST", headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
              body: JSON.stringify({ query: `query KEInvMap($ids: [ID!]!) { nodes(ids: $ids) { ... on ProductVariant { id inventoryItem { id } } } }`, variables: { ids: ids.slice(i, i + 100) } }),
              signal: AbortSignal.timeout(15_000),
            });
            const json = await res.json() as { data?: { nodes?: Array<{ id?: string; inventoryItem?: { id?: string } } | null> } };
            for (const n of json.data?.nodes ?? []) if (n?.id && n.inventoryItem?.id) map.set(numericVariant(n.inventoryItem.id), numericVariant(n.id));
          }
        }
        invState.__keInvMap = map;
        invState.__keInvAt = Date.now();
      } catch (e) {
        console.warn("[preorder inventory map] refresh failed:", e instanceof Error ? e.message : e);
      } finally {
        invState.__keInvLoading = null;
      }
    })();
    await invState.__keInvLoading;
  }
  return invState.__keInvMap?.get(numericVariant(inventoryItemId)) ?? null;
}
export function invalidateWatchedInventoryItems() { invState.__keInvAt = 0; }

// Run the release check on a timer (the app server is long-lived on Railway).
// Guarded so it starts once per process. First pass 30s after boot, then every
// 10 minutes — a small delay after stock is loaded is fine for the warehouse.
export function startPreorderReleaseScheduler() {
  const g = globalThis as unknown as { __kePreorderReleaseStarted?: boolean };
  if (g.__kePreorderReleaseStarted) return;
  g.__kePreorderReleaseStarted = true;
  const run = () => {
    syncPreorderHoldsWithShelf()
      .then((r) => { if (r.releasedOrders || r.reheldOrders || r.closedStale || r.errors) console.log("[preorder shelf] cycle:", r); })
      .catch((error) => console.warn("[preorder shelf] cycle failed:", error instanceof Error ? error.message : error));
  };
  setTimeout(run, 30_000);
  setInterval(run, 10 * 60 * 1000);
  console.log("[preorder release] scheduler started (every 10 min)");
}
