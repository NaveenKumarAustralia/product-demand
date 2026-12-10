import prisma from "../db.server";
import { getPreorderLocationSettings, locationForMarket } from "./preorder-locations.server";
import {
  getOfflineToken,
  getAvailableAtLocation,
  releaseOrderPreorderHolds,
  addOrderTags,
  removeOrderTags,
  holdOrderOpenFulfillmentOrders,
  resplitHeldOrderPreorderLines,
  holdAllReservedPreorderLines,
} from "./preorder-fulfillment.server";
import { getPreorderCombineWindowDays } from "./preorder-storefront-settings.server";
import type { PreorderMarket } from "./preorder-rules.server";
import { selectFifoReleasableOrders, type ReleasableOrder } from "./preorder-release-fifo";
import { spareForHeldPreorders, overReleasedUnits } from "./preorder-oversell";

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

// Release waiting pre-order orders whenever spare units exist at the market's
// location — whether from the batch landing OR a single return coming back in
// (Redo / Shopify returns restock the unit → available goes up → the OLDEST
// waiting order for that size is released, hold removed, so Pick Pack ships it).
// FIFO: a returned unit goes to the oldest order first. Spare units = the location
// available MINUS units already released-but-not-yet-picked (so we never promise
// the same physical unit to two orders). Idempotent via PreorderReservation.readyAt;
// safe on a timer. Degrades gracefully if fulfilment scopes aren't granted yet.
export async function releaseArrivedPreorders(): Promise<{ releasedOrders: number; errors: number; skippedNoScope: boolean }> {
  const pending = await prisma.preorderReservation.findMany({
    where: { status: "reserved", readyAt: null },
    select: { id: true, shop: true, shopifyOrderId: true, supplierOrderId: true, variantId: true, market: true, quantity: true, reservedAt: true },
  });
  if (!pending.length) return { releasedOrders: 0, errors: 0, skippedNoScope: false };

  // RULE (Dec 2026): a waiting pre-order ships as soon as there is a REAL spare
  // piece on the shelf for it — from its batch landing, a return (Redo), or any
  // stock that turns up — oldest customer first. The spare is sized safely as
  // on_hand − committed + held (see below), so units already promised to other
  // orders are never handed out twice. The old "wait until the batch is received"
  // gate left customers waiting weeks while their size sat on the shelf (and the
  // website sold those pieces to newer customers instead).
  const receivable = pending;
  const byShop = new Map<string, typeof pending>();
  for (const row of receivable) {
    const list = byShop.get(row.shop) ?? [];
    list.push(row);
    byShop.set(row.shop, list);
  }

  // Budget per SIZE (variant + market), not per batch: the shelf units of a size
  // are shared by every waiting pre-order of that size, whichever batch it was
  // promised from — keying by batch would count the same shelf units twice.
  const groupKey = (r: { supplierOrderId: number; variantId: string; market: string }) => `${numericVariant(r.variantId)}::${r.market}`;
  let releasedOrders = 0;
  let errors = 0;
  let skippedNoScope = false;

  for (const [shop, rows] of byShop) {
    const token = await getOfflineToken(shop);
    if (!token) { skippedNoScope = true; continue; }
    const locations = await getPreorderLocationSettings();

    // Held (still-awaiting) pre-order units per group — the candidates we might
    // release. They count in Shopify "committed", so we add them back when sizing
    // the shippable spare (otherwise the batch's own backlog hides its own stock).
    const heldUnitsByGroup = new Map<string, number>();
    for (const r of rows) heldUnitsByGroup.set(groupKey(r), (heldUnitsByGroup.get(groupKey(r)) ?? 0) + r.quantity);

    // Shippable spare per (batch, variant, market):
    //     spare = on_hand − committed + heldPreorderUnits
    // on_hand is physical units; committed is EVERY paid-unfulfilled unit (regular
    // orders + released-not-yet-picked pre-orders + these held pre-orders). So
    // on_hand − committed is the genuine surplus after everything that will ship,
    // and adding back the held pre-orders gives exactly the physical units free to
    // assign to them. This fixes BOTH failure modes:
    //   • over-release: an OVERSOLD variant (e.g. on_hand 5, committed 10 → -5)
    //     no longer looks like "5 spare" and releases pre-orders with no real stock;
    //   • under-release: a unit that lands for a held order (on_hand 1, committed 1,
    //     held 1 → 1) now correctly releases it (plain "available" netted to 0).
    const groups = new Map<string, { variantId: string; market: string }>();
    for (const r of rows) if (!groups.has(groupKey(r))) groups.set(groupKey(r), { variantId: r.variantId, market: r.market });
    const stockCache = new Map<string, { onHand: number; committed: number }>();
    const budgetByGroup = new Map<string, number>();
    for (const [key, g] of groups) {
      const locationId = locationForMarket(locations, g.market as PreorderMarket);
      if (!locationId) continue; // market not live → no budget (0)
      const stockKey = `${g.variantId}::${locationId}`;
      let qty = stockCache.get(stockKey);
      if (qty === undefined) {
        try {
          const [onHand, committed] = await Promise.all([
            getAvailableAtLocation(shop, token, g.variantId, locationId, "on_hand"),
            getAvailableAtLocation(shop, token, g.variantId, locationId, "committed"),
          ]);
          qty = { onHand, committed };
        } catch (error) {
          console.warn(`[preorder release] stock check failed (${shop} ${g.variantId}):`, error instanceof Error ? error.message : error);
          errors += 1;
          qty = { onHand: 0, committed: 0 };
        }
        stockCache.set(stockKey, qty);
      }
      budgetByGroup.set(key, spareForHeldPreorders(qty.onHand, qty.committed, heldUnitsByGroup.get(key) ?? 0));
    }
    if (![...budgetByGroup.values()].some((v) => v > 0)) continue; // no spare units anywhere

    // Build one releasable-order per Shopify order (oldest reservation wins FIFO).
    const byOrder = new Map<string, ReleasableOrder>();
    for (const r of rows) {
      const o = byOrder.get(r.shopifyOrderId) ?? { orderId: r.shopifyOrderId, oldestReservedMs: Number.MAX_SAFE_INTEGER, rowIds: [], needByGroup: {}, readyTags: [] };
      o.rowIds.push(r.id);
      o.needByGroup[groupKey(r)] = (o.needByGroup[groupKey(r)] ?? 0) + r.quantity;
      const ms = r.reservedAt ? new Date(r.reservedAt).getTime() : Number.MAX_SAFE_INTEGER;
      if (ms < o.oldestReservedMs) o.oldestReservedMs = ms;
      const tag = `pre-order-ready-batch-${r.supplierOrderId}`;
      if (!o.readyTags.includes(tag)) o.readyTags.push(tag);
      byOrder.set(r.shopifyOrderId, o);
    }

    const toRelease = selectFifoReleasableOrders([...byOrder.values()], budgetByGroup);
    for (const order of toRelease) {
      try {
        await releaseOrderPreorderHolds(shop, token, order.orderId);
        await addOrderTags(shop, token, order.orderId, order.readyTags);
        await removeOrderTags(shop, token, order.orderId, ["pre-order-hold"]);
        await prisma.preorderReservation.updateMany({
          where: { id: { in: order.rowIds } },
          data: { readyAt: new Date() },
        });
        releasedOrders += 1;
        console.log(`[preorder release] ${shop} order ${order.orderId}: released (FIFO) + tagged ${order.readyTags.join(", ")}`);
      } catch (error) {
        // Most likely a missing scope before re-auth — leave readyAt null to retry.
        const message = error instanceof Error ? error.message : String(error);
        if (/access denied|not approved|scope/i.test(message)) skippedNoScope = true;
        console.warn(`[preorder release] ${shop} order ${order.orderId} failed:`, message);
        errors += 1;
      }
    }
  }

  return { releasedOrders, errors, skippedNoScope };
}

// Pull back pre-orders released while their BATCH is still in-shipment (not yet
// received): clear readyAt and re-apply the hold so they stop sitting in the
// picking app. A released order whose batch IS received is left to ship.
export async function reholdPrematurelyReleased(opts: { orderId?: string } = {}): Promise<{ reheld: number; groups: number; errors: number; skippedNoScope: boolean }> {
  // Safety net: released-but-unshipped pre-orders are pulled back ONLY when the
  // shelf is genuinely short for them, i.e. for a variant at its market location
  //     committed − held > on_hand
  // (more units released to the warehouse than physically exist). Then the NEWEST
  // released pre-orders go back on hold, just enough to cover the shortfall.
  // A pre-order that has a real piece on the shelf is left to ship.
  const released = await prisma.preorderReservation.findMany({
    where: { status: "reserved", readyAt: { not: null }, releasedAt: null, fulfilledAt: null, ...(opts.orderId ? { shopifyOrderId: opts.orderId } : {}) },
    select: { shop: true, shopifyOrderId: true, supplierOrderId: true, variantId: true, market: true, quantity: true, readyAt: true },
  });
  if (!released.length) return { reheld: 0, groups: 0, errors: 0, skippedNoScope: false };
  const held = await prisma.preorderReservation.findMany({
    where: { status: "reserved", readyAt: null, releasedAt: null, fulfilledAt: null },
    select: { shop: true, variantId: true, market: true, quantity: true },
  });
  const locations = await getPreorderLocationSettings();
  const vkey = (r: { shop: string; variantId: string; market: string }) => `${r.shop}::${numericVariant(r.variantId)}::${r.market}`;
  const heldByVariant = new Map<string, number>();
  for (const h of held) heldByVariant.set(vkey(h), (heldByVariant.get(vkey(h)) ?? 0) + h.quantity);
  const releasedByVariant = new Map<string, typeof released>();
  for (const r of released) { const k = vkey(r); const a = releasedByVariant.get(k) ?? []; a.push(r); releasedByVariant.set(k, a); }

  const toRehold = new Map<string, { shop: string; orderId: string }>();
  let errors = 0; let skippedNoScope = false;
  const tokenByShop = new Map<string, string | null>();
  for (const [k, rows] of releasedByVariant) {
    const { shop, variantId, market } = rows[0];
    if (!tokenByShop.has(shop)) tokenByShop.set(shop, await getOfflineToken(shop));
    const token = tokenByShop.get(shop);
    if (!token) { skippedNoScope = true; continue; }
    const locationId = locationForMarket(locations, market as PreorderMarket);
    if (!locationId) continue;
    let short = 0;
    try {
      const [onHand, committed] = await Promise.all([
        getAvailableAtLocation(shop, token, variantId, locationId, "on_hand"),
        getAvailableAtLocation(shop, token, variantId, locationId, "committed"),
      ]);
      short = overReleasedUnits(onHand, committed, heldByVariant.get(k) ?? 0);
    } catch (error) {
      errors += 1;
      console.warn(`[preorder re-hold] stock check failed (${shop} ${variantId}):`, error instanceof Error ? error.message : error);
      continue;
    }
    if (short <= 0) continue;
    const newestFirst = [...rows].sort((a, b) => new Date(b.readyAt ?? 0).getTime() - new Date(a.readyAt ?? 0).getTime());
    for (const r of newestFirst) {
      if (short <= 0) break;
      toRehold.set(`${r.shop}::${r.shopifyOrderId}`, { shop: r.shop, orderId: r.shopifyOrderId });
      short -= r.quantity;
    }
  }

  let reheld = 0;
  for (const { shop, orderId } of toRehold.values()) {
    const token = tokenByShop.get(shop);
    if (!token) continue;
    try {
      const batchIds = released.filter((r) => r.shopifyOrderId === orderId).map((r) => r.supplierOrderId);
      await prisma.preorderReservation.updateMany({ where: { shop, shopifyOrderId: orderId, status: "reserved", fulfilledAt: null }, data: { readyAt: null } });
      const { wholeOrderHeld } = await holdAllReservedPreorderLines(shop, token, orderId);
      await removeOrderTags(shop, token, orderId, batchIds.map((b) => `pre-order-ready-batch-${b}`)).catch(() => undefined);
      if (wholeOrderHeld) await addOrderTags(shop, token, orderId, ["pre-order-hold"]);
      reheld += 1;
      console.log(`[preorder re-hold] ${shop} order ${orderId}: pulled back (shelf short for this size).`);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (/access denied|not approved|scope/i.test(message)) skippedNoScope = true;
      console.warn(`[preorder re-hold] ${shop} order ${orderId} failed:`, message);
      errors += 1;
    }
  }
  return { reheld, groups: toRehold.size, errors, skippedNoScope };
}

// Run the release check on a timer (the app server is long-lived on Railway).
// Guarded so it starts once per process. First pass 30s after boot, then every
// 10 minutes — a small delay after stock is loaded is fine for the warehouse.
export function startPreorderReleaseScheduler() {
  const g = globalThis as unknown as { __kePreorderReleaseStarted?: boolean };
  if (g.__kePreorderReleaseStarted) return;
  g.__kePreorderReleaseStarted = true;
  const run = () => {
    // 1) Release pre-orders whose batch has been RECEIVED (status closed).
    // 2) Re-hold pre-orders released while their batch is still in-shipment.
    // These act on disjoint sets (received vs not-received), so they never fight.
    releaseArrivedPreorders()
      .then((r) => { if (r.releasedOrders || r.errors) console.log("[preorder release] cycle:", r); })
      .catch((error) => console.warn("[preorder release] cycle failed:", error instanceof Error ? error.message : error))
      .finally(() => {
        reholdPrematurelyReleased()
          .then((r) => { if (r.reheld || r.errors) console.log("[preorder re-hold premature] cycle:", r); })
          .catch((error) => console.warn("[preorder re-hold premature] cycle failed:", error instanceof Error ? error.message : error));
      });
  };
  setTimeout(run, 30_000);
  setInterval(run, 10 * 60 * 1000);
  console.log("[preorder release] scheduler started (every 10 min)");
}
