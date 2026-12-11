import prisma from "./../db.server";
import { KARMA_EAST_PREORDER_PLAN_PREFIX } from "./preorder-shopify-order-normalize";
import { reservePreorderLine, PreorderCapacityError } from "./preorder-allocation.server";
import { getOfflineToken, getAvailableAtLocation, addOrderTags, holdAllReservedPreorderLines, holdOrderOpenFulfillmentOrders } from "./preorder-fulfillment.server";
import { type OversellLine, allocateShelfFifo } from "./preorder-oversell";
import { readVariantShelf } from "./preorder-shelf.server";
import { reconcilePreorderInventoryPolicyForVariants, reconcileAllLivePreorderInventoryPolicies } from "./preorder-inventory-policy.server";
import { getPreorderSellingPlanRegistryEntries } from "./preorder-selling-plan-registry.server";
import { getPreorderLocationSettings, locationForMarket } from "./preorder-locations.server";
import { marketFromDestination, type PreorderMarket } from "./preorder-rules.server";
import { preorderExpectedLabel } from "./preorder-selling-plan";
import { sendPreorderPlacedEvent } from "./preorder-klaviyo.server";

// One pre-order line as the Klaviyo "Pre-order Placed" email needs it: the
// product name, the size, and the batch's expected dispatch date (label text).
export type PreorderPlacedItem = { title: string | null; size: string | null; dispatch: string | null; image: string | null };

const API_VERSION = "2025-10";
const numericId = (gid: string) => String(gid ?? "").split("/").pop()?.replace(/[^0-9]/g, "") ?? "";

type MissedLine = {
  order: string; orderIdNumeric: string; lineId: string; variantId: string; title: string | null; size: string | null;
  qty: number; market: PreorderMarket; batchId: number; available: number; email: string | null;
};

/**
 * Find (and optionally convert) paid orders that sold a LIVE pre-order variant
 * WITHOUT the Karma East selling plan — i.e. an out-of-stock item bought via
 * quick-add / the theme buy button rather than the pre-order button. Tight gates
 * so we never touch a normal in-stock order:
 *   1. variant belongs to a batch that is ENABLED **and activated** (a live
 *      Shopify selling plan) — not merely enabled;
 *   2. the order is UNFULFILLED;
 *   3. the variant is currently OUT OF STOCK (available <= 0) at the market's
 *      location (an in-stock sale would still have stock).
 * With `apply`, each is reserved against the batch, tagged pre-order +
 * pre-order-hold, and held so it ships when the batch lands. Idempotent.
 */
export async function captureMissedPreorders(opts: { days?: number; apply?: boolean } = {}): Promise<{
  scannedOrders: number; candidates: MissedLine[]; converted: number; errors: Array<{ order: string; error: string }>; applied: boolean; skippedNoScope: boolean;
}> {
  const days = Math.max(1, Math.min(120, Math.floor(opts.days ?? 30)));
  const apply = opts.apply === true;

  const session = await prisma.session.findFirst({
    where: { isOnline: false, accessToken: { not: "" } },
    orderBy: { expires: "desc" },
    select: { shop: true, accessToken: true },
  });
  if (!session?.accessToken) return { scannedOrders: 0, candidates: [], converted: 0, errors: [{ order: "-", error: "No offline Shopify session." }], applied: apply, skippedNoScope: true };
  const { shop, accessToken } = session;

  // LIVE batches only: enabled AND activated (has a selling plan). An enabled-but-
  // not-activated batch was never offered as pre-order, so its sales are normal.
  const [enabledSettings, registry, locations] = await Promise.all([
    prisma.preorderBatchSetting.findMany({ where: { enabled: true }, select: { supplierOrderId: true } }),
    getPreorderSellingPlanRegistryEntries(shop),
    getPreorderLocationSettings(),
  ]);
  const activatedIds = new Set(registry.map((r) => r.supplierOrderId));
  const liveIds = enabledSettings.map((s) => s.supplierOrderId).filter((id) => activatedIds.has(id));
  const [batches, batchSettings] = await Promise.all([
    liveIds.length
      ? prisma.supplierOrder.findMany({
          where: { id: { in: liveIds }, status: "open", destination: { in: ["send_to_au", "send_to_usa"] } },
          select: { id: true, destination: true, eta: true, lines: { select: { variantId: true } } },
        })
      : Promise.resolve([]),
    liveIds.length
      ? prisma.preorderBatchSetting.findMany({ where: { supplierOrderId: { in: liveIds } }, select: { supplierOrderId: true, shipDate: true } })
      : Promise.resolve([]),
  ]);
  const shipByBatch = new Map(batchSettings.map((b) => [b.supplierOrderId, b.shipDate ? b.shipDate.getTime() : null]));
  const dispatchMsForBatch = (id: number): number | null => {
    const s = shipByBatch.get(id);
    if (s != null) return s;
    const b = batches.find((x) => x.id === id);
    return b?.eta ? b.eta.getTime() : null;
  };
  // variant → the live batch(es) it belongs to. Keyed by variant only (NOT by the
  // customer's market): the stock that fulfils a pre-order comes from the batch's
  // own warehouse, so a US customer buying an item whose only live batch is AU is
  // still a real pre-order — it just ships from AU. We prefer a batch matching the
  // customer's market (once USA batches exist) and otherwise fall back to any live
  // batch for that variant.
  const variantToBatches = new Map<string, Array<{ batchId: number; market: PreorderMarket }>>();
  for (const b of batches) {
    const market = marketFromDestination(b.destination);
    if (!market) continue;
    for (const l of b.lines) {
      const num = numericId(l.variantId);
      if (!num) continue;
      const arr = variantToBatches.get(num) ?? [];
      arr.push({ batchId: b.id, market });
      variantToBatches.set(num, arr);
    }
  }
  if (!variantToBatches.size) return { scannedOrders: 0, candidates: [], converted: 0, errors: [], applied: apply, skippedNoScope: false };

  const reserved = await prisma.preorderReservation.findMany({ where: { status: { in: ["reserved", "stock"] } }, select: { shopifyLineItemId: true } });
  const reservedLineIds = new Set(reserved.map((r) => r.shopifyLineItemId));

  const sinceIso = new Date(Date.now() - days * 86400000).toISOString();
  const candidates: MissedLine[] = [];
  const errors: Array<{ order: string; error: string }> = [];
  // Every still-unshipped line per variant (pre-orders included), and the details
  // of the paid no-plan lines that COULD be captured.
  const linesByVariant = new Map<string, { market: PreorderMarket; variantId: string; lines: OversellLine[] }>();
  const lineInfo = new Map<string, MissedLine>();
  let scannedOrders = 0;
  let cursor: string | null = null;
  for (let page = 0; page < 15; page += 1) {
    const res: Response = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": accessToken },
      body: JSON.stringify({
        query: `#graphql
          query MissedPreorders($q: String!, $cursor: String) {
            orders(first: 60, after: $cursor, query: $q, sortKey: CREATED_AT, reverse: true) {
              pageInfo { hasNextPage endCursor }
              nodes {
                id name email cancelledAt createdAt displayFinancialStatus
                shippingAddress { countryCodeV2 }
                billingAddress { countryCodeV2 }
                lineItems(first: 50) { nodes { id quantity unfulfilledQuantity title variant { id title } sellingPlan { name } } }
              }
            }
          }`,
        // Newest first, paid, still unfulfilled.
        // ALL still-unshipped orders (any payment state, incl. partially
        // fulfilled) — they all hold Shopify "committed" units, so all of them
        // are needed to work out FIFO which units are really oversold.
        variables: { q: `created_at:>=${sinceIso} (fulfillment_status:unfulfilled OR fulfillment_status:partial)`, cursor },
      }),
    });
    const json = await res.json() as { data?: { orders?: { pageInfo?: { hasNextPage?: boolean; endCursor?: string | null }; nodes?: Array<{
      id: string; name: string; email: string | null; cancelledAt: string | null; createdAt?: string | null; displayFinancialStatus?: string | null;
      shippingAddress?: { countryCodeV2?: string | null } | null;
      billingAddress?: { countryCodeV2?: string | null } | null;
      lineItems?: { nodes?: Array<{ id: string; quantity: number; unfulfilledQuantity?: number | null; title: string | null; variant?: { id?: string | null; title?: string | null } | null; sellingPlan?: { name?: string | null } | null }> };
    }> } }; errors?: Array<{ message?: string }> };
    if (json.errors?.length) return { scannedOrders, candidates, converted: 0, errors: [{ order: "-", error: json.errors.map((e) => e.message).join("; ") }], applied: apply, skippedNoScope: false };
    const nodes = json.data?.orders?.nodes ?? [];
    for (const order of nodes) {
      scannedOrders += 1;
      if (order.cancelledAt) continue;
      const country = String(order.shippingAddress?.countryCodeV2 || order.billingAddress?.countryCodeV2 || "").toUpperCase();
      const market: PreorderMarket = country === "US" ? "USA" : "AU";
      const orderIdNumeric = numericId(order.id);
      const createdMs = order.createdAt ? new Date(order.createdAt).getTime() : 0;
      const paid = String(order.displayFinancialStatus ?? "").toUpperCase() === "PAID";
      for (const line of order.lineItems?.nodes ?? []) {
        const vnum = numericId(String(line.variant?.id ?? ""));
        const hits = variantToBatches.get(vnum);
        if (!hits?.length) continue;
        const openQty = Number(line.unfulfilledQuantity ?? line.quantity ?? 0);
        if (openQty <= 0) continue;
        const hit = hits.find((h) => h.market === market) ?? hits[0];
        const lineId = numericId(line.id);
        const isPlanLine = (line.sellingPlan?.name ?? "").startsWith(KARMA_EAST_PREORDER_PLAN_PREFIX);
        const g = linesByVariant.get(vnum) ?? { market: hit.market, variantId: String(line.variant?.id ?? ""), lines: [] };
        g.lines.push({ key: lineId, createdMs, qty: openQty, alreadyPreorder: isPlanLine || reservedLineIds.has(lineId) });
        linesByVariant.set(vnum, g);
        if (!isPlanLine && !reservedLineIds.has(lineId) && paid) {
          lineInfo.set(lineId, { order: order.name, orderIdNumeric, lineId, variantId: String(line.variant?.id ?? ""), title: line.title, size: line.variant?.title ?? null, qty: Number(line.quantity), market: hit.market, batchId: hit.batchId, available: 0, email: order.email ?? null });
        }
      }
    }
    const pi = json.data?.orders?.pageInfo;
    if (!pi?.hasNextPage || !pi.endCursor) break;
    cursor = pi.endCursor;
  }

  // FIFO shelf rule (same as release): read the shelf + EVERY unshipped line of
  // the size (not just this window), oldest first. Only paid, no-plan, not-yet-
  // reserved lines that the shelf does NOT cover become pre-orders.
  for (const [, g] of linesByVariant) {
    const locationId = locationForMarket(locations, g.market);
    if (!locationId) continue;
    let alloc: Map<string, "ships" | "waits">;
    try { alloc = (await readVariantShelf(shop, accessToken, g.variantId, locationId)).allocation; }
    catch (e) { errors.push({ order: "-", error: `shelf read ${g.variantId}: ${e instanceof Error ? e.message : String(e)}` }); continue; }
    for (const l of g.lines) {
      if (l.alreadyPreorder) continue;
      if (alloc.get(l.key) !== "waits") continue;
      const info = lineInfo.get(l.key);
      if (info) candidates.push({ ...info, available: 0 });
    }
  }

  if (!apply) return { scannedOrders, candidates, converted: 0, errors, applied: false, skippedNoScope: false };

  const token = await getOfflineToken(shop);
  if (!token) return { scannedOrders, candidates, converted: 0, errors: [{ order: "-", error: "No offline token / missing scopes." }], applied: true, skippedNoScope: true };
  let converted = 0;
  // Group candidates by order so we tag once and hold ONLY the pre-order lines
  // (in-stock lines in the same order keep shipping now).
  const byOrder = new Map<string, MissedLine[]>();
  for (const c of candidates) {
    const list = byOrder.get(c.orderIdNumeric) ?? [];
    list.push(c);
    byOrder.set(c.orderIdNumeric, list);
  }
  for (const [orderIdNumeric, cs] of byOrder) {
    const capturedLineIds: string[] = [];
    const capturedBatchIds = new Set<number>();
    for (const c of cs) {
      try {
        await reservePreorderLine({
          shop, shopifyOrderId: c.orderIdNumeric, shopifyOrderName: c.order,
          shopifyLineItemId: c.lineId, productId: null, variantId: c.variantId,
          variantTitle: c.size, sku: null, market: c.market, quantity: c.qty,
          customerEmail: c.email, preferredSupplierOrderId: c.batchId,
        });
        converted += 1;
        capturedLineIds.push(c.lineId);
        capturedBatchIds.add(c.batchId);
      } catch (error) {
        errors.push({ order: c.order, error: error instanceof PreorderCapacityError ? error.message : (error instanceof Error ? error.message : String(error)) });
      }
    }
    if (capturedLineIds.length) {
      const batchTags = Array.from(capturedBatchIds).map((id) => `pre-order-batch-${id}`);
      try {
        // Unified hold over the WHOLE order (all reserved lines), so a newly
        // captured line doesn't release holds already placed on this order's
        // other pre-order lines.
        const { wholeOrderHeld } = await holdAllReservedPreorderLines(shop, token, orderIdNumeric);
        await addOrderTags(shop, token, orderIdNumeric, ["pre-order", ...batchTags, ...(wholeOrderHeld ? ["pre-order-hold"] : [])]);
      } catch (error) {
        errors.push({ order: cs[0].order, error: `tag/hold: ${error instanceof Error ? error.message : String(error)}` });
      }
      // Tell the customer. Orders caught here (not at checkout) never got the
      // Klaviyo "Pre-order Placed" email before, so they were held silently.
      // Idempotent per order (Klaviyo unique_id), so a re-run can't double-send.
      const email = cs.find((c) => c.email)?.email;
      if (email) {
        const captured = cs.filter((c) => capturedLineIds.includes(c.lineId));
        const items = captured.map((c) => {
          const ms = dispatchMsForBatch(c.batchId);
          return { title: c.title, size: c.size, dispatch: ms != null ? preorderExpectedLabel(new Date(ms)) : null, image: null };
        });
        await sendPreorderPlacedEvent({ shop, orderId: orderIdNumeric, orderName: cs[0].order, email, customerName: null, market: cs[0].market, items })
          .catch((e) => console.warn("[preorder missed capture] Klaviyo pre-order email skipped:", e instanceof Error ? e.message : e));
      }
    }
  }
  // Flip any now-full variant to DENY so it stops overselling on every path.
  if (converted > 0) {
    await reconcilePreorderInventoryPolicyForVariants(shop, candidates.map((c) => c.variantId)).catch(() => undefined);
  }
  return { scannedOrders, candidates, converted, errors, applied: true, skippedNoScope: false };
}

// Real-time capture for the order webhook: given an order's no-plan lines, pull
// the ones that are live pre-order variants (out of stock) into the pipeline
// immediately — reserve + tag + hold — so no order waits for the scheduler.
// Same tight gates as the batch capture. Idempotent.
export async function captureNoPlanLinesForOrder(
  shop: string, orderIdNumeric: string, orderName: string | null, market: PreorderMarket,
  lines: Array<{ lineId: string; variantId: string; qty: number; size: string | null; title: string | null; image?: string | null }>,
  customerEmail: string | null = null,
): Promise<{ captured: number; items: PreorderPlacedItem[] }> {
  if (!lines.length) return { captured: 0, items: [] };
  const [enabledSettings, registry, locations] = await Promise.all([
    prisma.preorderBatchSetting.findMany({ where: { enabled: true }, select: { supplierOrderId: true } }),
    getPreorderSellingPlanRegistryEntries(shop),
    getPreorderLocationSettings(),
  ]);
  const activatedIds = new Set(registry.map((r) => r.supplierOrderId));
  const liveIds = enabledSettings.map((s) => s.supplierOrderId).filter((id) => activatedIds.has(id));
  if (!liveIds.length) return { captured: 0, items: [] };
  const [batches, batchSettings] = await Promise.all([
    prisma.supplierOrder.findMany({
      where: { id: { in: liveIds }, status: "open", destination: { in: ["send_to_au", "send_to_usa"] } },
      select: { id: true, destination: true, eta: true, lines: { select: { variantId: true } } },
    }),
    prisma.preorderBatchSetting.findMany({ where: { supplierOrderId: { in: liveIds } }, select: { supplierOrderId: true, shipDate: true } }),
  ]);
  // Earliest promised dispatch per batch (shipDate, else ETA) → for the combine window.
  const shipByBatch = new Map(batchSettings.map((b) => [b.supplierOrderId, b.shipDate ? b.shipDate.getTime() : null]));
  const dispatchMsForBatch = (id: number): number | null => {
    const s = shipByBatch.get(id);
    if (s != null) return s;
    const b = batches.find((x) => x.id === id);
    return b?.eta ? b.eta.getTime() : null;
  };
  // Keyed by variant only — a US order that draws on an AU batch is still a real
  // pre-order (it ships from AU stock). Prefer the customer's own market when a
  // pool exists there; otherwise fall back to any live batch for that variant.
  const variantToBatches = new Map<string, Array<{ batchId: number; market: PreorderMarket }>>();
  for (const b of batches) {
    const m = marketFromDestination(b.destination);
    if (!m) continue;
    for (const l of b.lines) {
      const num = numericId(l.variantId);
      if (!num) continue;
      const arr = variantToBatches.get(num) ?? [];
      arr.push({ batchId: b.id, market: m });
      variantToBatches.set(num, arr);
    }
  }
  if (!variantToBatches.size) return { captured: 0, items: [] };

  const token = await getOfflineToken(shop);
  if (!token) return { captured: 0, items: [] };
  const alreadyReserved = new Set((await prisma.preorderReservation.findMany({ where: { shopifyOrderId: orderIdNumeric }, select: { shopifyLineItemId: true } })).map((r) => r.shopifyLineItemId));
  const shelfCache = new Map<string, Map<string, "ships" | "waits"> | null>();
  let captured = 0;
  const capturedLineIds: string[] = [];
  const capturedBatchIds = new Set<number>();
  const items: PreorderPlacedItem[] = [];
  for (const line of lines) {
    const vnum = numericId(line.variantId);
    const hits = variantToBatches.get(vnum);
    if (!hits?.length || alreadyReserved.has(line.lineId)) continue;
    const hit = hits.find((h) => h.market === market) ?? hits[0];
    const locationId = locationForMarket(locations, hit.market);
    if (!locationId) continue;
    const stockKey = `${vnum}:${hit.market}`;
    // FIFO shelf rule: does the shelf cover this line once every OLDER unshipped
    // order of this size is served? Covered → normal in-stock sale (incl. the
    // customer who bought the LAST real piece). Not covered → pre-order. Shop
    // Pay / express / quick-add / any checkout path all land here the same way.
    let verdictMap = shelfCache.get(stockKey);
    if (verdictMap === undefined) {
      try {
        const shelf = await readVariantShelf(shop, token, line.variantId, locationId);
        // Shopify's order search can lag a few seconds behind the webhook: if THIS
        // order isn't indexed yet, add its lines as the newest before allocating.
        const missing = lines.filter((l) => numericId(l.variantId) === vnum && !shelf.lines.some((x) => x.lineId === String(l.lineId).replace(/[^0-9]/g, "")));
        verdictMap = missing.length
          ? allocateShelfFifo(shelf.onHand, [...shelf.lines, ...missing.map((l) => ({ lineId: String(l.lineId).replace(/[^0-9]/g, ""), createdMs: Date.now(), qty: l.qty }))])
          : shelf.allocation;
      }
      catch (e) { console.warn("[preorder realtime capture] shelf read failed — not capturing:", e instanceof Error ? e.message : e); verdictMap = null; }
      shelfCache.set(stockKey, verdictMap);
    }
    if (!verdictMap) continue; // unknown → leave as a normal order (the 3-hour sweep re-checks)
    if (verdictMap.get(String(line.lineId).replace(/[^0-9]/g, "")) !== "waits") continue;
    try {
      await reservePreorderLine({ shop, shopifyOrderId: orderIdNumeric, shopifyOrderName: orderName, shopifyLineItemId: line.lineId, productId: null, variantId: line.variantId, variantTitle: line.size, sku: null, market: hit.market, quantity: line.qty, customerEmail, preferredSupplierOrderId: hit.batchId });
      captured += 1;
      capturedLineIds.push(line.lineId);
      capturedBatchIds.add(hit.batchId);
      const ms = dispatchMsForBatch(hit.batchId);
      items.push({ title: line.title, size: line.size, dispatch: ms != null ? preorderExpectedLabel(new Date(ms)) : null, image: line.image ?? null });
    } catch (error) {
      const reason = error instanceof PreorderCapacityError ? error.message : (error instanceof Error ? error.message : String(error));
      console.warn(`[preorder realtime capture] ${orderName} reserve failed:`, reason);
      // Make the miss VISIBLE (not just a console line): a no-plan pre-order that
      // could NOT be reserved — usually because the batch is at capacity — is a
      // "ghost" (placed in Shopify, oversold, not counted against the batch). Log
      // it like the plan path does so staff can see and follow up. Best-effort.
      await prisma.activityLog.create({
        data: {
          userName: "Shopify webhook", action: "preorder_allocation_failed", entity: "shopify_order",
          entityId: orderIdNumeric, entityName: orderName, field: "reservation (no-plan capture)", toValue: reason,
        },
      }).catch(() => undefined);
      // There is NO shelf piece for this line (the FIFO rule said "waits"), so it
      // must not reach the picking app as a normal order. Hold it and tag it so
      // staff see it needs a decision (more pieces on the batch, or refund).
      try {
        await holdOrderOpenFulfillmentOrders(shop, token, orderIdNumeric, "Pre-order batch was full — needs staff check (more pieces or refund)");
        await addOrderTags(shop, token, orderIdNumeric, ["pre-order", "pre-order-hold", "pre-order-overbooked"]);
      } catch (e) {
        console.warn(`[preorder realtime capture] ${orderName} overbooked hold failed:`, e instanceof Error ? e.message : e);
      }
      continue;
    }
  }
  // Tag the order (pre-order + batch) immediately so Pick Pack treats it right.
  // The HOLD is NOT placed here — the caller (processShopifyOrderCreated) runs ONE
  // unified hold over the whole order after all reservations, so the no-plan line
  // and any plan/button line are held together and don't clobber each other. (The
  // order-level `pre-order-hold` tag is added by that unified hold.)
  if (capturedLineIds.length) {
    const batchTags = Array.from(capturedBatchIds).map((id) => `pre-order-batch-${id}`);
    try {
      await addOrderTags(shop, token, orderIdNumeric, ["pre-order", ...batchTags]);
    } catch (error) {
      console.warn(`[preorder realtime capture] ${orderName} tag failed:`, error instanceof Error ? error.message : String(error));
    }
  }
  return { captured, items };
}

// Read-only list of EVERY order that bought a live pre-order variant WITHOUT the
// selling plan (Shop Pay / express / any no-plan path) — for customer follow-up.
// Unlike the capture, this does NOT gate on stock/fulfilment (a customer who got
// the wrong email should be followed up even if their item has since restocked
// or shipped). Returns order #, customer email, product, size, and the batch's
// expected dispatch date.
export async function listAffectedForFollowup(opts: { days?: number } = {}): Promise<{
  scannedOrders: number; orders: string[]; affected: Array<{ order: string; orderId: string; email: string | null; customerName: string | null; market: PreorderMarket; product: string | null; size: string | null; qty: number; batchId: number; dispatch: string | null }>;
  liveBatchCount: number; variantsTracked: number; queryErrors: string[]; truncated: boolean; oldestScannedIso: string | null;
}> {
  const days = Math.max(1, Math.min(120, Math.floor(opts.days ?? 14)));
  const session = await prisma.session.findFirst({
    where: { isOnline: false, accessToken: { not: "" } }, orderBy: { expires: "desc" }, select: { shop: true, accessToken: true },
  });
  if (!session?.accessToken) return { scannedOrders: 0, orders: [], affected: [], liveBatchCount: 0, variantsTracked: 0, queryErrors: ["no offline Shopify session"], truncated: false, oldestScannedIso: null };
  const { shop, accessToken } = session;

  const [enabledSettings, registry, batchSettings, locations] = await Promise.all([
    prisma.preorderBatchSetting.findMany({ where: { enabled: true }, select: { supplierOrderId: true } }),
    getPreorderSellingPlanRegistryEntries(shop),
    prisma.preorderBatchSetting.findMany({ select: { supplierOrderId: true, shipDate: true } }),
    getPreorderLocationSettings(),
  ]);
  const activatedIds = new Set(registry.map((r) => r.supplierOrderId));
  const liveIds = enabledSettings.map((s) => s.supplierOrderId).filter((id) => activatedIds.has(id));
  const shipByBatch = new Map(batchSettings.map((b) => [b.supplierOrderId, b.shipDate ? b.shipDate.toISOString() : null]));
  const batches = liveIds.length
    ? await prisma.supplierOrder.findMany({ where: { id: { in: liveIds }, status: "open", destination: { in: ["send_to_au", "send_to_usa"] } }, select: { id: true, destination: true, eta: true, lines: { select: { variantId: true } } } })
    : [];
  const variantToBatches = new Map<string, Array<{ batchId: number; market: PreorderMarket; dispatch: string | null }>>();
  const etaByBatch = new Map(batches.map((b) => [b.id, b.eta ? b.eta.toISOString() : null]));
  for (const b of batches) {
    const market = marketFromDestination(b.destination);
    if (!market) continue;
    const dispatch = shipByBatch.get(b.id) ?? etaByBatch.get(b.id) ?? null;
    for (const l of b.lines) {
      const num = numericId(l.variantId);
      if (!num) continue;
      const arr = variantToBatches.get(num) ?? [];
      arr.push({ batchId: b.id, market, dispatch });
      variantToBatches.set(num, arr);
    }
  }
  if (!variantToBatches.size) return { scannedOrders: 0, orders: [], affected: [], liveBatchCount: liveIds.length, variantsTracked: 0, queryErrors: [], truncated: false, oldestScannedIso: null };

  const sinceIso = new Date(Date.now() - days * 86400000).toISOString();
  const affected: Array<{ order: string; orderId: string; email: string | null; customerName: string | null; market: PreorderMarket; product: string | null; size: string | null; qty: number; batchId: number; dispatch: string | null }> = [];
  const queryErrors: string[] = [];
  const stockCache = new Map<string, number>();
  let scannedOrders = 0;
  let truncated = false;
  let oldestScannedIso: string | null = null;
  let cursor: string | null = null;
  // Up to 80 pages × 100 = 8000 orders. Because the query is bounded to the window
  // (created_at:>=sinceIso), pagination normally ends naturally when the window is
  // exhausted (hasNextPage=false) well before this — the cap is only a safety stop.
  // If it IS hit, `truncated` is set so the report warns that older orders in the
  // window weren't checked.
  const MAX_PAGES = 80;
  for (let page = 0; page < MAX_PAGES; page += 1) {
    const res: Response = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
      method: "POST", headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": accessToken },
      body: JSON.stringify({
        query: `#graphql
          query Affected($q: String!, $cursor: String) {
            orders(first: 100, after: $cursor, query: $q, sortKey: CREATED_AT, reverse: true) {
              pageInfo { hasNextPage endCursor }
              nodes { id name email cancelledAt createdAt shippingAddress { countryCodeV2 firstName lastName } billingAddress { countryCodeV2 firstName lastName }
                lineItems(first: 50) { nodes { title quantity unfulfilledQuantity variant { id title } sellingPlan { name } } } }
            }
          }`,
        variables: { q: `created_at:>=${sinceIso} financial_status:paid`, cursor },
      }),
    });
    const json = await res.json() as { data?: { orders?: { pageInfo?: { hasNextPage?: boolean; endCursor?: string | null }; nodes?: Array<{ id: string; name: string; email: string | null; cancelledAt: string | null; createdAt?: string | null; shippingAddress?: { countryCodeV2?: string | null; firstName?: string | null; lastName?: string | null } | null; billingAddress?: { countryCodeV2?: string | null; firstName?: string | null; lastName?: string | null } | null; lineItems?: { nodes?: Array<{ title: string | null; quantity: number; unfulfilledQuantity?: number | null; variant?: { id?: string | null; title?: string | null } | null; sellingPlan?: { name?: string | null } | null }> } }> } }; errors?: Array<{ message?: string }> };
    if (json.errors?.length) { queryErrors.push(...json.errors.map((e) => e.message || "Shopify GraphQL error")); break; }
    const nodes = json.data?.orders?.nodes ?? [];
    for (const order of nodes) {
      scannedOrders += 1;
      if (order.createdAt) oldestScannedIso = order.createdAt; // newest-first, so last wins = oldest
      if (order.cancelledAt) continue;
      const country = String(order.shippingAddress?.countryCodeV2 || order.billingAddress?.countryCodeV2 || "").toUpperCase();
      const market: PreorderMarket = country === "US" ? "USA" : "AU";
      for (const line of order.lineItems?.nodes ?? []) {
        if ((line.sellingPlan?.name ?? "").startsWith(KARMA_EAST_PREORDER_PLAN_PREFIX)) continue;
        // Skip lines that have ALREADY shipped — those customers got their item
        // (it was in stock at the time); it's only OOS now. Following them up to
        // "wait or cancel" would be wrong. Only still-unfulfilled lines are
        // genuinely waiting on the batch.
        if (Number(line.unfulfilledQuantity ?? line.quantity ?? 0) <= 0) continue;
        const vnum = numericId(String(line.variant?.id ?? ""));
        const hits = variantToBatches.get(vnum);
        if (!hits?.length) continue;
        const hit = hits.find((h) => h.market === market) ?? hits[0];
        // Only count it as affected if the variant was actually OUT OF STOCK — an
        // in-stock sale of a product that merely has a live batch got the correct
        // (normal) email and shouldn't be followed up.
        const locationId = locationForMarket(locations, hit.market);
        if (!locationId) continue;
        const stockKey = `${vnum}:${hit.market}`;
        let available = stockCache.get(stockKey);
        if (available === undefined) {
          try { available = await getAvailableAtLocation(shop, accessToken, String(line.variant?.id ?? ""), locationId); }
          catch { available = 1; }
          stockCache.set(stockKey, available);
        }
        if (available > 0) continue;
        const addr = order.shippingAddress ?? order.billingAddress ?? null;
        const customerName = [addr?.firstName, addr?.lastName].map((s) => (s ?? "").trim()).filter(Boolean).join(" ") || null;
        affected.push({ order: order.name, orderId: numericId(order.id), email: order.email, customerName, market, product: line.title, size: line.variant?.title ?? null, qty: line.quantity, batchId: hit.batchId, dispatch: hit.dispatch });
      }
    }
    const pi = json.data?.orders?.pageInfo;
    if (!pi?.hasNextPage || !pi.endCursor) break;
    cursor = pi.endCursor;
    if (page >= MAX_PAGES - 1) truncated = true; // hit the page cap with more still to scan
  }
  const orders = Array.from(new Set(affected.map((a) => a.order)));
  return { scannedOrders, orders, affected, liveBatchCount: liveIds.length, variantsTracked: variantToBatches.size, queryErrors, truncated, oldestScannedIso };
}

// Run the capture automatically so missed pre-orders (Shop Pay / quick-add /
// any no-plan path) are pulled in without anyone remembering to. Tight gates
// (live batch + out-of-stock + unfulfilled) make auto-apply safe. First pass ~2
// min after boot, then every 3 hours, over a short rolling window.
export function startMissedPreorderCaptureScheduler() {
  const g = globalThis as unknown as { __keMissedCaptureStarted?: boolean };
  if (g.__keMissedCaptureStarted) return;
  g.__keMissedCaptureStarted = true;
  const run = () => {
    captureMissedPreorders({ days: 4, apply: true })
      .then((r) => { if (r.converted || r.errors.length) console.log("[preorder missed capture] cycle:", { converted: r.converted, candidates: r.candidates.length, errors: r.errors.length }); })
      .catch((e) => console.warn("[preorder missed capture] cycle failed:", e instanceof Error ? e.message : e))
      // Self-healing: align every live variant's inventory policy to capacity so a
      // full batch can't be oversold via Shop Pay / PayPal / express checkout.
      .finally(() => { reconcileAllLivePreorderInventoryPolicies().catch((e) => console.warn("[preorder policy] sweep failed:", e instanceof Error ? e.message : e)); });
  };
  setTimeout(run, 120_000);
  setInterval(run, 3 * 60 * 60 * 1000);
  console.log("[preorder missed capture] scheduler started (every 3h)");
}
