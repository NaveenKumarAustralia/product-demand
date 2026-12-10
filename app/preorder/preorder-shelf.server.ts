import { allocateShelfFifo, type ShelfLine } from "./preorder-oversell";

// Reads the two facts the FIFO shelf rule needs for ONE variant at ONE location:
//   • on_hand  — physical units on the shelf (Shopify "on_hand");
//   • every still-unshipped order line for that variant assigned to that
//     location, with the quantity still to ship (fulfilment-order
//     remainingQuantity, so refunded / removed / edited-out units don't count).
// Deliberately does NOT use Shopify "committed": it doesn't match order lines
// 1:1 (Redo exchanges and edited orders don't always commit), which is what made
// the old formula release orders and then pull them straight back.

const API_VERSION = "2025-10";
const OPEN_FO = new Set(["OPEN", "IN_PROGRESS", "ON_HOLD", "SCHEDULED", "INCOMPLETE"]);
const num = (v: unknown) => String(v ?? "").split("/").pop()?.replace(/[^0-9]/g, "") ?? "";

export type ShelfOrderLine = ShelfLine & {
  orderId: string; orderName: string; paid: boolean; email: string | null;
  title: string | null; size: string | null; planName: string | null;
};
export type VariantShelf = { variantId: string; sku: string | null; onHand: number; lines: ShelfOrderLine[]; allocation: Map<string, "ships" | "waits"> };

async function gql<T>(shop: string, token: string, query: string, variables: Record<string, unknown>): Promise<T> {
  const res = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
    body: JSON.stringify({ query, variables }),
    signal: AbortSignal.timeout(15_000),
  });
  if (!res.ok) throw new Error(`Shopify HTTP ${res.status}`);
  const json = await res.json() as { data?: T; errors?: Array<{ message?: string }> };
  if (json.errors?.length) throw new Error(json.errors.map((e) => e.message).join("; "));
  if (!json.data) throw new Error("Shopify returned no data");
  return json.data;
}

/** Throws on any Shopify error — callers must treat a failure as "change nothing". */
export async function readVariantShelf(shop: string, token: string, variantIdRaw: string, locationIdRaw: string): Promise<VariantShelf> {
  const vnum = num(variantIdRaw);
  const lnum = num(locationIdRaw);
  if (!vnum || !lnum) throw new Error("missing variant/location");
  const v = await gql<{ productVariant?: { sku?: string | null; inventoryItem?: { inventoryLevels?: { nodes?: Array<{ location?: { id?: string }; quantities?: Array<{ name?: string; quantity?: number }> }> } } } | null }>(
    shop, token,
    `#graphql
      query KEShelfVariant($id: ID!) {
        productVariant(id: $id) { sku inventoryItem { inventoryLevels(first: 50) { nodes { location { id } quantities(names: ["on_hand"]) { name quantity } } } } }
      }`,
    { id: `gid://shopify/ProductVariant/${vnum}` },
  );
  const pv = v.productVariant;
  if (!pv) throw new Error(`variant ${vnum} not found`);
  let onHand = 0;
  for (const n of pv.inventoryItem?.inventoryLevels?.nodes ?? []) {
    if (num(n.location?.id) !== lnum) continue;
    for (const q of n.quantities ?? []) if (q.name === "on_hand") onHand += Number(q.quantity ?? 0);
  }
  const sku = (pv.sku ?? "").trim() || null;
  const lines: ShelfOrderLine[] = [];
  if (sku) {
    // Search by SKU narrows the orders; the exact variant id is then matched per
    // line, so a SKU that prefixes another can't leak in.
    const q = `sku:"${sku.replace(/"/g, "")}" (fulfillment_status:unshipped OR fulfillment_status:partial OR fulfillment_status:on_hold OR fulfillment_status:scheduled)`;
    let cursor: string | null = null;
    for (let page = 0; page < 80; page += 1) {
      type Resp = { orders: { pageInfo: { hasNextPage: boolean; endCursor: string | null }; nodes: Array<{
        id: string; name: string; createdAt: string; cancelledAt: string | null; displayFinancialStatus: string | null; email: string | null;
        fulfillmentOrders: { pageInfo: { hasNextPage: boolean }; nodes: Array<{ status: string; assignedLocation?: { location?: { id?: string } | null } | null;
          lineItems: { pageInfo: { hasNextPage: boolean }; nodes: Array<{ remainingQuantity: number; lineItem: { id: string; title: string | null; variantTitle: string | null; variant?: { id?: string } | null; sellingPlan?: { name?: string | null } | null } }> } }> };
      }> } };
      const data: Resp = await gql<Resp>(shop, token, `#graphql
        query KEShelfOrders($q: String!, $cursor: String) {
          orders(first: 10, after: $cursor, query: $q, sortKey: CREATED_AT) {
            pageInfo { hasNextPage endCursor }
            nodes {
              id name createdAt cancelledAt displayFinancialStatus email
              fulfillmentOrders(first: 4) { pageInfo { hasNextPage } nodes { status assignedLocation { location { id } }
                lineItems(first: 20) { pageInfo { hasNextPage } nodes { remainingQuantity lineItem { id title variantTitle variant { id } sellingPlan { name } } } } } }
            }
          }
        }`, { q, cursor });
      for (const o of data.orders.nodes) {
        if (o.cancelledAt) continue;
        if (o.fulfillmentOrders.pageInfo?.hasNextPage) throw new Error(`order ${o.name} has >4 fulfilment orders — size skipped`);
        const byLine = new Map<string, ShelfOrderLine>();
        for (const fo of o.fulfillmentOrders.nodes) {
          if (!OPEN_FO.has(String(fo.status))) continue;
          if (num(fo.assignedLocation?.location?.id) !== lnum) continue;
          // Query is kept small to stay under Shopify's cost limit; if an order is
          // bigger than one page, refuse to guess rather than miss a line.
          if (fo.lineItems.pageInfo?.hasNextPage) throw new Error(`order ${o.name} has >20 lines in one fulfilment order — size skipped`);
          for (const li of fo.lineItems.nodes) {
            if (num(li.lineItem.variant?.id) !== vnum) continue;
            const qty = Number(li.remainingQuantity ?? 0);
            if (qty <= 0) continue;
            const lineId = num(li.lineItem.id);
            const cur = byLine.get(lineId);
            if (cur) { cur.qty += qty; continue; }
            byLine.set(lineId, {
              lineId, createdMs: new Date(o.createdAt).getTime(), qty,
              orderId: num(o.id), orderName: o.name, paid: String(o.displayFinancialStatus ?? "").toUpperCase() === "PAID",
              email: o.email ?? null, title: li.lineItem.title ?? null, size: li.lineItem.variantTitle ?? null,
              planName: li.lineItem.sellingPlan?.name ?? null,
            });
          }
        }
        lines.push(...byLine.values());
      }
      if (!data.orders.pageInfo.hasNextPage || !data.orders.pageInfo.endCursor) break;
      cursor = data.orders.pageInfo.endCursor;
      if (page === 79) throw new Error(`too many open orders for ${sku} — refusing to guess`);
    }
  }
  return { variantId: vnum, sku, onHand, lines, allocation: allocateShelfFifo(onHand, lines) };
}
