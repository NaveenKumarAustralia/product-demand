import prisma from "../db.server";
import { notifyBackInStockForProduct } from "./preorder-storefront-state.server";

// ─────────────────────────────────────────────────────────────────────────────
// Back in Stock reliability + "Converted" tracking.
//
// 1) QUEUE: a stock load fires dozens of products/update webhooks at once. Each
//    one used to run notifyBackInStockForProduct in parallel, which (together
//    with storefront traffic) exhausted the Postgres connection pool (P2024) —
//    those checks failed and the waiting customers were never emailed. Now the
//    checks run ONE AT A TIME through a small in-memory queue, and the same
//    product is never queued twice.
//
// 2) SWEEP: every 30 minutes, re-check every product that still has waiting
//    signups, so anything a webhook missed (failure, restart, stock changed
//    without a product save) is still picked up.
//
// 3) CONVERTED: when an order is created, any waitlist row for the same email +
//    variant (status waiting or notified) is marked "converted" with the order
//    id. Nothing set this status before, so the Converted report stayed at 0.
// ─────────────────────────────────────────────────────────────────────────────

const pending = new Set<string>();
let chain: Promise<unknown> = Promise.resolve();

export function queueBackInStockCheck(shop: string, productId: unknown): void {
  const num = String(productId ?? "").replace(/\D/g, "");
  if (!shop || !num) return;
  const key = `${shop}|${num}`;
  if (pending.has(key)) return;
  pending.add(key);
  chain = chain
    .then(() => notifyBackInStockForProduct(shop, num))
    .catch((e) => console.warn("[backinstock] queued check failed:", e instanceof Error ? e.message : e))
    .finally(() => { pending.delete(key); });
}

export async function sweepBackInStock(): Promise<number> {
  const rows = await prisma.$queryRawUnsafe<Array<{ shop: string; pid: string }>>(
    `SELECT DISTINCT "shop", regexp_replace(COALESCE("productId", ''), '[^0-9]', '', 'g') AS pid
       FROM "PreorderWaitlist"
      WHERE "status" = 'waiting' AND COALESCE("productId", '') <> ''`,
  );
  for (const r of rows) if (r.pid) queueBackInStockCheck(r.shop, r.pid);
  return rows.length;
}

export function startBackInStockSweepScheduler() {
  const g = globalThis as unknown as { __keBackInStockSweepStarted?: boolean };
  if (g.__keBackInStockSweepStarted) return;
  g.__keBackInStockSweepStarted = true;
  const run = () => {
    sweepBackInStock()
      .then((n) => { if (n) console.log(`[backinstock] sweep queued ${n} product(s) with waiting signups`); })
      .catch((e) => console.warn("[backinstock] sweep failed:", e instanceof Error ? e.message : e));
  };
  setTimeout(run, 5 * 60_000);
  setInterval(run, 30 * 60_000);
  console.log("[backinstock] sweep scheduler started (every 30 min)");
}

type OrderPayload = {
  id?: unknown;
  email?: unknown;
  contact_email?: unknown;
  customer?: { email?: unknown } | null;
  line_items?: Array<{ variant_id?: unknown }> | null;
};

export async function markWaitlistConverted(shop: string, payload: unknown): Promise<number> {
  const order = (payload && typeof payload === "object" ? payload : {}) as OrderPayload;
  const email = String(order.email || order.contact_email || order.customer?.email || "").trim().toLowerCase();
  const orderId = String(order.id ?? "").replace(/\D/g, "");
  const variantIds = Array.from(new Set(
    (order.line_items ?? []).map((l) => String(l?.variant_id ?? "").replace(/\D/g, "")).filter(Boolean),
  ));
  if (!shop || !email || !orderId || !variantIds.length) return 0;
  const updated = await prisma.$executeRawUnsafe(
    `UPDATE "PreorderWaitlist"
        SET "status" = 'converted', "convertedOrderId" = $3, "updatedAt" = CURRENT_TIMESTAMP
      WHERE "shop" = $1
        AND lower("email") = $2
        AND "status" IN ('waiting', 'notified')
        AND regexp_replace("variantId", '[^0-9]', '', 'g') = ANY($4::text[])`,
    shop, email, orderId, variantIds,
  );
  if (updated) console.log(`[backinstock] ${shop} order ${orderId}: marked ${updated} waitlist row(s) converted`);
  return Number(updated) || 0;
}
