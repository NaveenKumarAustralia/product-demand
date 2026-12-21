import type { ActionFunctionArgs } from "react-router";
import { authenticate } from "../shopify.server";
import { syncCollectionRowsForProduct } from "../collections-sync.server";
import { queueBackInStockCheck } from "../preorder/backinstock-maintenance.server";
import prisma from "../db.server";

// products/update → keep LOCKED collection rows in sync with Shopify. Fires the
// moment a product is saved in Shopify admin; updates the descriptive fields +
// category metafields on the linked, locked collection row(s). Best-effort — a
// failure is logged but never re-queued (Shopify would keep retrying).
export const action = async ({ request }: ActionFunctionArgs) => {
  const { shop, topic, payload } = await authenticate.webhook(request);
  const productId = (payload && typeof payload === "object" ? (payload as { id?: unknown }).id : "") ?? "";
  // Respond 200 IMMEDIATELY. Shopify requires a webhook response within ~5s and
  // DISABLES a topic whose deliveries keep timing out (which is exactly what
  // happened). The locked-row sync does a DB scan + a Shopify GraphQL call that
  // can exceed 5s, so run it in the BACKGROUND — Railway is a long-lived Node
  // process, so this promise keeps running after the response is sent. Errors
  // are logged, never re-queued.
  void syncCollectionRowsForProduct(shop, productId)
    .then((r) => { if (r.updated) console.log(`[collections sync] ${topic} ${shop}: updated ${r.updated} locked row(s) for product ${productId}`); })
    .catch((error) => { console.error(`[collections sync] ${topic} failed for ${shop}:`, error instanceof Error ? error.message : error); });
  // Koku 21 Dec 2026: a product renamed in Shopify (or from Collections) must
  // show its new name on Existing Products Restock too — restock orders keep
  // their own copy of the title, so bring it up to date. Never JJ orders.
  const newTitle = payload && typeof payload === "object" ? String((payload as { title?: unknown }).title ?? "").trim() : "";
  if (productId && newTitle) {
    const gid = String(productId).startsWith("gid://") ? String(productId) : `gid://shopify/Product/${productId}`;
    void prisma.supplierOrder.updateMany({
      where: { productId: { in: [gid, String(productId)] }, productTitle: { not: newTitle }, NOT: { supplier: "JJ" } },
      data: { productTitle: newTitle },
    })
      .then((r) => { if (r.count) console.log(`[restock title sync] ${shop}: ${r.count} order(s) renamed to "${newTitle}"`); })
      .catch((error) => { console.error("[restock title sync] failed:", error instanceof Error ? error.message : error); });
  }
  // Back in stock: if this product has waiting notify-me signups and a variant
  // has returned to (at least) the threshold stock, auto-fire the Klaviyo event.
  // Queued (one check at a time) so a burst of product saves can't exhaust the DB pool.
  queueBackInStockCheck(shop, productId);
  return new Response(null, { status: 200 });
};
