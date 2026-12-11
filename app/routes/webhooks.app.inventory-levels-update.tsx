import type { ActionFunctionArgs } from "react-router";
import { authenticate } from "../shopify.server";
import { requestShelfSync, variantForWatchedInventoryItem } from "../preorder/preorder-release.server";

// inventory_levels/update → a size's stock changed (a return restocked, a shipment
// loaded, a stock count, a sale). If that size has open pre-order bookings, run
// the FIFO shelf rule for it NOW, so the oldest waiting customer is released the
// moment a piece lands. Everything else is ignored in memory (no Shopify call).
// Responds 200 immediately — Shopify disables topics whose deliveries time out.
export const action = async ({ request }: ActionFunctionArgs) => {
  const { shop, payload } = await authenticate.webhook(request);
  const itemId = String((payload as { inventory_item_id?: unknown })?.inventory_item_id ?? "");
  if (itemId) {
    void variantForWatchedInventoryItem(shop, itemId)
      .then((variant) => { if (variant) requestShelfSync([variant], "stock changed"); })
      .catch((e) => console.warn("[preorder inventory webhook] failed:", e instanceof Error ? e.message : e));
  }
  return new Response(null, { status: 200 });
};
