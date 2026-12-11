import type { ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { authenticate } from "../shopify.server";
import { requestShelfSync } from "../preorder/preorder-release.server";

// refunds/create → an item was refunded (maybe a pre-order line). Re-run the FIFO
// shelf rule for that order's pre-order sizes now: the refunded line's booking is
// closed (frees batch room) and the next customer in line can be released.
export const action = async ({ request }: ActionFunctionArgs) => {
  const { shop, payload } = await authenticate.webhook(request);
  const orderId = String((payload as { order_id?: unknown })?.order_id ?? "").replace(/[^0-9]/g, "");
  if (orderId) {
    void prisma.preorderReservation.findMany({ where: { shop, shopifyOrderId: orderId }, select: { variantId: true } })
      .then((rows) => { if (rows.length) requestShelfSync(rows.map((r) => r.variantId), "refund"); })
      .catch((e) => console.warn("[preorder refund webhook] failed:", e instanceof Error ? e.message : e));
  }
  return new Response(null, { status: 200 });
};
