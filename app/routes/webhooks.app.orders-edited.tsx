import type { ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { authenticate } from "../shopify.server";
import { requestShelfSync } from "../preorder/preorder-release.server";

// orders/edited → staff added/removed items on an order. Re-run the FIFO shelf
// rule for that order's pre-order sizes now (a removed pre-order line's booking
// closes; an edit can also change who is next in line).
export const action = async ({ request }: ActionFunctionArgs) => {
  const { shop, payload } = await authenticate.webhook(request);
  const edit = (payload as { order_edit?: { order_id?: unknown } })?.order_edit;
  const orderId = String(edit?.order_id ?? "").replace(/[^0-9]/g, "");
  if (orderId) {
    void prisma.preorderReservation.findMany({ where: { shop, shopifyOrderId: orderId }, select: { variantId: true } })
      .then((rows) => { if (rows.length) requestShelfSync(rows.map((r) => r.variantId), "order edited"); })
      .catch((e) => console.warn("[preorder order-edit webhook] failed:", e instanceof Error ? e.message : e));
  }
  return new Response(null, { status: 200 });
};
