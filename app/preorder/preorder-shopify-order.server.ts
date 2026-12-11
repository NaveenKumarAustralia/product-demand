import prisma from "../db.server";
import {
  PreorderCapacityError,
  fulfillPreorderOrder,
  releasePreorderOrder,
  reservePreorderLine,
} from "./preorder-allocation.server";
import {
  KARMA_EAST_PREORDER_PLAN_PREFIX,
  preorderBatchIdFromPlanName,
  preorderText,
  type ShopifyOrderPayload,
} from "./preorder-shopify-order-normalize";
import { getOfflineToken, addOrderTags, holdAllReservedPreorderLines, holdOrderOpenFulfillmentOrders } from "./preorder-fulfillment.server";
import { marketFromDestination } from "./preorder-rules.server";
import { captureNoPlanLinesForOrder, type PreorderPlacedItem } from "./preorder-missed-capture.server";
import { reconcilePreorderInventoryPolicyForVariants } from "./preorder-inventory-policy.server";
import { sendPreorderPlacedEvent } from "./preorder-klaviyo.server";
import { requestShelfSync, invalidateWatchedInventoryItems } from "./preorder-release.server";

const API_VERSION = "2025-10";

function numericId(value: string) {
  return String(value ?? "").split("/").pop()?.replace(/[^0-9]/g, "") ?? "";
}

// The ORDERS_CREATE REST webhook payload does NOT expose the selling plan in the
// field our REST normalizer expected, so preorder lines were silently missed
// (order paid, nothing reserved). Read the order back via GraphQL, where the
// selling plan is reliably available as LineItem.sellingPlan.name, and normalize
// from that. This is the authoritative source and keeps the webhook correct
// regardless of REST payload shape.
async function fetchPreorderOrderViaGraphql(shop: string, orderIdNumeric: string) {
  const session = await prisma.session.findFirst({
    where: { shop, isOnline: false, accessToken: { not: "" } },
    orderBy: { expires: "desc" },
    select: { accessToken: true },
  });
  if (!session?.accessToken) throw new PreorderCapacityError("Offline Shopify session missing; cannot read order for preorder reservation.");

  const response = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": session.accessToken },
    body: JSON.stringify({
      query: `#graphql
        query PreorderOrder($id: ID!) {
          order(id: $id) {
            id name email
            shippingAddress { countryCodeV2 firstName }
            billingAddress { countryCodeV2 firstName }
            lineItems(first: 100) {
              nodes { id quantity sku title image { url } variant { id title } sellingPlan { name } }
            }
          }
        }
      `,
      variables: { id: `gid://shopify/Order/${orderIdNumeric}` },
    }),
  });
  if (!response.ok) throw new PreorderCapacityError(`Shopify returned HTTP ${response.status} reading the order.`);
  const json = await response.json() as {
    data?: { order?: {
      id: string; name: string | null; email: string | null;
      shippingAddress?: { countryCodeV2?: string | null; firstName?: string | null } | null;
      billingAddress?: { countryCodeV2?: string | null; firstName?: string | null } | null;
      lineItems?: { nodes?: Array<{
        id: string; quantity: number; sku: string | null; title: string | null;
        image?: { url?: string | null } | null;
        variant?: { id?: string | null; title?: string | null } | null;
        sellingPlan?: { name?: string | null } | null;
      }> };
    } };
    errors?: Array<{ message?: string }>;
  };
  if (json.errors?.length) throw new PreorderCapacityError(json.errors.map((error) => error.message || "Shopify GraphQL error").join("; "));
  const order = json.data?.order;
  if (!order) return null;

  const country = String(order.shippingAddress?.countryCodeV2 || order.billingAddress?.countryCodeV2 || "").toUpperCase();
  const market = country === "US" ? "USA" as const : "AU" as const;
  const allNodes = order.lineItems?.nodes ?? [];
  const lines = allNodes
    .filter((line) => (line.sellingPlan?.name ?? "").startsWith(KARMA_EAST_PREORDER_PLAN_PREFIX))
    .map((line) => ({
      shopifyLineItemId: numericId(line.id),
      productId: null as string | null,
      variantId: String(line.variant?.id ?? ""),
      variantTitle: line.variant?.title ?? line.title ?? null,
      productTitle: line.title ?? null,
      sku: line.sku ?? null,
      quantity: Number(line.quantity),
      sellingPlanName: line.sellingPlan?.name ?? "",
      preferredSupplierOrderId: preorderBatchIdFromPlanName(line.sellingPlan?.name),
    }));
  // Lines WITHOUT our selling plan (Shop Pay / express / any no-plan path) — the
  // webhook captures the ones that are live pre-order variants in real time.
  const noPlanLines = allNodes
    .filter((line) => !(line.sellingPlan?.name ?? "").startsWith(KARMA_EAST_PREORDER_PLAN_PREFIX) && line.variant?.id && Number(line.quantity) > 0)
    .map((line) => ({
      lineId: numericId(line.id),
      variantId: String(line.variant?.id ?? ""),
      qty: Number(line.quantity),
      title: line.title ?? null,
      size: line.variant?.title ?? null,
      image: line.image?.url ?? null,
    }));

  return {
    shopifyOrderId: numericId(order.id),
    shopifyOrderName: order.name ?? null,
    customerEmail: order.email ?? null,
    customerFirstName: order.shippingAddress?.firstName ?? order.billingAddress?.firstName ?? null,
    market,
    lines,
    noPlanLines,
    totalLines: allNodes.length,
  };
}

// Fire the Klaviyo "Pre-order Placed" event so the customer gets a branded email
// telling them their order includes a pre-order and its dispatch date. The app is
// the source of truth (it just reserved/held the line), so this reaches EVERY
// pre-order on EVERY checkout path — button, Shop Pay, PayPal, express — which the
// Shopify confirmation email cannot do for no-plan orders. Best-effort: never let
// a notification failure break order processing. Idempotent per order (unique_id).
async function firePreorderPlacedEvent(
  shop: string,
  orderId: string,
  orderName: string | null,
  email: string | null,
  customerName: string | null,
  market: "AU" | "USA",
  items: PreorderPlacedItem[],
) {
  if (!email || !items.length) return;
  try {
    await sendPreorderPlacedEvent({ shop, orderId, orderName, email, customerName, market, items });
  } catch (error) {
    // Not connected yet (no KLAVIYO_PRIVATE_API_KEY) or a transient API error —
    // log and move on. The reservation/hold already succeeded.
    console.warn("[preorder] Klaviyo pre-order-placed event skipped:", error instanceof Error ? error.message : error);
  }
}

export async function processShopifyOrderCreated(shop: string, payload: unknown) {
  const restOrder = (payload && typeof payload === "object" ? payload : {}) as { id?: unknown };
  const orderIdNumeric = String(restOrder.id ?? "").replace(/[^0-9]/g, "");
  if (!orderIdNumeric) return { preorder: false, reservations: 0 };

  const normalized = await fetchPreorderOrderViaGraphql(shop, orderIdNumeric);
  if (!normalized) return { preorder: false, reservations: 0 };
  if (!normalized.shopifyOrderId) throw new PreorderCapacityError("Shopify preorder order ID is missing.");

  // Real-time missed-capture: pull in any line that bought a LIVE pre-order
  // variant with NO selling plan (Shop Pay / express / any no-plan path) the
  // instant the order lands — reserve + tag + hold. This is what makes every
  // checkout path a proper pre-order without waiting for the scheduler.
  let capturedMissed = 0;
  const noPlanItems: PreorderPlacedItem[] = [];
  if (normalized.noPlanLines.length) {
    try {
      const r = await captureNoPlanLinesForOrder(shop, orderIdNumeric, normalized.shopifyOrderName, normalized.market, normalized.noPlanLines, normalized.customerEmail);
      capturedMissed = r.captured;
      noPlanItems.push(...r.items);
    } catch (error) {
      console.warn("[preorder] real-time missed capture failed:", error instanceof Error ? error.message : error);
    }
  }

  // A new size may now have a booking → let the inventory webhook watch it.
  if (capturedMissed > 0 || normalized.lines.length > 0) invalidateWatchedInventoryItems();

  // Klaviyo "Pre-order Placed" email fires ONLY for NO-PLAN lines (Shop Pay /
  // PayPal / express). Plan/button orders already show the pre-order block in the
  // Shopify order-confirmation email, so we deliberately don't double-email them.
  // A mixed order (plan + no-plan line) still notifies about its no-plan line only.
  await firePreorderPlacedEvent(shop, orderIdNumeric, normalized.shopifyOrderName, normalized.customerEmail, normalized.customerFirstName, normalized.market, noPlanItems);

  // No lines carry our selling plan → nothing more to reserve via the plan path.
  // Still run the ONE unified hold so the no-plan line(s) get held together.
  if (!normalized.lines.length) {
    if (capturedMissed > 0) {
      try {
        const token = await getOfflineToken(shop);
        if (token) {
          const { wholeOrderHeld, lineCount } = await holdAllReservedPreorderLines(shop, token, orderIdNumeric);
          if (wholeOrderHeld) await addOrderTags(shop, token, orderIdNumeric, ["pre-order-hold"]);
          console.log(`[preorder] ${shop} order ${orderIdNumeric}: unified hold (no-plan only) — ${lineCount} line(s), wholeOrderHeld=${wholeOrderHeld}.`);
        }
      } catch (error) {
        console.warn("[preorder] unified hold (no-plan only) failed:", error instanceof Error ? error.message : error);
      }
    }
    // Flip any now-full variant to DENY so further express/Shop Pay checkouts
    // can't oversell past the batch (matches the pre-order button's capacity gate).
    await reconcilePreorderInventoryPolicyForVariants(shop, normalized.noPlanLines.map((line) => line.variantId)).catch(() => undefined);
    return { preorder: capturedMissed > 0, reservations: capturedMissed };
  }

  // Tag the order so Pick Pack handles it: a fully pre-order order gets
  // `pre-order-hold` (Pick Pack sets it aside entirely); a mixed order gets
  // `pre-order` (Pick Pack hides just the pre-order line). Needs write_orders
  // (granted on re-auth) — fails soft until then. Tags before allocating so the
  // pick-pack team never treats it as normal even if allocation needs review.
  // A fully pre-order order: every line is a pre-order. A mixed order has some
  // in-stock lines too.
  const fullyPreorder = normalized.totalLines > 0 && normalized.lines.length >= normalized.totalLines;
  try {
    const token = await getOfflineToken(shop);
    if (token) {
      const batchIds = Array.from(new Set(normalized.lines.map((line) => line.preferredSupplierOrderId).filter(Boolean)));
      const tags = ["pre-order", ...batchIds.map((id) => `pre-order-batch-${id}`)];
      if (fullyPreorder) tags.push("pre-order-hold");
      await addOrderTags(shop, token, orderIdNumeric, tags);
    }
  } catch (error) {
    console.warn("[preorder] order tagging failed (needs write_orders?):", error instanceof Error ? error.message : error);
  }

  try {
    let reservations = 0;
    let earliestShipMs: number | null = null;
    for (const line of normalized.lines) {
      if (!line.shopifyLineItemId || !line.variantId || !Number.isInteger(line.quantity) || line.quantity <= 0) {
        throw new PreorderCapacityError("Shopify preorder line is missing a valid line ID, variant ID or quantity.");
      }
      if (!line.preferredSupplierOrderId) {
        throw new PreorderCapacityError(
          `Shopify preorder line ${line.shopifyLineItemId} is missing its production batch reference. The order has not been allocated automatically.`,
        );
      }
      // The pool is the BATCH's market (where its stock lands), not the
      // customer's country: a US customer pre-ordering from an AU batch is still
      // an AU-batch booking (ships from AU). Using the customer's country made
      // those bookings fail and left the order un-held.
      const batchDest = (await prisma.supplierOrder.findUnique({ where: { id: line.preferredSupplierOrderId }, select: { destination: true } }).catch(() => null))?.destination ?? null;
      const batchMarket = marketFromDestination(batchDest) ?? normalized.market;
      const rows = await reservePreorderLine({
        shop,
        shopifyOrderId: normalized.shopifyOrderId,
        shopifyOrderName: normalized.shopifyOrderName,
        shopifyLineItemId: line.shopifyLineItemId,
        productId: line.productId,
        variantId: line.variantId,
        variantTitle: line.variantTitle,
        sku: line.sku,
        market: batchMarket,
        quantity: line.quantity,
        customerEmail: normalized.customerEmail,
        preferredSupplierOrderId: line.preferredSupplierOrderId,
      });
      reservations += rows.reduce((sum, row) => sum + row.quantity, 0);
      for (const row of rows) {
        const t = row.expectedShipDate ? new Date(row.expectedShipDate).getTime() : NaN;
        if (Number.isFinite(t) && (earliestShipMs === null || t < earliestShipMs)) earliestShipMs = t;
      }
    }

    // ONE unified hold for the WHOLE order — plan/button lines AND any express/
    // no-plan lines captured earlier — driven by the reservation ledger. Holding
    // each subset separately would clobber the other (every hold pass releases
    // all holds then re-holds only its own lines), which left one pre-order line
    // un-held on mixed orders. Non-fatal: reservations already succeeded; the
    // stock-aware auto-release later releases every hold on the order at once.
    void earliestShipMs; // (dispatch is recomputed from the ledger inside the hold)
    try {
      const token = await getOfflineToken(shop);
      if (token) {
        const { wholeOrderHeld, lineCount } = await holdAllReservedPreorderLines(shop, token, orderIdNumeric);
        if (wholeOrderHeld) await addOrderTags(shop, token, orderIdNumeric, ["pre-order-hold"]);
        console.log(`[preorder] ${shop} order ${orderIdNumeric}: unified hold — ${lineCount} pre-order line(s), wholeOrderHeld=${wholeOrderHeld}.`);
      }
    } catch (error) {
      console.warn("[preorder] unified hold failed:", error instanceof Error ? error.message : error);
    }

    // If a piece is actually on the shelf for this customer (stock came back
    // while the page still showed Pre-order), release it now instead of waiting.
    requestShelfSync(normalized.lines.map((line) => line.variantId), "new button pre-order");

    // Keep each variant's inventory policy in step with remaining capacity, so a
    // batch that just filled up blocks express/Shop Pay/PayPal checkouts too —
    // they can no longer oversell past the batch and create un-holdable ghosts.
    await reconcilePreorderInventoryPolicyForVariants(shop, [
      ...normalized.lines.map((line) => line.variantId),
      ...normalized.noPlanLines.map((line) => line.variantId),
    ]).catch(() => undefined);

    return { preorder: true, reservations, market: normalized.market };
  } catch (error) {
    await releasePreorderOrder(shop, normalized.shopifyOrderId).catch(() => undefined);
    // The customer bought with the Pre-order button, so there is no piece for
    // them yet. Never let it reach the picking app as a normal order: hold the
    // pre-order lines and tag it for staff (more pieces on the batch, or refund).
    try {
      const token = await getOfflineToken(shop);
      if (token) {
        await holdOrderOpenFulfillmentOrders(shop, token, orderIdNumeric, "Pre-order could not be booked to a batch — needs staff check");
        await addOrderTags(shop, token, orderIdNumeric, ["pre-order", "pre-order-hold", "pre-order-overbooked"]);
      }
    } catch (e) {
      console.warn("[preorder] overbooked hold failed:", e instanceof Error ? e.message : e);
    }
    await prisma.activityLog.create({
      data: {
        userName: "Shopify webhook",
        action: "preorder_allocation_failed",
        entity: "shopify_order",
        entityId: normalized.shopifyOrderId,
        entityName: normalized.shopifyOrderName,
        field: "reservation",
        toValue: error instanceof Error ? error.message : "Unknown preorder allocation error",
      },
    }).catch(() => undefined);
    throw error;
  }
}

export async function processShopifyOrderCancelled(shop: string, payload: unknown) {
  const order = (payload && typeof payload === "object" ? payload : {}) as ShopifyOrderPayload;
  const orderId = preorderText(order.id);
  if (!orderId) return { released: 0 };
  // Grab the affected variants before releasing so we can re-open capacity.
  const variantIds = (await prisma.preorderReservation.findMany({ where: { shop, shopifyOrderId: orderId }, select: { variantId: true } })).map((r) => r.variantId);
  const result = await releasePreorderOrder(shop, orderId);
  // Cancelling frees capacity → a previously-full variant can sell again (CONTINUE).
  await reconcilePreorderInventoryPolicyForVariants(shop, variantIds).catch(() => undefined);
  // A cancelled order can free a shelf piece for the next customer in line — run
  // the FIFO shelf rule for those sizes now.
  if (variantIds.length) requestShelfSync(variantIds, "order cancelled");
  return { released: result.count };
}

export async function processShopifyOrderFulfilled(shop: string, payload: unknown) {
  const order = (payload && typeof payload === "object" ? payload : {}) as ShopifyOrderPayload;
  const orderId = preorderText(order.id);
  if (!orderId) return { fulfilled: 0 };
  const variantIds = (await prisma.preorderReservation.findMany({ where: { shop, shopifyOrderId: orderId }, select: { variantId: true } })).map((r) => r.variantId);
  const result = await fulfillPreorderOrder(shop, orderId);
  // Keep the policy in step with capacity after fulfilment.
  await reconcilePreorderInventoryPolicyForVariants(shop, variantIds).catch(() => undefined);
  return { fulfilled: result.count };
}
