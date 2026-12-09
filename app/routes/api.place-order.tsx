import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { syncOrderNoteMessages } from "../portal-messages.server";
import { authorizeApiRequest } from "../api-auth.server";
import { getOfflineToken } from "../preorder/preorder-fulfillment.server";
import { defaultGroup, groupFromOptions, parseVirtualProductId, realProductGid, sizeFromOptions, virtualProductId, virtualProductTitle } from "../variant-group";

type PlaceLine = { variantId: string; variantTitle: string; sku?: string; barcode?: string; qtyOrdered: number; costPrice?: number };

/**
 * Length option support: a product with Size + Length (e.g. "M / Tall") is
 * split into one restock row per length. Returns the lines grouped by row id
 * ("<gid>" for the default length, "<gid>#length=Tall" for others) with each
 * line relabelled to its plain size. Products without a Length option (or when
 * Shopify can't be reached) come back as one group, unchanged.
 */
async function splitLinesByLength(shop: string, productId: string, productTitle: string, lines: PlaceLine[]): Promise<Array<{ productId: string; productTitle: string; lines: PlaceLine[] }>> {
  const single = [{ productId, productTitle, lines }];
  if (parseVirtualProductId(productId).group) return single; // caller already sent a row id
  if (!lines.some((l) => String(l.variantTitle ?? "").includes(" / "))) return single;
  const token = await getOfflineToken(shop).catch(() => null);
  if (!token) return single;
  type LengthProduct = { title?: string; options?: Array<{ name?: string; optionValues?: Array<{ name?: string }> }>; variants?: { nodes?: Array<{ id?: string; selectedOptions?: Array<{ name?: string; value?: string }> }> } };
  let product: LengthProduct | null = null;
  try {
    const res = await fetch(`https://${shop}/admin/api/2025-10/graphql.json`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
      body: JSON.stringify({ query: `query($id:ID!){ product(id:$id){ title options { name optionValues { name } } variants(first:100){ nodes { id selectedOptions { name value } } } } }`, variables: { id: realProductGid(productId) } }),
    });
    if (res.ok) product = ((await res.json()) as { data?: { product?: LengthProduct | null } }).data?.product ?? null;
  } catch { /* fall through */ }
  const nodes = product?.variants?.nodes ?? [];
  if (!nodes.some((n) => groupFromOptions(n.selectedOptions) != null)) return single;
  const def = defaultGroup(product?.options);
  const byVariant = new Map<string, Array<{ name?: string; value?: string }>>(nodes.map((n) => [String(n.id ?? ""), n.selectedOptions ?? []]));
  const groups = new Map<string, { productId: string; productTitle: string; lines: PlaceLine[] }>();
  const baseTitle = productTitle || product?.title || "";
  for (const l of lines) {
    const opts = byVariant.get(String(l.variantId));
    const g = opts ? groupFromOptions(opts) : null;
    const rowId = virtualProductId(productId, g, def);
    if (!groups.has(rowId)) groups.set(rowId, { productId: rowId, productTitle: virtualProductTitle(baseTitle, g, def), lines: [] });
    groups.get(rowId)!.lines.push({ ...l, variantTitle: (opts && sizeFromOptions(opts)) || l.variantTitle });
  }
  return Array.from(groups.values());
}

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Authorization, Content-Type, X-Api-Key",
};
const PRODUCT_GROUP_RENAMES: Record<string, string> = {
  "Short Sleeve Dresses": "Dresses",
};

function normalizeProductGroup(value?: string | null) {
  const trimmed = value?.trim() ?? "";
  return PRODUCT_GROUP_RENAMES[trimmed] ?? trimmed;
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  if (request.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: CORS });
  }
  return new Response(null, { status: 405, headers: CORS });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  if (request.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: CORS });
  }

  if (request.method !== "POST") {
    return Response.json({ error: "Method not allowed" }, { status: 405, headers: CORS });
  }

  // Accepts either a Shopify session token from the embedded app or the
  // dashboard's shared secret. See api-auth.server.ts.
  const unauthorized = authorizeApiRequest(request, CORS);
  if (unauthorized) return unauthorized;

  let body: {
    shop: string;
    productId: string;
    productTitle: string;
    productType?: string;
    productImageUrl?: string;
    supplier: string;
    supplierStatus?: string;
    destination?: string;
    poNumber?: string;
    eta?: string;
    notes?: string;
    priority?: string;
    existingOrderId?: number;
    lines?: Array<{
      variantId: string;
      variantTitle: string;
      sku?: string;
      barcode?: string;
      qtyOrdered: number;
      costPrice?: number;
    }>;
  };

  try {
    body = await request.json();
  } catch {
    return Response.json({ error: "Invalid JSON body" }, { status: 400, headers: CORS });
  }

  const { shop, productId, productTitle, productType, productImageUrl, supplier, supplierStatus, destination, poNumber, eta, notes, priority, existingOrderId, lines } = body;
  const normalizedProductType = normalizeProductGroup(productType);

  if (!shop || !productId || !supplier) {
    return Response.json(
      { error: "shop, productId, and supplier are required" },
      { status: 400, headers: CORS },
    );
  }

  const orderLinesRaw = (lines ?? []).filter((line) => Number(line.qtyOrdered || 0) > 0);
  // Size + Length products: one restock row per length (variant-group.ts).
  const rowGroups = await splitLinesByLength(shop, productId, productTitle || "", orderLinesRaw);
  const orderLines = rowGroups.length === 1 ? rowGroups[0].lines : orderLinesRaw;

  if (!orderLines.length && !notes?.trim()) {
    return Response.json(
      { error: "Add at least one quantity or an order note" },
      { status: 400, headers: CORS },
    );
  }

  const totalQty = orderLines.reduce((sum, l) => sum + (l.qtyOrdered || 0), 0);

  try {
    if (existingOrderId != null) {
      const orderId = Number(existingOrderId);
      if (!Number.isInteger(orderId)) {
        return Response.json(
          { error: "existingOrderId must be a valid order id" },
          { status: 400, headers: CORS },
        );
      }

      const rowIdsForProduct = rowGroups.map((g) => g.productId);
      const existingOrder = await prisma.supplierOrder.findFirst({
        where: { id: orderId, shop, productId: { in: Array.from(new Set([productId, ...rowIdsForProduct])) }, status: "open" },
        select: {
          id: true,
          productId: true,
          notes: true,
          totalQty: true,
          lines: {
            select: {
              id: true,
              variantId: true,
              qtyOrdered: true,
            },
          },
        },
      });

      if (!existingOrder) {
        return Response.json(
          { error: "Existing open order was not found for this product" },
          { status: 404, headers: CORS },
        );
      }

      const trimmedNotes = notes?.trim();
      const nextNotes = trimmedNotes
        ? [existingOrder.notes, trimmedNotes].filter(Boolean).join("\n")
        : existingOrder.notes;

      // Only the lines of the existing order's own length row are added to it.
      const existingRowId = (existingOrder as { productId?: string }).productId ?? productId;
      const rowLines = rowGroups.length > 1 ? (rowGroups.find((g) => g.productId === existingRowId)?.lines ?? []) : orderLines;
      if (rowGroups.length > 1 && rowLines.length !== orderLinesRaw.length) {
        return Response.json({ error: "These sizes belong to different lengths (e.g. Regular and Tall). Add them to the matching order for each length." }, { status: 400, headers: CORS });
      }
      const rowTotal = rowLines.reduce((sum, l) => sum + (l.qtyOrdered || 0), 0);
      const order = await prisma.$transaction(async (tx) => {
        const updatedOrder = await tx.supplierOrder.update({
          where: { id: existingOrder.id },
          data: {
            notes: nextNotes || null,
            totalQty: existingOrder.totalQty + rowTotal,
            productType: normalizedProductType || undefined,
            priority: priority || undefined,
          },
          select: { id: true, poNumber: true, totalQty: true },
        });

        for (const line of rowLines) {
          const existingLine = existingOrder.lines.find((item) => item.variantId === line.variantId);
          if (existingLine) {
            await tx.orderLine.update({
              where: { id: existingLine.id },
              data: { qtyOrdered: existingLine.qtyOrdered + line.qtyOrdered },
            });
          } else {
            await tx.orderLine.create({
              data: {
                orderId: existingOrder.id,
                variantId: line.variantId,
                variantTitle: line.variantTitle || "",
                sku: line.sku || null,
                barcode: line.barcode || null,
                qtyOrdered: line.qtyOrdered,
                costPrice: line.costPrice ?? null,
              },
            });
          }
        }

        return updatedOrder;
      });

      await syncOrderNoteMessages({
        orderId: existingOrder.id,
        field: "notes",
        text: nextNotes,
        fromName: "Shopify block",
      });

      return Response.json({ success: true, order }, { headers: CORS });
    }

    // Size + Length product with several lengths in one go → one order per length.
    if (rowGroups.length > 1) {
      const created: Array<{ id: number; poNumber: string | null; totalQty: number }> = [];
      for (const g of rowGroups) {
        const gTotal = g.lines.reduce((sum, l) => sum + (l.qtyOrdered || 0), 0);
        const o = await prisma.supplierOrder.create({
          data: {
            shop, productId: g.productId, productTitle: g.productTitle, productType: normalizedProductType || null, productImageUrl: productImageUrl || null,
            supplier, supplierStatus: supplierStatus || "on_order", destination: destination ? String(destination).trim().slice(0, 64) : null,
            priority: priority || null, poNumber: poNumber || null, eta: eta ? new Date(eta) : null, notes: notes || null, totalQty: gTotal, status: "open",
            lines: { create: g.lines.map((l) => ({ variantId: l.variantId, variantTitle: l.variantTitle || "", sku: l.sku || null, barcode: l.barcode || null, qtyOrdered: l.qtyOrdered, costPrice: l.costPrice ?? null })) },
          },
          select: { id: true, poNumber: true, totalQty: true },
        });
        await syncOrderNoteMessages({ orderId: o.id, field: "notes", text: notes, fromName: "Shopify block" });
        created.push(o);
      }
      return Response.json({ success: true, order: created[0], orders: created }, { headers: CORS });
    }

    const order = await prisma.supplierOrder.create({
      data: {
        shop,
        productId: rowGroups[0].productId,
        productTitle: rowGroups[0].productTitle || productTitle || "",
        productType: normalizedProductType || null,
        productImageUrl: productImageUrl || null,
        supplier,
        // Callers that raise an order from a screen with these controls can set
        // them up front; the product-page block sends neither and still gets the
        // on_order default it always had.
        supplierStatus: supplierStatus || "on_order",
        destination: destination ? String(destination).trim().slice(0, 64) : null,
        priority: priority || null,
        poNumber: poNumber || null,
        eta: eta ? new Date(eta) : null,
        notes: notes || null,
        totalQty,
        status: "open",
        lines: orderLines.length
          ? {
              create: orderLines.map((l) => ({
                variantId: l.variantId,
                variantTitle: l.variantTitle || "",
                sku: l.sku || null,
                barcode: l.barcode || null,
                qtyOrdered: l.qtyOrdered,
                costPrice: l.costPrice ?? null,
              })),
            }
          : undefined,
      },
      select: { id: true, poNumber: true, totalQty: true },
    });

    await syncOrderNoteMessages({
      orderId: order.id,
      field: "notes",
      text: notes,
      fromName: "Shopify block",
    });

    return Response.json({ success: true, order }, { headers: CORS });
  } catch (err) {
    console.error("place-order DB error:", err);
    return Response.json({ error: "Database error" }, { status: 500, headers: CORS });
  }
};
