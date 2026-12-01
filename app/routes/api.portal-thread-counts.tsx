import type { LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { readPortalRequestIdentity, canReadPortalCollectionParent, canReadPortalThreadPage, portalSupplierThreadCountFilter } from "../mcp/portal-session.server.mjs";

// Returns total + per-user-unread message counts grouped by thread
// key for a given entityType (and optionally entityId). Used by the
// per-cell 💬 badge across the portal pages.
//
// Query params:
//   entityType (required): "supplier_order" | "collection_row" | etc.
//   entityId (optional): restrict to one parent record
//
// Response: { counts: Array<{ key, total, unread }> }
// key = `<entityType>:<orderId>:<entityKey || "">:<field>`
export const loader = async ({ request }: LoaderFunctionArgs) => {
  const identity = await readPortalRequestIdentity(prisma, request, process.env.PORTAL_SESSION_SECRET);
  if (!identity) return new Response("Unauthorized", { status: 401, headers: { "Cache-Control": "no-store" } });
  const url = new URL(request.url);
  const entityType = url.searchParams.get("entityType")?.trim();
  if (!entityType) return Response.json({ counts: [] }, { headers: { "Cache-Control": "no-store" } });
  if (entityType !== "supplier_order" && !canReadPortalThreadPage(identity, entityType)) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
  const entityIdRaw = url.searchParams.get("entityId");
  const entityId = entityIdRaw ? Number(entityIdRaw) : null;

  const where: Record<string, unknown> = { entityType };
  if (entityType === "supplier_order") {
    const filter = portalSupplierThreadCountFilter(identity);
    if (!filter) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
    Object.assign(where, filter);
  }
  if (entityIdRaw !== null && (!Number.isSafeInteger(entityId) || Number(entityId) < 0 || !entityIdRaw.trim())) return new Response("Invalid entity", { status: 400, headers: { "Cache-Control": "no-store" } });
  if (entityType === "collection_row" && (entityId === null || !(await canReadPortalCollectionParent(prisma, identity, entityId)))) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
  if (entityId !== null) where.orderId = entityId;

  const totals = await prisma.portalMessage.groupBy({
    by: ["orderId", "entityKey", "field"],
    where,
    _count: { _all: true },
  });

  // Pull the current user's unread tally per group so the badge can
  // show "3 / 5" (3 unread of 5 total) inline.
  let unreadMap = new Map<string, number>();
  const currentUserId = identity.id;
  if (currentUserId) {
    const unread = await prisma.portalMessage.groupBy({
      by: ["orderId", "entityKey", "field"],
      where: { ...where, userId: currentUserId, readAt: null },
      _count: { _all: true },
    });
    unreadMap = new Map(unread.map((u) => [`${u.orderId}:${u.entityKey ?? ""}:${u.field}`, u._count._all]));
  }

  const counts = totals.map((t) => {
    const localKey = `${t.orderId}:${t.entityKey ?? ""}:${t.field}`;
    return {
      key: `${entityType}:${localKey}`,
      total: t._count._all,
      unread: unreadMap.get(localKey) ?? 0,
    };
  });
  return Response.json({ counts }, { headers: { "Cache-Control": "no-store" } });
};
