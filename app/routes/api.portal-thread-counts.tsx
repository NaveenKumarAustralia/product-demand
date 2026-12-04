import type { LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { parsePortalCountParent, readPortalRequestIdentity, canReadPortalPage, canReadPortalCollectionKind, filterPortalSupplierCountGroups } from "../mcp/portal-session.server.mjs";
import { validFabricMessageSheets } from "../mcp/fabric-message-rows.js";

const noStore = { "Cache-Control": "private, no-store" };
const collectionFields = new Set(["factoryNotes", "notes", "loadingNotes"]);

// Counts are derived from the same snapshot as current staff and parent permissions.
// This read endpoint must never initialize note records or update read receipts.
export const loader = async ({ request }: LoaderFunctionArgs) => {
  const params = new URL(request.url).searchParams;
  const types = params.getAll("entityType");
  const entityType = types[0];
  const parent = parsePortalCountParent(params);
  const json = (value: unknown, status = 200) => Response.json(value, { status, headers: noStore });
  return prisma.$transaction(async tx => {
    const identity = await readPortalRequestIdentity(tx, request, process.env.PORTAL_SESSION_SECRET);
    if (!identity) return json({ error: "Unauthorized" }, 401);
    if (types.length !== 1 || !parent.valid || !["supplier_order", "collection_row", "fabric_row"].includes(entityType)) {
      return json({ error: "Invalid count scope" }, 400);
    }

    const where: { entityType: string; orderId?: number } = { entityType };
    if (parent.id !== null) where.orderId = parent.id;
    const page = (name: string) => canReadPortalPage(identity, name);
    let allowedKeys: Set<string> | null = null;
    if (entityType === "supplier_order") {
      if (!page("restock") && !page("jj-restock") && !page("samples")) return json({ error: "Forbidden" }, 403);
    } else if (entityType === "collection_row") {
      if (parent.id === null) return json({ error: "Collection parent required" }, 400);
      if (!page("collections") && !page("jj-new-products")) return json({ error: "Forbidden" }, 403);
      const collection = await tx.collection.findUnique({ where: { id: parent.id }, select: { kind: true, rows: true } });
      if (!collection || !canReadPortalCollectionKind(identity, collection.kind)) return json({ error: "Forbidden" }, 403);
      const keys = new Map<string, number>();
      for (const row of Array.isArray(collection.rows) ? collection.rows : []) {
        if (!row || typeof row !== "object" || Array.isArray(row)) continue;
        const key = row.__rowKey;
        if (typeof key === "string" && key && !key.includes(":")) keys.set(key, (keys.get(key) ?? 0) + 1);
      }
      allowedKeys = new Set([...keys].filter(([, n]) => n === 1).map(([key]) => key));
    } else {
      if (!page("fabric")) return json({ error: "Forbidden" }, 403);
      if (parent.id !== null) return json({ error: "Invalid fabric parent" }, 400);
      where.orderId = 0;
      const setting = await tx.portalSetting.findUnique({ where: { key: "production-portal-fabric-manual-sheets-v1" }, select: { value: true } });
      const value = setting?.value;
      if (!validFabricMessageSheets(value)) return json({ error: "Fabric scope unavailable" }, 409);
      const keys = new Map<string, number>(), visible = new Set<string>();
      for (const sheet of value as unknown as {name:string;headers:string[];rows:unknown[][]}[]) {
        const i = sheet.headers.findIndex(h => typeof h === "string" && h.trim() === "__rowKey");
        if (i < 0) continue;
        const hidden = ["new fabric on order", "fabric on order"].includes(sheet.name.trim().toLowerCase().replace(/\s+/g, " "));
        for (const row of sheet.rows) {
          const raw = row[i];
          if (typeof raw !== "string") continue;
          const key = raw.trim();
          if (!key || key.includes(":")) continue;
          keys.set(key, (keys.get(key) ?? 0) + 1);
          if (!hidden) visible.add(key);
        }
      }
      allowedKeys = new Set([...visible].filter(key => keys.get(key) === 1));
    }

    const totals = await tx.portalMessage.groupBy({ by: ["orderId", "entityKey", "field"], where, _count: { _all: true } });
    const permitted = entityType === "supplier_order"
      ? await filterPortalSupplierCountGroups(tx, identity, totals) as typeof totals
      : totals.filter(t => t.entityKey !== null && allowedKeys?.has(t.entityKey) &&
          (entityType === "fabric_row" ? t.field === "notes" : collectionFields.has(t.field)));
    const unread = await tx.portalMessage.groupBy({
      by: ["orderId", "entityKey", "field"],
      where: { ...where, userId: identity.id, readAt: null },
      _count: { _all: true },
    });
    const localKey = (t: {orderId:number;entityKey:string|null;field:string}) => `${t.orderId}:${t.entityKey ?? ""}:${t.field}`;
    const unreadMap = new Map(unread.map(t => [localKey(t), t._count._all]));
    return json({ counts: permitted.map(t => ({
      key: `${entityType}:${localKey(t)}`, total: t._count._all, unread: unreadMap.get(localKey(t)) ?? 0,
    })) });
  }, { isolationLevel: "RepeatableRead" });
};
