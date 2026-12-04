import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { parsePortalThreadQuery, readPortalRequestIdentity, isSameOriginPortalMutation, canReadPortalPage, canReadPortalCollectionKind, canReadPortalSupplierOrderParent, canReadPortalSampleNoteParent } from "../mcp/portal-session.server.mjs";
import { logicalThreadGroupKey } from "../mcp/logical-message-identity.js";
import { threadReadSnapshotFilter } from "../mcp/thread-read-snapshot.js";
import { validFabricMessageSheets } from "../mcp/fabric-message-rows.js";
import { NOTE_RECORD_USER_ID, upsertNoteRecord } from "../portal-messages.server";

// Threads a user has marked "handled". Single settings row: { [threadKey]: {by, at} }.
export const THREADS_RESOLVED_KEY = "portal-threads-resolved-v1";

// Gate actual cell access before legacy note/receipt behavior.
// Transactional authorization and legacy-note materialization migration still required before deployment.
async function authorizeThread(identity: NonNullable<Awaited<ReturnType<typeof readPortalRequestIdentity>>>, where: {entityType:string;orderId:number;entityKey:string|null;field:string}) {
  const {entityType, orderId, entityKey, field} = where;
  if (entityType === "supplier_order") {
    if (entityKey !== null) return false;
    return field === "sample_notes"
      ? canReadPortalSampleNoteParent(prisma, identity, orderId, entityType, field, entityKey)
      : canReadPortalSupplierOrderParent(prisma, identity, orderId, field);
  }
  if (entityType === "collection_row") {
    if (orderId <= 0 || !entityKey || !["factoryNotes","notes","loadingNotes"].includes(field) ||
        (!canReadPortalPage(identity, "collections") && !canReadPortalPage(identity, "jj-new-products"))) return false;
    const parent = await prisma.collection.findUnique({where:{id:orderId},select:{kind:true,rows:true}});
    return !!parent && canReadPortalCollectionKind(identity,parent.kind) &&
      Array.isArray(parent.rows) && parent.rows.filter(row => row && typeof row === "object" && !Array.isArray(row) && row.__rowKey === entityKey).length === 1;
  }
  if (entityType === "fabric_row") {
    if (orderId !== 0 || !entityKey || field !== "notes" || !canReadPortalPage(identity, "fabric")) return false;
    const setting = await prisma.portalSetting.findUnique({where:{key:"production-portal-fabric-manual-sheets-v1"},select:{value:true}});
    if (!validFabricMessageSheets(setting?.value)) return false;
    let count = 0, visible = false;
    for (const sheet of setting!.value as unknown as {name:string;headers:string[];rows:unknown[][]}[]) {
      const i = sheet.headers.findIndex(h => typeof h === "string" && h.trim() === "__rowKey");
      if (i < 0) continue;
      const hidden = ["new fabric on order","fabric on order"].includes(sheet.name.trim().toLowerCase().replace(/\s+/g," "));
      for (const row of sheet.rows) {
        if (typeof row[i] === "string" && (row[i] as string).trim() === entityKey) {
          count++;
          if (!hidden) visible = true;
        }
      }
    }
    return count === 1 && visible;
  }
  return false;
}

// Returns the full thread for a cell — top-level mention + every
// reply — ordered chronologically. The thread side panel calls this
// to populate the message list.
//
// Query params:
//   thread (required): "<entityType>:<entityId>:<entityKey>:<field>"
// POST with markRead=1 explicitly marks the current user\'s returned unread copies.
// GET never updates read receipts, even if the old markRead flag is supplied.
//
// Response: { messages: PortalMessage[] }
export const loader = async ({ request }: LoaderFunctionArgs) => readThread(request, false);

export const action = async ({ request }: ActionFunctionArgs) => {
  if (request.method !== "POST") return Response.json({ error: "Method not allowed" }, { status: 405, headers: { Allow: "POST", "Cache-Control": "private, no-store" } });
  if (!isSameOriginPortalMutation(request)) return Response.json({ error: "Forbidden" }, { status: 403, headers: { "Cache-Control": "private, no-store" } });
  if (new URL(request.url).searchParams.get("markRead") !== "1") return Response.json({ error: "Invalid receipt request" }, { status: 400, headers: { "Cache-Control": "private, no-store" } });
  return readThread(request, true);
};

async function readThread(request: Request, markRead: boolean) {
  const url = new URL(request.url);
  const parsed = parsePortalThreadQuery(url.searchParams);
  if (!parsed) return Response.json({ messages: [] }, { status: 400, headers: { "Cache-Control": "private, no-store" } });
  const identity = await readPortalRequestIdentity(prisma, request, process.env.PORTAL_SESSION_SECRET);
  if (!identity) return Response.json({ error: "Unauthorized" }, { status: 401, headers: { "Cache-Control": "private, no-store" } });
  const { thread, where } = parsed;
  if (!await authorizeThread(identity, where)) return Response.json({ error: "Forbidden" }, { status: 403, headers: { "Cache-Control": "private, no-store" } });
  const { entityType, orderId: entityId, entityKey, field } = where;
  const currentUserId = identity.id;
  // Older collection notes that were never synced (e.g. no @-tag) have no
  // message yet — create the note record from the cell text so the drawer
  // always shows the note.
  if (entityType === "collection_row" && entityKey) {
    const hasTop = await prisma.portalMessage.count({ where: { ...where, parentMessageId: null } }).catch(() => 1);
    if (!hasTop) {
      const coll = await prisma.collection.findUnique({ where: { id: entityId }, select: { rows: true } }).catch(() => null);
      const rows = Array.isArray(coll?.rows) ? (coll!.rows as Array<Record<string, unknown>>) : [];
      const row = rows.find((r) => String(r?.__rowKey ?? "") === entityKey);
      const text = String(row?.[field] ?? "").trim();
      if (text) {
        await upsertNoteRecord({
          entityType, orderId: entityId, entityKey, field, text,
          fromName: null,
          productTitle: String(row?.name ?? row?.title ?? "") || null,
        }).catch(() => {});
      }
    }
  }
  const rawMessages = await prisma.portalMessage.findMany({
    where,
    orderBy: { createdAt: "asc" },
  });
  // A single logical note/reply is stored as ONE ROW PER RECIPIENT (so the
  // unread bell stays simple). For the thread view we want each note once, so
  // GROUP those per-recipient copies — same parent, author and body — keeping
  // the earliest as the representative. The copies also tell us, per logical
  // message: who has READ it (seenBy = recipients with readAt set, for the
  // "Seen by" receipt) and whether it is still UNREAD FOR ME (the current
  // user's own copy has readAt === null — drives the "New" divider). This is
  // computed BEFORE the markRead update below so the boundary survives opening.
  const groups = new Map<string, typeof rawMessages>();
  const order: string[] = [];
  for (const m of rawMessages) {
    const key = logicalThreadGroupKey(m);
    if (!groups.has(key)) { groups.set(key, []); order.push(key); }
    groups.get(key)!.push(m);
  }
  // Show the note record (the cell's CURRENT text) as the original note.
  const noteIdx = order.findIndex((k) => groups.get(k)!.some((m: { userId: string; parentMessageId: number | null }) => m.userId === NOTE_RECORD_USER_ID && m.parentMessageId === null));
  if (noteIdx > 0) order.unshift(...order.splice(noteIdx, 1));
  const messages = order.map((key) => {
    const copies = groups.get(key)!;
    const rep = copies[0];
    const author = (rep.fromName ?? rep.userName ?? "").toLowerCase();
    const seenBy = new Set<string>();
    let unreadForMe = false;
    for (const c of copies) {
      if (currentUserId && c.userId === currentUserId && c.readAt === null) unreadForMe = true;
      if (c.readAt && (c.userName ?? "").trim() && (c.userName ?? "").toLowerCase() !== author) seenBy.add(c.userName);
    }
    return { ...rep, seenBy: Array.from(seenBy), unreadForMe };
  });

  // Thread-level "resolved" flag — stored in a single settings map keyed by the
  // full thread string, so no per-thread rows or schema change.
  let resolved = false;
  let resolvedBy: string | null = null;
  let resolvedAt: string | null = null;
  try {
    const setting = await prisma.portalSetting.findUnique({ where: { key: THREADS_RESOLVED_KEY }, select: { value: true } });
    const map = (setting?.value && typeof setting.value === "object" && !Array.isArray(setting.value))
      ? (setting.value as Record<string, { by?: string; at?: string }>) : {};
    const r = map[thread];
    if (r) { resolved = true; resolvedBy = r.by ?? null; resolvedAt = r.at ?? null; }
  } catch { /* best-effort */ }

  if (markRead && currentUserId) {
    await prisma.portalMessage.updateMany({
      where: { ...where, ...threadReadSnapshotFilter(rawMessages, currentUserId) },
      data: { readAt: new Date() },
    });
  }

  return Response.json({ messages, resolved, resolvedBy, resolvedAt }, { headers: { "Cache-Control": "private, no-store" } });
};
