import type { LoaderFunctionArgs, ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { readPortalRequestIdentity, canReadPortalThreadPage, canReadPortalCollectionParent, isSameOriginPortalMutation } from "../mcp/portal-session.server.mjs";

// Threads a user has marked "handled". Single settings row: { [threadKey]: {by, at} }.
export const THREADS_RESOLVED_KEY = "portal-threads-resolved-v1";

// Returns the full thread for a cell — top-level mention + every
// reply — ordered chronologically. The thread side panel calls this
// to populate the message list.
//
// Query params:
//   thread (required): "<entityType>:<entityId>:<entityKey>:<field>"
// POST (same origin): return the thread and mark only the authenticated user’s copies read.
// GET is read-only.
//
// Response: { messages: PortalMessage[] }
async function readThread(request: Request, markRead: boolean) {
  const identity = await readPortalRequestIdentity(prisma, request, process.env.PORTAL_SESSION_SECRET);
  if (!identity) return new Response("Unauthorized", { status: 401, headers: { "Cache-Control": "no-store" } });
  if (markRead && !isSameOriginPortalMutation(request)) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
  const currentUserId = identity.id;
  const url = new URL(request.url);
  const thread = url.searchParams.get("thread")?.trim();
  if (!thread) return Response.json({ messages: [] });
  const parts = thread.split(":");
  if (parts.length < 4) return Response.json({ messages: [] });
  const [entityType, entityIdRaw, entityKey, ...fieldParts] = parts;
  const field = fieldParts.join(":");
  const entityId = Number(entityIdRaw);
  if (!entityType || !field || !Number.isSafeInteger(entityId) || entityId < 0) return new Response("Invalid thread", { status: 400, headers: { "Cache-Control": "no-store" } });
  if (!canReadPortalThreadPage(identity, entityType, field)) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });

  if (entityType === "collection_row" && !(await canReadPortalCollectionParent(prisma, identity, entityId))) return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });

  const where = {
    entityType,
    orderId: entityId,
    entityKey: entityKey ? entityKey : null,
    field,
  };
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
    const key = `${m.parentMessageId ?? "T"}|${(m.fromName ?? "").toLowerCase()}|${m.body}`;
    if (!groups.has(key)) { groups.set(key, []); order.push(key); }
    groups.get(key)!.push(m);
  }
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

  if (markRead) {
    await prisma.portalMessage.updateMany({
      where: { ...where, userId: currentUserId, readAt: null },
      data: { readAt: new Date() },
    });
  }

  return Response.json({ messages, resolved, resolvedBy, resolvedAt }, { headers: { "Cache-Control": "no-store" } });
}
export const loader = ({ request }: LoaderFunctionArgs) => readThread(request, false);
export const action = ({ request }: ActionFunctionArgs) => request.method === "POST"
  ? readThread(request, true)
  : new Response("Method not allowed", { status: 405, headers: { Allow: "GET, POST", "Cache-Control": "no-store" } });
