import prisma from "../db.server";
import type { PortalMessageUser } from "../portal-messages.server";
import { PORTAL_SESSION_COOKIE_NAME, readPortalRequestIdentity, canReadPortalPage, isSameOriginPortalMutation } from "../mcp/portal-session.server.mjs";

export const PORTAL_USER_COOKIE = PORTAL_SESSION_COOKIE_NAME;

export async function getCurrentPreorderPortalUser(request: Request): Promise<PortalMessageUser | null> {
  const user = await readPortalRequestIdentity(prisma, request, process.env.PORTAL_SESSION_SECRET);
  return canReadPortalPage(user, "preorders") ? user : null;
}

export async function requirePreorderPortalUser(request: Request): Promise<PortalMessageUser> {
  const user = await readPortalRequestIdentity(prisma, request, process.env.PORTAL_SESSION_SECRET);
  if (!user) throw new Response("Unauthorized", { status: 401, headers: { "Cache-Control": "no-store" } });
  if (!canReadPortalPage(user, "preorders")) throw new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
  return user;
}

export function requireSameOrigin(request: Request) {
  if (!isSameOriginPortalMutation(request)) throw new Response("Invalid origin", { status: 403, headers: { "Cache-Control": "no-store" } });
}
