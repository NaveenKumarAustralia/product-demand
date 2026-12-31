// Keeps a login alive while the person is working, and ends it after 2 idle hours.
// Used only by portal-idle-logout.tsx.
import type { ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { portalLoginCookie, portalLogoutCookie, portalUserIdFromRequest } from "../portal-auth.server";
import { PORTAL_USERS_KEY } from "../portal-messages.server";

export async function action({ request }: ActionFunctionArgs) {
  const op = String((await request.formData()).get("op") ?? "");
  if (op === "logout") return Response.json({ ok: true }, { headers: { "Set-Cookie": portalLogoutCookie() } });
  const row = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
  const id = portalUserIdFromRequest(request, row?.value);
  const users = Array.isArray(row?.value) ? (row!.value as unknown as Array<{ id: string; passwordHash: string }>) : [];
  const user = id ? users.find((u) => u?.id === id) : null;
  if (!user) return Response.json({ error: "Please log in" }, { status: 401 });
  return Response.json({ ok: true }, { headers: { "Set-Cookie": portalLoginCookie(user) } });
}
