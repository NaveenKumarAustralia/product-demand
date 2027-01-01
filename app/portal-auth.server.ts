import { createHmac, randomBytes, timingSafeEqual } from "crypto";

/**
 * Who is logged in to the Production Portal.
 *
 * The login cookie used to hold just the user's id, so anyone who knew an id
 * could type it in and become that person (Koku, 31 Dec 2026). It is now
 * "<user id>.<expiry>.<signature>": only this server can make the signature.
 * The signature also covers the password hash, so changing someone's password
 * logs out everywhere they were signed in.
 */
export const PORTAL_USER_COOKIE = "supplier_portal_user";
const USERS_KEY = "supplier-portal-users-v1"; // same row as PORTAL_USERS_KEY
// 2 hours without use logs a person out (Koku, 1 Jan 2027: shared factory
// computers). The page renews the login while someone is working
// (portal-idle-logout.tsx); the extra 10 minutes covers the gap between renewals.
const MAX_AGE_SECONDS = (2 * 60 + 10) * 60;

let cachedKey: Buffer | null = null;
function signingKey(): Buffer {
  if (cachedKey) return cachedKey;
  const secret = process.env.PORTAL_SESSION_SECRET || process.env.SHOPIFY_API_SECRET;
  if (!secret) console.warn("[portal-auth] no secret set: logins will end whenever the server restarts");
  cachedKey = createHmac("sha256", secret || randomBytes(32)).update("portal-login-cookie-v1").digest();
  return cachedKey;
}

function signature(userId: string, expires: number, passwordHash: string): Buffer {
  return createHmac("sha256", signingKey()).update(JSON.stringify([userId, expires, passwordHash])).digest();
}

const secureFlag = () => (process.env.NODE_ENV === "production" ? "; Secure" : "");

export function portalLoginCookie(user: { id: string; passwordHash: string }, nowMs = Date.now()): string {
  const expires = Math.floor(nowMs / 1000) + MAX_AGE_SECONDS;
  const value = `${user.id}.${expires}.${signature(user.id, expires, user.passwordHash).toString("base64url")}`;
  return `${PORTAL_USER_COOKIE}=${encodeURIComponent(value)}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${MAX_AGE_SECONDS}${secureFlag()}`;
}

export function portalLogoutCookie(): string {
  return `${PORTAL_USER_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0${secureFlag()}`;
}

/**
 * "Set your own password" link (Koku, 1 Jan 2027): "<user id>.<expiry>.<signature>".
 * Nothing is stored. The signature covers the current password hash and email,
 * so the link dies the moment a password is set or the email changes.
 */
export const PASSWORD_LINK_DAYS = 3;
type LinkUser = { id: string; passwordHash: string; email?: string; active?: boolean };
function linkSignature(user: LinkUser, expires: number): Buffer {
  return createHmac("sha256", signingKey()).update(JSON.stringify(["set-password", user.id, expires, user.passwordHash, user.email ?? ""])).digest();
}
export function passwordLinkToken(user: LinkUser, nowMs = Date.now()): string {
  const expires = Math.floor(nowMs / 1000) + PASSWORD_LINK_DAYS * 86400;
  return `${user.id}.${expires}.${linkSignature(user, expires).toString("base64url")}`;
}
/** The user a link belongs to, or null when it is wrong, old or already used. */
export function userFromPasswordLink<T extends LinkUser>(token: string, users: T[], nowMs = Date.now()): T | null {
  const match = /^(.+)\.(\d{1,12})\.([A-Za-z0-9_-]{43})$/.exec(token);
  if (!match || Number(match[2]) * 1000 <= nowMs) return null;
  const user = users.find((u) => u && String(u.id ?? "") === match[1] && u.active !== false);
  if (!user || !user.passwordHash) return null;
  const expected = linkSignature(user, Number(match[2]));
  const given = Buffer.from(match[3], "base64url");
  return given.length === expected.length && timingSafeEqual(given, expected) ? user : null;
}

/** Email first, then the old name (names keep working while everyone moves over). */
export function findLoginUser<T extends { name?: unknown; email?: unknown; active?: unknown }>(users: T[], typed: string): T | undefined {
  const wanted = typed.trim().toLowerCase();
  if (!wanted) return undefined;
  const same = (v: unknown) => String(v ?? "").trim().toLowerCase() === wanted;
  return users.find((u) => u.active !== false && same(u.email)) ?? users.find((u) => u.active !== false && same(u.name));
}

/** Requests this server makes to itself as a portal user (the MCP bridge). Never set from outside. */
const internalUsers = new WeakMap<Request, string>();
export function actAsPortalUser(request: Request, userId: string): void {
  internalUsers.set(request, userId);
}

/** Read-only calls the server makes to its own portal-only loaders (partner page, MCP). */
const internalReads = new WeakSet<Request>();
export function internalRead(url: string | URL): Request {
  const request = new Request(url);
  internalReads.add(request);
  return request;
}

/**
 * The id of the logged-in, active user, or null. `usersValue` is the raw value
 * of the portal users setting (or the portal's own normalised list).
 */
export function portalUserIdFromRequest(request: Request, usersValue: unknown, nowMs = Date.now()): string | null {
  const users = Array.isArray(usersValue) ? (usersValue as Array<Record<string, unknown> | null>) : [];
  const active = (id: string) => users.find((u) => u && String(u.id ?? "") === id && u.active !== false) ?? null;

  const internal = internalUsers.get(request);
  if (internal) return active(internal) ? internal : null;

  let raw = "";
  for (const part of (request.headers.get("cookie") ?? "").split(";")) {
    const [key, ...rest] = part.trim().split("=");
    if (key === PORTAL_USER_COOKIE) { raw = rest.join("="); break; }
  }
  try { raw = decodeURIComponent(raw); } catch { return null; }
  const match = /^(.+)\.(\d{1,12})\.([A-Za-z0-9_-]{43})$/.exec(raw);
  if (!match) return null;
  const [, id, expiresText, provided] = match;
  const expires = Number(expiresText);
  if (expires * 1000 <= nowMs) return null;
  const user = active(id);
  // An account without a password (e.g. ChatGPT) can never be logged in to.
  if (!user || !user.passwordHash) return null;
  const expected = signature(id, expires, String(user.passwordHash));
  const given = Buffer.from(provided, "base64url");
  return given.length === expected.length && timingSafeEqual(given, expected) ? id : null;
}

/** "Can only look" accounts (Settings → Users) may read but not save. */
export function denyLookOnly(request: Request, usersValue: unknown, userId: string): Response | null {
  if (request.method === "GET" || request.method === "HEAD") return null;
  const user = Array.isArray(usersValue) ? usersValue.find((u) => u && String(u.id ?? "") === userId) : null;
  if (!user || user.viewOnly !== true || user.role === "superadmin") return null;
  return Response.json({ ok: false, error: "आप सिर्फ़ देख सकते हैं, बदल नहीं सकते। You can look but not change anything.", permissionDenied: true }, { status: 403 });
}

/** For portal-only routes: null when logged in, otherwise the 401 to return. */
export async function denyUnlessPortalLogin(request: Request): Promise<Response | null> {
  if (internalReads.has(request)) return null;
  const { default: prisma } = await import("./db.server");
  const setting = await prisma.portalSetting.findUnique({ where: { key: USERS_KEY }, select: { value: true } });
  const id = portalUserIdFromRequest(request, setting?.value);
  if (!id) return Response.json({ error: "Please log in to the portal" }, { status: 401 });
  return denyLookOnly(request, setting?.value, id);
}
