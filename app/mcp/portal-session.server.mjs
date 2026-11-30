import { createHmac, timingSafeEqual, randomBytes, createHash } from 'node:crypto';

export const SESSION_TTL_SECONDS = 12 * 60 * 60;
const signature = (key, value) => createHmac('sha256', key).update(value).digest('base64url');
const validKey = key => typeof key === 'string' && /^[a-fA-F0-9]{64}$/.test(key);
const validUser = user => user?.active === true && typeof user.id === 'string' && user.id.length > 0 && typeof user.passwordHash === 'string' && user.passwordHash.length > 0;
const sign = (key, body, user) => signature(Buffer.from(key, 'hex'), JSON.stringify(['portal-session-v1', body, user.passwordHash]));

export function issuePortalSession(user, key, now = Date.now()) {
  if (!validKey(key) || !validUser(user) || !Number.isSafeInteger(now) || now < 0) throw new Error('Portal session unavailable');
  const body = Buffer.from(JSON.stringify({ id: user.id, iat: now, exp: now + SESSION_TTL_SECONDS * 1000, nonce: randomBytes(32).toString('base64url') })).toString('base64url');
  return `${body}.${sign(key, body, user)}`;
}

export function verifyPortalSession(token, users, key, now = Date.now()) {
  if (!validKey(key) || typeof token !== 'string' || token.length > 4096 || !Number.isSafeInteger(now) || now < 0) return null;
  try {
    const parts = token.split('.');
    if (parts.length !== 2 || !parts.every(p => /^[A-Za-z0-9_-]+$/.test(p))) return null;
    const [body, mac] = parts;
    const decoded = Buffer.from(body, 'base64url');
    if (decoded.toString('base64url') !== body) return null;
    const claims = JSON.parse(decoded.toString('utf8'));
    if (!claims || typeof claims.id !== 'string' || typeof claims.nonce !== 'string' || !/^[A-Za-z0-9_-]{43}$/.test(claims.nonce) || !Number.isSafeInteger(claims.iat) || !Number.isSafeInteger(claims.exp) || claims.iat < 0 || claims.iat > now || claims.exp - claims.iat !== SESSION_TTL_SECONDS * 1000 || claims.exp <= now) return null;
    const user = users.find(u => u.id === claims.id);
    if (!validUser(user)) return null;
    const expected = Buffer.from(sign(key, body, user));
    const supplied = Buffer.from(mac);
    return expected.length === supplied.length && timingSafeEqual(expected, supplied) ? user : null;
  } catch { return null; }
}

export function portalSessionCookie(token, clear = false) {
  if (!clear && (typeof token !== 'string' || !/^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/.test(token))) throw new Error('Invalid portal session');
  return `supplier_portal_session=${clear ? '' : token}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=${clear ? 0 : SESSION_TTL_SECONDS}`;
}

// Review-only registry contract. Supply a dedicated persistent store; never use
// browser-visible PortalSetting data or fall back to stateless verification.
const tokenDigest = token => createHash('sha256').update(token).digest('hex');
const plausibleToken = token => typeof token === 'string' && token.length <= 4096 && /^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/.test(token);

export async function createRegisteredPortalSession(store, user, key, now = Date.now()) {
  const token = issuePortalSession(user, key, now);
  await store.create({ data: { tokenDigest: tokenDigest(token), userId: user.id, expiresAt: new Date(now + SESSION_TTL_SECONDS * 1000) } });
  return token;
}

export async function verifyRegisteredPortalSession(store, token, users, key, now = Date.now()) {
  const user = verifyPortalSession(token, users, key, now);
  if (!user) return null;
  try {
    const row = await store.findUnique({ where: { tokenDigest: tokenDigest(token) } });
    return row?.userId === user.id && row.expiresAt instanceof Date && row.expiresAt.getTime() > now ? user : null;
  } catch { return null; }
}

export async function revokeRegisteredPortalSession(store, token) {
  if (!plausibleToken(token)) return;
  // Idempotent. A storage failure must propagate so logout cannot claim
  // server-side revocation succeeded; the route may still clear the cookie.
  await store.deleteMany({ where: { tokenDigest: tokenDigest(token) } });
}

export async function revokeAllRegisteredPortalSessions(store, userId) {
  if (typeof userId !== 'string' || !userId) throw new Error('Invalid portal user');
  await store.deleteMany({ where: { userId } });
}

// Shared request identity boundary for portal and auxiliary routes.
// Does not authorize a department, record or operation; callers must do that.
export const PORTAL_SESSION_COOKIE_NAME = 'supplier_portal_session';
export function readPortalSessionToken(request) {
  const header = request.headers.get('cookie') ?? '';
  const matches = [];
  for (const part of header.split(';')) {
    const index = part.indexOf('=');
    if (index >= 0 && part.slice(0, index).trim() === PORTAL_SESSION_COOKIE_NAME) {
      matches.push(part.slice(index + 1).trim());
    }
  }
  // Reject ambiguity and never accept the old unsigned identity cookies.
  return matches.length === 1 && plausibleToken(matches[0]) ? matches[0] : null;
}
const permissionMap = raw => raw && typeof raw === 'object' && !Array.isArray(raw)
  ? Object.fromEntries(Object.entries(raw).map(([k,v]) => [k, v === true])) : {};
export function normalizePortalAuthUsers(value) {
  if (!Array.isArray(value)) return [];
  const ids = new Set(), normalized = [];
  for (const raw of value) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) continue;
    const id = typeof raw.id === 'string' ? raw.id : '';
    const name = typeof raw.name === 'string' ? raw.name.trim() : '';
    if (!id || !name) continue;
    // Duplicate identities are a corrupt/ambiguous staff setting. Fail closed.
    if (ids.has(id)) return [];
    ids.add(id);
    const role = ['superadmin','admin','user'].includes(raw.role) ? raw.role : 'user';
    const admin = role === 'superadmin' || role === 'admin';
    const preorder = permissionMap(raw.preorderAccess);
    normalized.push({
      id, name, username: name.toLowerCase(), role, admin,
      active: raw.active === undefined || raw.active === true,
      passwordHash: typeof raw.passwordHash === 'string' ? raw.passwordHash : '',
      canLoadInventory: 'canLoadInventory' in raw ? raw.canLoadInventory === true : admin,
      canSeeProductStatus: raw.canSeeProductStatus === true,
      pageAccess: permissionMap(raw.pageAccess),
      preorderAccess: Object.fromEntries(['manage','eta','safetyBuffer','notifications','reports'].map(k => [k, Object.hasOwn(preorder,k) && preorder[k] === true])),
    });
  }
  return normalized;
}
export async function readPortalRequestIdentity(db, request, key, now = Date.now()) {
  const token = readPortalSessionToken(request);
  if (!token || !validKey(key)) return null;
  try {
    const setting = await db.portalSetting.findUnique({
      where: { key: 'supplier-portal-users-v1' }, select: { value: true },
    });
    const user = await verifyRegisteredPortalSession(db.portalLoginSession, token, normalizePortalAuthUsers(setting?.value), key, now);
    if (!user) return null;
    const { passwordHash: _credential, ...identity } = user;
    return identity;
  } catch { return null; }
}
