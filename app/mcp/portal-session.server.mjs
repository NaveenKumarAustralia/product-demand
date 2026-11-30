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
