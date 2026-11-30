import { createHmac, timingSafeEqual } from 'node:crypto';

export const SESSION_TTL_SECONDS = 12 * 60 * 60;
const signature = (key, value) => createHmac('sha256', key).update(value).digest('base64url');
const validKey = key => typeof key === 'string' && /^[a-fA-F0-9]{64}$/.test(key);
const validUser = user => user?.active === true && typeof user.id === 'string' && user.id.length > 0 && typeof user.passwordHash === 'string' && user.passwordHash.length > 0;
const sign = (key, body, user) => signature(Buffer.from(key, 'hex'), JSON.stringify(['portal-session-v1', body, user.passwordHash]));

export function issuePortalSession(user, key, now = Date.now()) {
  if (!validKey(key) || !validUser(user) || !Number.isSafeInteger(now) || now < 0) throw new Error('Portal session unavailable');
  const body = Buffer.from(JSON.stringify({ id: user.id, iat: now, exp: now + SESSION_TTL_SECONDS * 1000 })).toString('base64url');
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
    if (!claims || typeof claims.id !== 'string' || !Number.isSafeInteger(claims.iat) || !Number.isSafeInteger(claims.exp) || claims.iat < 0 || claims.iat > now || claims.exp - claims.iat !== SESSION_TTL_SECONDS * 1000 || claims.exp <= now) return null;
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
