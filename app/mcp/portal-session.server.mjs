import { isDeepStrictEqual } from 'node:util';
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
// Normal web requests must never create or restore privileged accounts.
// Missing, ambiguous or unprovisioned staff data requires an approved
// offline recovery procedure, not an automatic default credential.
export function hasProvisionedPortalStaff(value) {
  const users = normalizePortalAuthUsers(value);
  if (!Array.isArray(value) || !value.length || users.length !== value.length) return false;
  const usernames = new Set(users.map(user => user.username));
  return usernames.size === users.length && users.some(user => user.role === 'superadmin' && validUser(user));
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

/* Review-only transaction primitives. All staff-setting writers and login
 * issuance must use the same lock before this can protect actual routes. */
const STAFF_KEY = 'supplier-portal-users-v1';
async function lockedStaff(db, operation) {
  return db.$transaction(async tx => {
    const rows = await tx.$queryRaw`SELECT "value" FROM "PortalSetting" WHERE "key" = ${STAFF_KEY} FOR UPDATE`;
    const raw = rows[0]?.value;
    const users = normalizePortalAuthUsers(raw);
    if (!Array.isArray(raw) || !raw.length || users.length !== raw.length) throw new Error('Staff settings unavailable');
    return operation(tx, raw, users);
  }, { isolationLevel: 'ReadCommitted', timeout: 10000 });
}

// The password must be verified by a server-side callback under the lock.
// Never supply a client-controlled callback or return a token before commit.
export async function issueLockedPortalLogin(db, username, password, checkPassword, key) {
  return lockedStaff(db, async (tx, raw, users) => {
    const name = typeof username === 'string' ? username.trim().toLowerCase() : '';
    const matches = users.filter(user => user.username === name);
    if (matches.length !== 1 || !validUser(matches[0])) return null;
    const user = matches[0];
    if (await checkPassword(password, user.passwordHash) !== true) return null;
    return createRegisteredPortalSession(tx.portalLoginSession, user, key);
  });
}

// expected and replacement are full server-side records, not client data.
// The route must build/validate the replacement using its field-level policy.
// Compare only the target record so independent staff edits do not collide.
export async function replaceLockedPortalStaffAccount(db, request, key, expected, replacement) {
  return lockedStaff(db, async (tx, raw, users) => {
    const actor = await readPortalRequestIdentity(tx, request, key);
    if (!actor?.admin) throw new Error('Staff update denied');
    const index = raw.findIndex(record => record.id === expected?.id);
    if (index < 0 || !isDeepStrictEqual(raw[index], expected)) throw new Error('Staff account changed; reload before editing');
    if (replacement?.id !== expected.id) throw new Error('Staff identity cannot change');
    const next = raw.map((record, i) => i === index ? replacement : record);
    const normalized = normalizePortalAuthUsers(next);
    const target = users[index], updated = normalized[index];
    if (normalized.length !== next.length || !updated || !updated.passwordHash || !['superadmin','admin','user'].includes(replacement.role)) throw new Error('Invalid staff account');
    if ((target.role === 'superadmin' || updated.role === 'superadmin') && actor.role !== 'superadmin') throw new Error('Staff update denied');
    if (!normalized.some(user => user.role === 'superadmin' && validUser(user))) throw new Error('An active super administrator is required');
    if (normalized.some(user => user.id !== updated.id && user.username === updated.username)) throw new Error('Duplicate staff username');
    if (isDeepStrictEqual(expected, replacement)) return { changed: false };
    await tx.portalSetting.update({ where: { key: STAFF_KEY }, data: { value: next } });
    await revokeAllRegisteredPortalSessions(tx.portalLoginSession, target.id);
    return { changed: true };
  });
}

// Review-only staff lifecycle. The route must construct a validated account,
// including a server-generated ID and password hash, never forward raw form JSON.
export async function addLockedPortalStaffAccount(db, request, key, account) {
  return lockedStaff(db, async (tx, raw, users) => {
    const actor = await readPortalRequestIdentity(tx, request, key);
    if (!actor?.admin) throw new Error('Staff creation denied');
    const candidate = normalizePortalAuthUsers([account])[0];
    if (!validUser(candidate) || !['superadmin','admin','user'].includes(account.role) || account.active !== true) throw new Error('Invalid staff account');
    if (candidate.role === 'superadmin' && actor.role !== 'superadmin') throw new Error('Staff creation denied');
    if (users.some(user => user.id === candidate.id || user.username === candidate.username)) throw new Error('Duplicate staff identity');
    // Never reattach old sessions if a historical identity were reused.
    await revokeAllRegisteredPortalSessions(tx.portalLoginSession, candidate.id);
    await tx.portalSetting.update({ where: { key: STAFF_KEY }, data: { value: [...raw, account] } });
    return { changed: true };
  });
}

export async function removeLockedPortalStaffAccount(db, request, key, expected) {
  return lockedStaff(db, async (tx, raw, users) => {
    const actor = await readPortalRequestIdentity(tx, request, key);
    if (!actor?.admin) throw new Error('Staff removal denied');
    const index = raw.findIndex(record => record.id === expected?.id);
    if (index < 0 || !isDeepStrictEqual(raw[index], expected)) throw new Error('Staff account changed; reload before editing');
    const target = users[index];
    if (target.id === actor.id || (target.role === 'superadmin' && actor.role !== 'superadmin')) throw new Error('Staff removal denied');
    const next = raw.filter((_, i) => i !== index);
    if (!normalizePortalAuthUsers(next).some(user => user.role === 'superadmin' && validUser(user))) throw new Error('An active super administrator is required');
    await tx.portalSetting.update({ where: { key: STAFF_KEY }, data: { value: next } });
    await revokeAllRegisteredPortalSessions(tx.portalLoginSession, target.id);
    return { changed: true };
  });
}

// Browser mutations must originate from the same origin as the actual portal request.
// Internal MCP dispatch has its separate in-process authentication boundary.
export const isPortalSessionKeyConfigured = validKey;
export function isSameOriginPortalMutation(request, configuredOrigin = process.env.PORTAL_PUBLIC_ORIGIN) {
  try {
    const origin = request.headers.get('origin');
    if (typeof origin !== 'string' || origin === 'null') return false;
    // Railway may terminate TLS before the app receives the request. Use a
    // server-configured canonical HTTPS origin when supplied, never a
    // client-controlled Host / X-Forwarded-* header to expand allowed origins.
    let expected = new URL(request.url).origin;
    if (configuredOrigin !== undefined) {
      const canonical = new URL(configuredOrigin);
      if (canonical.protocol !== 'https:' || canonical.username || canonical.password ||
          canonical.pathname !== '/' || canonical.search || canonical.hash ||
          (configuredOrigin !== canonical.origin && configuredOrigin !== canonical.origin + '/')) return false;
      expected = canonical.origin;
    }
    return origin === expected;
  } catch { return false; }
}

// Page checks mirror the portal menu: admin is not an implicit page grant.
export function canReadPortalPage(identity, page) {
  return !!identity && identity.active === true && (identity.role === 'superadmin' || identity.pageAccess?.[page] === true);
}
// Only mapped thread types may be read; unknown types fail closed. The
// legacy sample-note field is stored as a supplier_order message.
export function canReadPortalThreadPage(identity, entityType, field) {
  if (entityType === 'supplier_order') {
    if (field === 'sample_notes') return canReadPortalPage(identity, 'samples');
    return canReadPortalPage(identity, 'restock');
  }
  if (entityType === 'collection_row') return canReadPortalCollectionKind(identity, 'collection') || canReadPortalCollectionKind(identity, 'jj-new');
  if (entityType === 'fabric_row') return canReadPortalPage(identity, 'fabric');
  return false;
}

// Guard direct resource loaders before any business lookup or document generation.
export async function requirePortalPageAccess(db, request, key, page, now = Date.now()) {
  const identity = await readPortalRequestIdentity(db, request, key, now);
  if (!identity) throw new Response('Unauthorized', { status: 401, headers: { 'Cache-Control': 'no-store' } });
  if (!canReadPortalPage(identity, page)) throw new Response('Forbidden', { status: 403, headers: { 'Cache-Control': 'no-store' } });
  return identity;
}

// Vision Board is Super Admin only; a stored page flag is insufficient.
export function canReadPortalDesignImage(identity, entity) {
  if (entity === 'sample') return canReadPortalPage(identity, 'samples');
  if (entity === 'vision' || entity === 'visionV2') return !!identity && identity.active === true && identity.role === 'superadmin';
  return false;
}
export async function requirePortalDesignImageAccess(db, request, key, entity, now = Date.now()) {
  const identity = await readPortalRequestIdentity(db, request, key, now);
  if (!identity) throw new Response('Unauthorized', { status: 401, headers: { 'Cache-Control': 'no-store' } });
  if (!canReadPortalDesignImage(identity, entity)) throw new Response('Forbidden', { status: 403, headers: { 'Cache-Control': 'no-store' } });
  return identity;
}

// Scope collection threads to the actual parent kind, not the selected page.
export function canReadPortalCollectionKind(identity, kind) {
  if (kind === 'collection') return canReadPortalPage(identity, 'collections');
  if (kind === 'jj-new') return canReadPortalPage(identity, 'jj-new-products');
  return false;
}
export async function canReadPortalCollectionParent(db, identity, id) {
  if (!Number.isSafeInteger(id) || id <= 0 ||
      (!canReadPortalCollectionKind(identity, 'collection') && !canReadPortalCollectionKind(identity, 'jj-new'))) return false;
  const parent = await db.collection.findUnique({ where: { id }, select: { kind: true } });
  return !!parent && canReadPortalCollectionKind(identity, parent.kind);
}
// Null means no permitted supplier-order threads. Empty object means both classes.
export function portalSupplierThreadCountFilter(identity) {
  const restock = canReadPortalPage(identity, 'restock');
  const samples = canReadPortalPage(identity, 'samples');
  if (restock && samples) return {};
  if (restock) return { field: { not: 'sample_notes' } };
  if (samples) return { field: 'sample_notes' };
  return null;
}

// Supplier order threads must follow the same parent classification as the
// Restock and JJ Restock pages. A page-level check alone is not sufficient.
// Sample notes have a distinct parent namespace and are intentionally excluded.
export async function canReadPortalSupplierOrderParent(db, identity, id, field) {
  if (!Number.isSafeInteger(id) || id <= 0 || !['notes', 'factory_notes'].includes(field)) return false;
  if (!canReadPortalPage(identity, 'restock') && !canReadPortalPage(identity, 'jj-restock')) return false;
  const parent = await db.supplierOrder.findUnique({ where: { id }, select: { supplier: true } });
  if (!parent || typeof parent.supplier !== 'string') return false;
  const page = parent.supplier.trim().toLowerCase() === 'jj' ? 'jj-restock' : 'restock';
  return canReadPortalPage(identity, page);
}

/** Legacy sample notes use iteration IDs, not supplier order or sample IDs. */
export async function canReadPortalSampleNoteParent(db, identity, id, entityType, field, entityKey) {
  if (!canReadPortalPage(identity, 'samples') || entityType !== 'supplier_order' ||
      field !== 'sample_notes' || entityKey !== null ||
      !Number.isSafeInteger(id) || id <= 0 || id > 2147483647) return false;
  const iteration = await db.sampleIteration.findUnique({ where: { id }, select: { id: true } });
  return iteration?.id === id;
}

// Missing filter can be intentional; malformed or repeated IDs must never widen scope.
export function parsePortalCountParent(params) {
  const values = params.getAll('entityId');
  if (values.length === 0) return { valid: true, id: null };
  if (values.length !== 1 || !/^[1-9][0-9]*$/.test(values[0])) return { valid: false, id: null };
  const id = Number(values[0]);
  return Number.isSafeInteger(id) && id <= 2147483647
    ? { valid: true, id } : { valid: false, id: null };
}


// Drawer keys use canonical integer IDs. Fabric threads deliberately use 0
// as their shared parent namespace. Preserve field suffixes (custom columns)
// and reject duplicate query values instead of silently selecting one.
// Parsing is NOT authorization; every caller still needs a signed identity
// and a parent/field policy before querying or marking messages read.
export function parsePortalThreadQuery(params) {
  const values = params.getAll('thread');
  if (values.length !== 1) return null;
  const thread = values[0].trim();
  const [entityType, rawId, entityKey, ...fieldParts] = thread.split(':');
  const field = fieldParts.join(':');
  if (!entityType || !field || !/^(0|[1-9][0-9]*)$/.test(rawId ?? '')) return null;
  const orderId = Number(rawId);
  if (!Number.isSafeInteger(orderId) || orderId > 2147483647) return null;
  return { thread, where: { entityType, orderId, entityKey: entityKey || null, field } };
}


// Review-only aggregate policy: authorize each supplier_order count group
// against its real parent namespace. Sample iterations may share numeric IDs
// with supplier orders, so never use a single unqualified list of order IDs.
// Call only with server-fetched groupBy results and a verified identity.
// This does not itself authenticate or activate the legacy count route.
export async function filterPortalSupplierCountGroups(db, identity, groups) {
  const ordinary = canReadPortalPage(identity, 'restock');
  const jj = canReadPortalPage(identity, 'jj-restock');
  const samples = canReadPortalPage(identity, 'samples');
  if (!ordinary && !jj && !samples) return [];
  const valid = groups.filter(g => Number.isSafeInteger(g.orderId) && g.orderId > 0 &&
    g.orderId <= 2147483647 && g.entityKey === null);
  const orderIds = [...new Set(valid.filter(g => (ordinary || jj) &&
    ['notes', 'factory_notes'].includes(g.field)).map(g => g.orderId))];
  const iterationIds = [...new Set(valid.filter(g => samples && g.field === 'sample_notes').map(g => g.orderId))];
  const allowedOrders = new Set(), allowedIterations = new Set();
  // Bound each IN clause to avoid database parameter limits on large histories.
  for (let i = 0; i < orderIds.length; i += 500) {
    const ids = orderIds.slice(i, i + 500);
    const parents = await db.supplierOrder.findMany({ where: { id: { in: ids } }, select: { id: true, supplier: true } });
    for (const parent of parents) {
      if (!ids.includes(parent.id) || typeof parent.supplier !== 'string') continue;
      const isJJ = parent.supplier.trim().toLowerCase() === 'jj';
      if (isJJ ? jj : ordinary) allowedOrders.add(parent.id);
    }
  }
  for (let i = 0; i < iterationIds.length; i += 500) {
    const ids = iterationIds.slice(i, i + 500);
    const parents = await db.sampleIteration.findMany({ where: { id: { in: ids } }, select: { id: true } });
    for (const parent of parents) if (ids.includes(parent.id)) allowedIterations.add(parent.id);
  }
  return valid.filter(g => g.field === 'sample_notes' ? allowedIterations.has(g.orderId) :
    ['notes', 'factory_notes'].includes(g.field) && allowedOrders.has(g.orderId));
}
