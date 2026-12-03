import test from 'node:test';
import assert from 'node:assert/strict';
import { issuePortalSession, verifyPortalSession, portalSessionCookie, SESSION_TTL_SECONDS } from './portal-session.server.mjs';
const key = 'ab'.repeat(32), otherKey = 'cd'.repeat(32), now = 1700000000000;
const user = { id: 'synthetic-user', active: true, passwordHash: 'synthetic-hash', role: 'admin' };
const token = issuePortalSession(user, key, now);
const verify = (t = token, users = [user], k = key, time = now) => verifyPortalSession(t, users, k, time);
test('valid token returns current user record and current permissions', () => {
  const changed = { ...user, role: 'user' };
  assert.equal(verify(token, [changed]), changed);
});
test('rejects unsigned legacy identities, malformed tokens and modified claims', () => {
  const [body, mac] = token.split('.');
  const modified = Buffer.from(JSON.stringify({ ...JSON.parse(Buffer.from(body, 'base64url')), id: 'different' })).toString('base64url');
  for (const bad of [user.id, '', '%', token + '.extra', `${modified}.${mac}`, `${body}.${mac.slice(0,-1)}!`, 'a'.repeat(4097)]) assert.equal(verify(bad), null);
});
test('rejects expired and future-issued sessions', () => {
  assert.equal(verify(token, [user], key, now + SESSION_TTL_SECONDS * 1000), null);
  assert.equal(verify(token, [user], key, now - 1), null);
});
test('rejects missing or rotated key, password reset, disabled or deleted user', () => {
  assert.equal(verify(token, [user], otherKey), null);
  assert.equal(verify(token, [user], ''), null);
  assert.equal(verify(token, [{ ...user, passwordHash: 'new-hash' }]), null);
  assert.equal(verify(token, [{ ...user, active: false }]), null);
  assert.equal(verify(token, []), null);
  assert.throws(() => issuePortalSession(user, '', now));
});
test('cookies have secure attributes, fixed expiry and safe clearing', () => {
  assert.match(portalSessionCookie(token), /Path=\/; HttpOnly; Secure; SameSite=Lax; Max-Age=43200$/);
  assert.match(portalSessionCookie('', true), /^supplier_portal_session=;.*Max-Age=0$/);
  assert.throws(() => portalSessionCookie('x; injected=1'));
});

import { createRegisteredPortalSession, verifyRegisteredPortalSession, revokeRegisteredPortalSession, revokeAllRegisteredPortalSessions } from './portal-session.server.mjs';
function fixture() {
  const rows = new Map();
  const store = {
    async create({ data }) { assert.ok(!rows.has(data.tokenDigest)); rows.set(data.tokenDigest, data); },
    async findUnique({ where }) { return rows.get(where.tokenDigest) ?? null; },
    async deleteMany({ where }) {
      for (const [id, row] of rows) if (Object.entries(where).every(([k,v]) => row[k] === v)) rows.delete(id);
    },
  };
  return { rows, store };
}
test('registered sessions are distinct even at the same instant; only digests are stored', async () => {
  const { rows, store } = fixture();
  const a = await createRegisteredPortalSession(store, user, key, now);
  const b = await createRegisteredPortalSession(store, user, key, now);
  assert.notEqual(a, b);
  assert.equal(rows.size, 2);
  for (const row of rows.values()) {
    assert.match(row.tokenDigest, /^[a-f0-9]{64}$/);
    assert.deepEqual(Object.keys(row).sort(), ['expiresAt', 'tokenDigest', 'userId']);
    assert.ok(!JSON.stringify(row).includes(a));
  }
  assert.equal(await verifyRegisteredPortalSession(store, a, [user], key, now), user);
  assert.equal(await verifyRegisteredPortalSession(store, token, [user], key, now), null);
});
test('logout revokes a copied token but not another session; repeated logout is safe', async () => {
  const { store } = fixture();
  const a = await createRegisteredPortalSession(store, user, key, now);
  const b = await createRegisteredPortalSession(store, user, key, now);
  await revokeRegisteredPortalSession(store, a);
  await revokeRegisteredPortalSession(store, a);
  assert.equal(await verifyRegisteredPortalSession(store, a, [user], key, now), null);
  assert.equal(await verifyRegisteredPortalSession(store, b, [user], key, now), user);
});
test('account-wide revocation prevents old sessions returning after reactivation', async () => {
  const { store } = fixture();
  const other = { ...user, id: 'other-user' };
  const a = await createRegisteredPortalSession(store, user, key, now);
  const b = await createRegisteredPortalSession(store, user, key, now);
  const c = await createRegisteredPortalSession(store, other, key, now);
  await revokeAllRegisteredPortalSessions(store, user.id);
  for (const t of [a,b]) assert.equal(await verifyRegisteredPortalSession(store, t, [user], key, now), null);
  assert.equal(await verifyRegisteredPortalSession(store, c, [other], key, now), other);
  await assert.rejects(revokeAllRegisteredPortalSessions(store, ''));
});
test('registry expiry, identity mismatch and unavailable storage fail closed', async () => {
  const { rows, store } = fixture();
  const a = await createRegisteredPortalSession(store, user, key, now);
  const row = [...rows.values()][0];
  row.expiresAt = new Date(now);
  assert.equal(await verifyRegisteredPortalSession(store, a, [user], key, now), null);
  row.expiresAt = new Date(now + 1000); row.userId = 'other';
  assert.equal(await verifyRegisteredPortalSession(store, a, [user], key, now), null);
  const broken = { async findUnique() { throw Error('offline'); }, async create() { throw Error('offline'); }, async deleteMany() { throw Error('offline'); } };
  assert.equal(await verifyRegisteredPortalSession(broken, a, [user], key, now), null);
  await assert.rejects(createRegisteredPortalSession(broken, user, key, now));
  await assert.rejects(revokeRegisteredPortalSession(broken, a));
});

import { readPortalSessionToken, normalizePortalAuthUsers, readPortalRequestIdentity } from './portal-session.server.mjs';
const requestWithCookie = cookie => new Request('https://portal.example.test/portal', { headers: { cookie } });
function requestFixture() {
  const { store } = fixture();
  let accounts = [{ ...user, name: 'Synthetic User', pageAccess: { fabric: true, packing: false }, preorderAccess: { eta: true } }];
  let reads = 0;
  const db = {
    portalLoginSession: store,
    portalSetting: { async findUnique({ where, select }) {
      assert.deepEqual(where, { key: 'supplier-portal-users-v1' });
      assert.deepEqual(select, { value: true });
      reads++;
      return { value: accounts };
    } },
  };
  return { db, store, setAccounts: a => { accounts = a; }, getReads: () => reads };
}
test('request boundary ignores unsigned identity cookies and rejects duplicate or malformed new cookies', async () => {
  const f = requestFixture();
  for (const cookie of [
    'supplier_portal_user=synthetic-user', 'portal_user_id=synthetic-user',
    'supplier_portal_session=synthetic-user',
    'supplier_portal_session=%broken',
    'supplier_portal_session=' + token + '; supplier_portal_session=' + token,
  ]) {
    assert.equal(readPortalSessionToken(requestWithCookie(cookie)), null);
    assert.equal(await readPortalRequestIdentity(f.db, requestWithCookie(cookie), key, now), null);
  }
  assert.equal(f.getReads(), 0);
});
test('request boundary requires a registered session and returns no password hash', async () => {
  const f = requestFixture();
  const registered = await createRegisteredPortalSession(f.store, user, key, now);
  const req = requestWithCookie('supplier_portal_user=untrusted; supplier_portal_session=' + registered);
  assert.equal(readPortalSessionToken(req), registered);
  const identity = await readPortalRequestIdentity(f.db, req, key, now);
  assert.equal(identity.id, user.id);
  assert.equal(identity.admin, true);
  assert.equal(identity.pageAccess.fabric, true);
  assert.equal(identity.preorderAccess.eta, true);
  assert.equal(identity.preorderAccess.manage, false);
  assert.equal(Object.hasOwn(identity, 'passwordHash'), false);
  assert.equal(await readPortalRequestIdentity(f.db, requestWithCookie('supplier_portal_session=' + token), key, now), null);
  assert.equal(await readPortalRequestIdentity(f.db, req, '', now), null);
});
test('request boundary reads current permissions and rejects removed, disabled and password-changed accounts', async () => {
  const f = requestFixture();
  const registered = await createRegisteredPortalSession(f.store, user, key, now);
  const req = requestWithCookie('supplier_portal_session=' + registered);
  const account = { ...user, name: 'Synthetic User' };
  f.setAccounts([{ ...account, role: 'user', admin: true, pageAccess: { fabric: false, packing: 'true' } }]);
  const identity = await readPortalRequestIdentity(f.db, req, key, now);
  assert.equal(identity.admin, false);
  assert.deepEqual(identity.pageAccess, { fabric: false, packing: false });
  for (const records of [[], [{ ...account, active: false }], [{ ...account, passwordHash: 'changed' }], [account, account]]) {
    f.setAccounts(records);
    assert.equal(await readPortalRequestIdentity(f.db, req, key, now), null);
  }
  f.setAccounts([account]);
  await revokeRegisteredPortalSession(f.store, registered);
  assert.equal(await readPortalRequestIdentity(f.db, req, key, now), null);
});
test('request boundary fails closed when account storage or registry fails', async () => {
  const f = requestFixture();
  const registered = await createRegisteredPortalSession(f.store, user, key, now);
  const req = requestWithCookie('supplier_portal_session=' + registered);
  f.store.findUnique = async () => { throw new Error('synthetic registry outage'); };
  assert.equal(await readPortalRequestIdentity(f.db, req, key, now), null);
  f.db.portalSetting.findUnique = async () => { throw new Error('synthetic account outage'); };
  assert.equal(await readPortalRequestIdentity(f.db, req, key, now), null);
});
test('staff normalization derives admin from role, denies malformed permission flags and allows legacy omitted active flag', () => {
  const [record] = normalizePortalAuthUsers([{ id: 'legacy', name: ' Legacy ', passwordHash: 'synthetic', admin: true, role: 'user', pageAccess: { fabric: 1 }, preorderAccess: { manage: 'false' } }]);
  assert.equal(record.name, 'Legacy');
  assert.equal(record.active, true);
  assert.equal(record.admin, false);
  assert.equal(record.canLoadInventory, false);
  assert.equal(record.pageAccess.fabric, false);
  assert.equal(record.preorderAccess.manage, false);
  assert.deepEqual(normalizePortalAuthUsers([{ ...record }, { ...record }]), []);
});

import { hasProvisionedPortalStaff } from './portal-session.server.mjs';
test('provisioning guard requires an existing unique active super administrator and never writes accounts', () => {
  const admin = { id: 'synthetic-owner', name: 'Synthetic Owner', role: 'superadmin', active: true, passwordHash: 'synthetic' };
  const employee = { id: 'synthetic-worker', name: 'Synthetic Worker', role: 'user', active: true, passwordHash: 'synthetic' };
  const records = [admin, employee];
  const before = JSON.stringify(records);
  assert.equal(hasProvisionedPortalStaff(records), true);
  assert.equal(hasProvisionedPortalStaff([{ ...admin, active: undefined }]), true);
  for (const invalid of [undefined, null, {}, [], [employee], [{ ...admin, active: false }], [{ ...admin, passwordHash: '' }], [admin, admin], [admin, { ...employee, name: ' SYNTHETIC OWNER ' }], [admin, null]]) {
    assert.equal(hasProvisionedPortalStaff(invalid), false);
  }
  assert.equal(JSON.stringify(records), before);
});

import { isSameOriginPortalMutation, isPortalSessionKeyConfigured } from './portal-session.server.mjs';
test('browser mutation origin and dedicated secret must be valid', () => {
  const url = 'https://portal.example.test/portal';
  const request = origin => new Request(url, { method: 'POST', headers: origin === undefined ? {} : { origin } });
  assert.equal(isSameOriginPortalMutation(request('https://portal.example.test')), true);
  for (const origin of [undefined, 'null', 'http://portal.example.test', 'https://other.example.test', 'https://portal.example.test.evil.test', 'https://portal.example.test:444']) assert.equal(isSameOriginPortalMutation(request(origin)), false);
  assert.equal(isPortalSessionKeyConfigured(key), true);
  for (const bad of [undefined, '', 'z'.repeat(64), 'a'.repeat(63)]) assert.equal(isPortalSessionKeyConfigured(bad), false);
});

import { canReadPortalPage, canReadPortalThreadPage } from './portal-session.server.mjs';
test('auxiliary page policy requires explicit current page grants, never stored admin flags', () => {
  const staff = { active: true, role: 'admin', admin: true, pageAccess: { fabric: true, collections: false, restock: true, samples: false, preorders: false } };
  assert.equal(canReadPortalThreadPage(staff, 'fabric_row', 'notes'), true);
  assert.equal(canReadPortalThreadPage(staff, 'collection_row', 'notes'), false);
  assert.equal(canReadPortalThreadPage(staff, 'supplier_order', 'notes'), true);
  assert.equal(canReadPortalThreadPage(staff, 'supplier_order', 'sample_notes'), false);
  assert.equal(canReadPortalThreadPage(staff, 'unmapped', 'notes'), false);
  assert.equal(canReadPortalPage(staff, 'preorders'), false);
  assert.equal(canReadPortalPage({ ...staff, pageAccess: { preorders: true } }, 'preorders'), true);
  assert.equal(canReadPortalPage({ ...staff, pageAccess: { preorders: 'true' } }, 'preorders'), false);
  assert.equal(canReadPortalPage({ ...staff, role: 'superadmin' }, 'preorders'), true);
  assert.equal(canReadPortalPage({ ...staff, active: false }, 'fabric'), false);
  assert.equal(canReadPortalPage(null, 'fabric'), false);
});

import { requirePortalPageAccess } from './portal-session.server.mjs';
test('direct document guard denies anonymous, wrong page and revoked access; accepts current grant', async () => {
  const f = requestFixture();
  const denied = async (promise, status) => assert.rejects(promise, err => err instanceof Response && err.status === status && err.headers.get('cache-control') === 'no-store');
  await denied(requirePortalPageAccess(f.db, requestWithCookie('supplier_portal_user=synthetic-user'), key, 'packing', now), 401);
  const registered = await createRegisteredPortalSession(f.store, user, key, now);
  const req = requestWithCookie('supplier_portal_session=' + registered);
  await denied(requirePortalPageAccess(f.db, req, key, 'packing', now), 403);
  await denied(requirePortalPageAccess(f.db, req, key, 'jj-restock', now), 403);
  f.setAccounts([{ ...user, name: 'Synthetic User', pageAccess: { packing: true, 'jj-restock': true } }]);
  assert.equal((await requirePortalPageAccess(f.db, req, key, 'packing', now)).id, user.id);
  assert.equal((await requirePortalPageAccess(f.db, req, key, 'jj-restock', now)).id, user.id);
  f.setAccounts([{ ...user, name: 'Synthetic User', pageAccess: { packing: false, 'jj-restock': true } }]);
  await denied(requirePortalPageAccess(f.db, req, key, 'packing', now), 403);
  await revokeRegisteredPortalSession(f.store, registered);
  await denied(requirePortalPageAccess(f.db, req, key, 'jj-restock', now), 401);
});

import { canReadPortalDesignImage, requirePortalDesignImageAccess } from './portal-session.server.mjs';
test('design image policy follows Samples grant and Super Admin-only Vision Board', async () => {
  const staff = { active: true, role: 'admin', admin: true, pageAccess: { samples: true, visionboard: true } };
  assert.equal(canReadPortalDesignImage(staff, 'sample'), true);
  assert.equal(canReadPortalDesignImage(staff, 'vision'), false);
  assert.equal(canReadPortalDesignImage(staff, 'visionV2'), false);
  assert.equal(canReadPortalDesignImage({ ...staff, role: 'superadmin' }, 'visionV2'), true);
  assert.equal(canReadPortalDesignImage({ ...staff, role: 'superadmin' }, 'unknown'), false);
  assert.equal(canReadPortalDesignImage({ ...staff, active: false }, 'sample'), false);
  const f = requestFixture();
  const denied = async (promise, status) => assert.rejects(promise, err => err instanceof Response && err.status === status && err.headers.get('cache-control') === 'no-store');
  await denied(requirePortalDesignImageAccess(f.db, requestWithCookie('supplier_portal_user=synthetic-user'), key, 'sample', now), 401);
  const registered = await createRegisteredPortalSession(f.store, user, key, now);
  const req = requestWithCookie('supplier_portal_session=' + registered);
  f.setAccounts([{ ...user, name: 'Synthetic User', role: 'user', pageAccess: { samples: true, visionboard: true } }]);
  assert.equal((await requirePortalDesignImageAccess(f.db, req, key, 'sample', now)).id, user.id);
  await denied(requirePortalDesignImageAccess(f.db, req, key, 'visionV2', now), 403);
  f.setAccounts([{ ...user, name: 'Synthetic User', role: 'user', pageAccess: { samples: false } }]);
  await denied(requirePortalDesignImageAccess(f.db, req, key, 'sample', now), 403);
  await revokeRegisteredPortalSession(f.store, registered);
  await denied(requirePortalDesignImageAccess(f.db, req, key, 'sample', now), 401);
});

import { canReadPortalCollectionKind, canReadPortalCollectionParent, portalSupplierThreadCountFilter } from './portal-session.server.mjs';
test('collection threads and badges follow the actual collection kind', async () => {
  const normal = { active: true, role: 'user', pageAccess: { collections: true } };
  const jj = { active: true, role: 'user', pageAccess: { 'jj-new-products': true } };
  let calls = 0;
  const db = { collection: { findUnique: async (query) => {
    calls++;
    assert.deepEqual(query.select, { kind: true });
    return ({ 1: { kind: 'collection' }, 2: { kind: 'jj-new' }, 3: { kind: 'unknown' } })[query.where.id] ?? null;
  } } };
  assert.equal(canReadPortalThreadPage(jj, 'collection_row', 'notes'), true);
  assert.equal(await canReadPortalCollectionParent(db, normal, 1), true);
  assert.equal(await canReadPortalCollectionParent(db, normal, 2), false);
  assert.equal(await canReadPortalCollectionParent(db, jj, 1), false);
  assert.equal(await canReadPortalCollectionParent(db, jj, 2), true);
  assert.equal(await canReadPortalCollectionParent(db, jj, 99), false);
  assert.equal(await canReadPortalCollectionParent(db, { ...jj, role: 'superadmin' }, 3), false);
  assert.equal(canReadPortalCollectionKind({ ...jj, active: false }, 'jj-new'), false);
  const before = calls;
  assert.equal(await canReadPortalCollectionParent(db, jj, 0), false);
  assert.equal(await canReadPortalCollectionParent(db, { ...jj, pageAccess: {} }, 2), false);
  assert.equal(calls, before);
});
test('supplier badge counts permit samples-only without leaking restock notes', () => {
  const staff = (pageAccess) => ({ active: true, role: 'user', pageAccess });
  assert.deepEqual(portalSupplierThreadCountFilter(staff({ samples: true })), { field: 'sample_notes' });
  assert.deepEqual(portalSupplierThreadCountFilter(staff({ restock: true })), { field: { not: 'sample_notes' } });
  assert.deepEqual(portalSupplierThreadCountFilter(staff({ restock: true, samples: true })), {});
  assert.equal(portalSupplierThreadCountFilter(staff({})), null);
  assert.equal(portalSupplierThreadCountFilter({ ...staff({ samples: true }), active: false }), null);
});

test('configured public HTTPS origin handles TLS termination without trusting forwarded headers', () => {
  const request = (origin, headers = {}) => new Request('http://internal.example.test:8080/portal', {
    method: 'POST', headers: { ...headers, origin },
  });
  const publicOrigin = 'https://portal.example.test';
  assert.equal(isSameOriginPortalMutation(request(publicOrigin), publicOrigin), true);
  assert.equal(isSameOriginPortalMutation(request(publicOrigin), publicOrigin + '/'), true);
  for (const origin of ['http://portal.example.test', 'http://internal.example.test:8080', 'https://evil.example.test', 'null']) {
    assert.equal(isSameOriginPortalMutation(request(origin, {
      host: 'evil.example.test', 'x-forwarded-host': 'evil.example.test', 'x-forwarded-proto': 'https',
    }), publicOrigin), false);
  }
  for (const invalid of ['', 'http://portal.example.test', 'https://portal.example.test/path', 'https://portal.example.test?x=1', 'https://user@portal.example.test', 'https://portal.example.test#x', 'https://portal.example.test,https://evil.example.test']) {
    assert.equal(isSameOriginPortalMutation(request(publicOrigin), invalid), false);
  }
  assert.equal(isSameOriginPortalMutation(new Request('http://internal.example.test:8080/portal', { method: 'POST' }), publicOrigin), false);
});

import { canReadPortalSupplierOrderParent } from './portal-session.server.mjs';
test('supplier thread parent policy separates JJ and ordinary restock, including legacy supplier spelling', async () => {
  const staff = pageAccess => ({ active: true, role: 'user', pageAccess });
  const restock = staff({ restock: true });
  const jj = staff({ 'jj-restock': true });
  const samples = staff({ samples: true });
  const parents = { 1: { supplier: 'Karma East' }, 2: { supplier: ' jJ ' }, 3: { supplier: 'Other factory' }, 4: { supplier: '' } };
  let calls = 0;
  const db = { supplierOrder: { findUnique: async query => {
    calls++;
    assert.deepEqual(query.select, { supplier: true });
    return parents[query.where.id] ?? null;
  } } };
  for (const id of [1, 3, 4]) {
    assert.equal(await canReadPortalSupplierOrderParent(db, restock, id, 'notes'), true);
    assert.equal(await canReadPortalSupplierOrderParent(db, jj, id, 'notes'), false);
  }
  assert.equal(await canReadPortalSupplierOrderParent(db, restock, 2, 'factory_notes'), false);
  assert.equal(await canReadPortalSupplierOrderParent(db, jj, 2, 'factory_notes'), true);
  assert.equal(await canReadPortalSupplierOrderParent(db, { ...jj, role: 'superadmin' }, 1, 'notes'), true);
  assert.equal(await canReadPortalSupplierOrderParent(db, restock, 99, 'notes'), false);
  const before = calls;
  for (const [identity, id, field] of [[samples, 1, 'notes'], [restock, 1, 'sample_notes'], [restock, 1, 'unknown'], [restock, -1, 'notes'], [restock, 1.5, 'notes'], [{ ...jj, active: false }, 2, 'notes'], [null, 2, 'notes']]) {
    assert.equal(await canReadPortalSupplierOrderParent(db, identity, id, field), false);
  }
  assert.equal(calls, before);
  await assert.rejects(canReadPortalSupplierOrderParent({ supplierOrder: { findUnique: async () => { throw new Error('synthetic database outage'); } } }, restock, 1, 'notes'), /synthetic database outage/);
});

import { canReadPortalSampleNoteParent, parsePortalCountParent } from './portal-session.server.mjs';
test('legacy sample notes require current samples permission and an existing iteration', async () => {
  const staff = { active: true, role: 'user', pageAccess: { samples: true } };
  let calls = 0;
  const db = { sampleIteration: { findUnique: async query => {
    calls++;
    assert.deepEqual(query.select, { id: true });
    return query.where.id === 7 ? { id: 7 } : null;
  } } };
  const read = (identity, id, type = 'supplier_order', field = 'sample_notes', entityKey = null) =>
    canReadPortalSampleNoteParent(db, identity, id, type, field, entityKey);
  assert.equal(await read(staff, 7), true);
  assert.equal(await read(staff, 8), false);
  assert.equal(await read({ ...staff, role: 'superadmin', pageAccess: {} }, 7), true);
  const before = calls;
  for (const identity of [null, { ...staff, active: false }, { ...staff, pageAccess: { restock: true } }, { ...staff, pageAccess: { 'jj-restock': true } }]) assert.equal(await read(identity, 7), false);
  for (const id of [0, -1, 1.5, 2147483648, '7']) assert.equal(await read(staff, id), false);
  assert.equal(await read(staff, 7, 'collection_row'), false);
  assert.equal(await read(staff, 7, 'supplier_order', 'notes'), false);
  assert.equal(await read(staff, 7, 'supplier_order', 'sample_notes', 'unexpected-row'), false);
  assert.equal(calls, before);
  await assert.rejects(canReadPortalSampleNoteParent({ sampleIteration: { findUnique: async () => { throw Error('synthetic outage'); } } }, staff, 7, 'supplier_order', 'sample_notes', null), /synthetic outage/);
});
test('count parent parsing rejects malformed and repeated IDs without widening scope', () => {
  const parse = query => parsePortalCountParent(new URLSearchParams(query));
  assert.deepEqual(parse(''), { valid: true, id: null });
  assert.deepEqual(parse('entityId=7'), { valid: true, id: 7 });
  assert.deepEqual(parse('entityId=2147483647'), { valid: true, id: 2147483647 });
  for (const query of ['entityId=', 'entityId=abc', 'entityId=0', 'entityId=-1', 'entityId=1.5', 'entityId=1e2', 'entityId=0x10', 'entityId=+7', 'entityId=2147483648', 'entityId=7&entityId=7', 'entityId=7&entityId=bad']) assert.deepEqual(parse(query), { valid: false, id: null }, query);
});


import { parsePortalThreadQuery } from './portal-session.server.mjs';
test('thread drawer parser preserves real keys and rejects ambiguous parent IDs', () => {
  const parse = thread => parsePortalThreadQuery(new URLSearchParams({ thread }));
  assert.deepEqual(parse('supplier_order:7::sample_notes'), { thread: 'supplier_order:7::sample_notes', where: { entityType: 'supplier_order', orderId: 7, entityKey: null, field: 'sample_notes' } });
  assert.deepEqual(parse('fabric_row:0:stable-row:notes')?.where, { entityType: 'fabric_row', orderId: 0, entityKey: 'stable-row', field: 'notes' });
  assert.deepEqual(parse('collection_row:2147483647:row:custom:notes')?.where, { entityType: 'collection_row', orderId: 2147483647, entityKey: 'row', field: 'custom:notes' });
  for (const id of ['', '-1', '1.5', '1e2', '0x10', '07', '+7', ' 7', '2147483648', '9007199254740992', 'Infinity']) assert.equal(parse('supplier_order:' + id + '::notes'), null, id);
  for (const value of ['', 'supplier_order:7', 'supplier_order:7:', 'supplier_order:7::', ':7::notes']) assert.equal(parse(value), null, value);
  assert.equal(parsePortalThreadQuery(new URLSearchParams()), null);
  assert.equal(parsePortalThreadQuery(new URLSearchParams('thread=supplier_order%3A7%3A%3Anotes&thread=supplier_order%3A8%3A%3Anotes')), null);
});


import { filterPortalSupplierCountGroups } from './portal-session.server.mjs';
test('supplier count groups use actual supplier and separate sample iteration namespaces', async () => {
  const groups = [
    { orderId: 7, entityKey: null, field: 'notes', _count: { _all: 3 } },
    { orderId: 7, entityKey: null, field: 'sample_notes', _count: { _all: 5 } },
    { orderId: 8, entityKey: null, field: 'factory_notes', _count: { _all: 2 } },
    { orderId: 9, entityKey: null, field: 'sample_notes' },
    { orderId: 10, entityKey: null, field: 'notes' },
    { orderId: 7, entityKey: null, field: 'unexpected' },
    { orderId: 7, entityKey: 'wrong-key', field: 'notes' },
    { orderId: 0, entityKey: null, field: 'notes' },
    { orderId: 2147483648, entityKey: null, field: 'notes' },
  ];
  const calls = [];
  const db = {
    supplierOrder: { findMany: async q => { calls.push(['orders', q]); return [{ id: 7, supplier: ' JJ ' }, { id: 8, supplier: 'Other' }].filter(p => q.where.id.in.includes(p.id)); } },
    sampleIteration: { findMany: async q => { calls.push(['samples', q]); return [{ id: 7 }].filter(p => q.where.id.in.includes(p.id)); } },
  };
  const identity = (...pages) => ({ active: true, role: 'user', pageAccess: Object.fromEntries(pages.map(p => [p, true])) });
  const filter = actor => filterPortalSupplierCountGroups(db, actor, groups);
  assert.deepEqual(await filter(identity('restock')), [groups[2]]);
  assert.deepEqual(await filter(identity('jj-restock')), [groups[0]]);
  assert.deepEqual(await filter(identity('samples')), [groups[1]]);
  assert.deepEqual(await filter(identity('restock', 'samples')), [groups[1], groups[2]]);
  assert.deepEqual(await filter({ active: true, role: 'superadmin' }), groups.slice(0, 3));
  calls.length = 0;
  assert.deepEqual(await filter(null), []);
  assert.deepEqual(await filter({ ...identity('restock'), active: false }), []);
  assert.equal(calls.length, 0);
  await assert.rejects(filterPortalSupplierCountGroups({ supplierOrder: { findMany: async () => { throw new Error('database unavailable'); } } }, identity('restock'), groups), /database unavailable/);
});
test('supplier count scope batches parent lookups without returning missing parents', async () => {
  const groups = Array.from({ length: 1001 }, (_, i) => ({ orderId: i + 1, entityKey: null, field: 'notes' }));
  const batches = [];
  const db = { supplierOrder: { findMany: async q => {
    batches.push(q.where.id.in.length);
    assert.deepEqual(q.select, { id: true, supplier: true });
    return q.where.id.in.filter(id => id === 1001).map(id => ({ id, supplier: 'Other' }));
  } } };
  assert.deepEqual(await filterPortalSupplierCountGroups(db, { active: true, role: 'user', pageAccess: { restock: true } }, groups), [groups[1000]]);
  assert.deepEqual(batches, [500, 500, 1]);
});
