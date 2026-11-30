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
