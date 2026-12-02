import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { createRegisteredPortalSession, verifyRegisteredPortalSession, revokeRegisteredPortalSession, revokeAllRegisteredPortalSessions, issueLockedPortalLogin, replaceLockedPortalStaffAccount, readPortalRequestIdentity, addLockedPortalStaffAccount, removeLockedPortalStaffAccount } from '../app/mcp/portal-session.server.mjs';

const expected = 'postgresql://portal_test:portal_test@127.0.0.1:5432/portal_session_test?schema=public';
if (process.env.CI !== 'true' || process.env.PORTAL_DISPOSABLE_DB !== 'yes' || process.env.DATABASE_URL !== expected) {
  throw new Error('Refusing to run outside the disposable portal session database');
}
const { PrismaClient } = await import('@prisma/client');
const db = new PrismaClient();
const digest = token => createHash('sha256').update(token).digest('hex');
const key = 'ab'.repeat(32);
const now = Date.now();
const alice = { id: 'synthetic-alice', active: true, passwordHash: 'synthetic-alice-hash', role: 'user' };
const bob = { id: 'synthetic-bob', active: true, passwordHash: 'synthetic-bob-hash', role: 'admin' };

test('persistent Prisma registry: issue, verify, revoke, isolate accounts, expire', async () => {
  try {
    assert.equal(await db.portalLoginSession.count(), 0);
    const store = db.portalLoginSession;
    const a = await createRegisteredPortalSession(store, alice, key, now);
    const a2 = await createRegisteredPortalSession(store, alice, key, now);
    const b = await createRegisteredPortalSession(store, bob, key, now);
    assert.notEqual(a, a2);
    const rows = await store.findMany();
    assert.equal(rows.length, 3);
    assert.ok(rows.every(row => /^[0-9a-f]{64}$/.test(row.tokenDigest)));
    assert.ok(rows.some(row => row.tokenDigest === digest(a) && row.userId === alice.id));
    assert.ok(rows.every(row => !JSON.stringify(row).includes(a)));
    assert.equal(await verifyRegisteredPortalSession(store, a, [alice, bob], key, now), alice);
    assert.equal(await verifyRegisteredPortalSession(store, a, [{ ...alice, role: 'admin' }], key, now).then(u => u?.role), 'admin');
    assert.equal(await verifyRegisteredPortalSession(store, a, [{ ...alice, active: false }], key, now), null);
    assert.equal(await verifyRegisteredPortalSession(store, a, [{ ...alice, passwordHash: 'changed' }], key, now), null);
    await revokeRegisteredPortalSession(store, a);
    await revokeRegisteredPortalSession(store, a);
    assert.equal(await verifyRegisteredPortalSession(store, a, [alice, bob], key, now), null);
    assert.equal(await verifyRegisteredPortalSession(store, a2, [alice, bob], key, now), alice);
    await revokeAllRegisteredPortalSessions(store, alice.id);
    assert.equal(await verifyRegisteredPortalSession(store, a2, [alice, bob], key, now), null);
    assert.equal(await verifyRegisteredPortalSession(store, b, [alice, bob], key, now), bob);
    await store.update({ where: { tokenDigest: digest(b) }, data: { expiresAt: new Date(now - 1) } });
    assert.equal(await verifyRegisteredPortalSession(store, b, [alice, bob], key, now), null);
    await revokeRegisteredPortalSession(store, b);
    assert.equal(await store.count(), 0);
  } finally {
    await db.portalLoginSession.deleteMany();
  }
});

test('locked staff lifecycle preserves independent edits, rejects stale and unauthorized changes, and revokes sessions', async () => {
  const staffKey = 'supplier-portal-users-v1';
  const root = { id: 'synthetic-root', name: 'Root', role: 'superadmin', active: true, passwordHash: 'root-test-hash' };
  const a = { ...alice, name: 'Alice', pageAccess: {} };
  const b = { ...bob, name: 'Bob', pageAccess: {} };
  const check = async (password, hash) => password === hash;
  const request = token => new Request('https://synthetic.invalid/portal', { headers: { cookie: 'supplier_portal_session=' + token } });
  try {
    assert.equal(await db.portalSetting.count({ where: { key: staffKey } }), 0);
    await db.portalSetting.create({ data: { key: staffKey, value: [root, a, b] } });
    const rootToken = await issueLockedPortalLogin(db, 'Root', root.passwordHash, check, key);
    const aToken = await issueLockedPortalLogin(db, 'Alice', a.passwordHash, check, key);
    const bToken = await issueLockedPortalLogin(db, 'Bob', b.passwordHash, check, key);
    assert.ok(rootToken && aToken && bToken);
    assert.equal(await issueLockedPortalLogin(db, 'Alice', 'wrong', check, key), null);
    const aNext = { ...a, pageAccess: { cutting: true } };
    const bNext = { ...b, pageAccess: { finishing: true } };
    await assert.rejects(replaceLockedPortalStaffAccount(db, request(aToken), key, b, bNext), /denied/);
    await assert.rejects(replaceLockedPortalStaffAccount(db, request(bToken), key, root, { ...root, role: 'user' }), /denied/);
    const results = await Promise.all([
      replaceLockedPortalStaffAccount(db, request(rootToken), key, a, aNext),
      replaceLockedPortalStaffAccount(db, request(rootToken), key, b, bNext),
    ]);
    assert.deepEqual(results, [{ changed: true }, { changed: true }]);
    const saved = await db.portalSetting.findUnique({ where: { key: staffKey } });
    assert.deepEqual(saved.value, [root, aNext, bNext]);
    await assert.rejects(replaceLockedPortalStaffAccount(db, request(rootToken), key, a, { ...a, name: 'Stale edit' }), /reload/);
    assert.equal(await readPortalRequestIdentity(db, request(aToken), key), null);
    assert.equal(await readPortalRequestIdentity(db, request(bToken), key), null);
    assert.equal((await readPortalRequestIdentity(db, request(rootToken), key)).id, root.id);
    await assert.rejects(replaceLockedPortalStaffAccount(db, request(rootToken), key, root, { ...root, active: false }), /active super administrator/);
    // Concurrent issuance and disable: issuance either sees the disabled user
    // or commits first and its token is revoked by the subsequent change.
    const [racingToken] = await Promise.all([
      issueLockedPortalLogin(db, 'Alice', aNext.passwordHash, check, key),
      replaceLockedPortalStaffAccount(db, request(rootToken), key, aNext, { ...aNext, active: false }),
    ]);
    if (racingToken) assert.equal(await readPortalRequestIdentity(db, request(racingToken), key), null);
    assert.equal(await issueLockedPortalLogin(db, 'Alice', aNext.passwordHash, check, key), null);
    assert.equal(await db.portalLoginSession.count({ where: { userId: a.id } }), 0);
    // Account creation/removal participates in the same lock as login and updates.
    const c = { id: 'synthetic-charlie', name: 'Charlie', role: 'user', active: true, passwordHash: 'charlie-test-hash' };
    const d = { id: 'synthetic-delta', name: 'Delta', role: 'user', active: true, passwordHash: 'delta-test-hash' };
    const freshBob = await issueLockedPortalLogin(db, 'Bob', bNext.passwordHash, check, key);
    assert.ok(freshBob);
    await assert.rejects(addLockedPortalStaffAccount(db, request(freshBob), key, { ...c, role: 'superadmin' }), /denied/);
    await Promise.all([
      addLockedPortalStaffAccount(db, request(rootToken), key, c),
      addLockedPortalStaffAccount(db, request(rootToken), key, d),
    ]);
    const afterAdd = (await db.portalSetting.findUnique({ where: { key: staffKey } })).value;
    assert.equal(afterAdd.length, 5);
    assert.ok(afterAdd.some(u => u.id === c.id) && afterAdd.some(u => u.id === d.id));
    await assert.rejects(addLockedPortalStaffAccount(db, request(rootToken), key, { ...c, id: 'another-id' }), /Duplicate/);
    await assert.rejects(addLockedPortalStaffAccount(db, request(rootToken), key, { ...c, name: 'Other' }), /Duplicate/);
    const cToken = await issueLockedPortalLogin(db, 'Charlie', c.passwordHash, check, key);
    assert.ok(cToken);
    await assert.rejects(addLockedPortalStaffAccount(db, request(cToken), key, { ...d, id: 'unauthorized' }), /denied/);
    await assert.rejects(removeLockedPortalStaffAccount(db, request(cToken), key, d), /denied/);
    await assert.rejects(removeLockedPortalStaffAccount(db, request(freshBob), key, root), /denied/);
    await assert.rejects(removeLockedPortalStaffAccount(db, request(rootToken), key, root), /denied/);
    await assert.rejects(removeLockedPortalStaffAccount(db, request(rootToken), key, { ...d, name: 'Stale' }), /reload/);
    const [racingRemovalToken] = await Promise.all([
      issueLockedPortalLogin(db, 'Charlie', c.passwordHash, check, key),
      removeLockedPortalStaffAccount(db, request(rootToken), key, c),
    ]);
    assert.equal(await readPortalRequestIdentity(db, request(cToken), key), null);
    if (racingRemovalToken) assert.equal(await readPortalRequestIdentity(db, request(racingRemovalToken), key), null);
    assert.equal(await db.portalLoginSession.count({ where: { userId: c.id } }), 0);
    assert.equal(await issueLockedPortalLogin(db, 'Charlie', c.passwordHash, check, key), null);
    assert.equal((await readPortalRequestIdentity(db, request(freshBob), key)).id, b.id);
    const afterRemove = (await db.portalSetting.findUnique({ where: { key: staffKey } })).value;
    assert.equal(afterRemove.length, 4);
    assert.ok(afterRemove.some(u => u.id === d.id) && !afterRemove.some(u => u.id === c.id));
  } finally {
    await db.portalLoginSession.deleteMany();
    await db.portalSetting.deleteMany({ where: { key: staffKey } });
    await db.$disconnect();
  }
});
