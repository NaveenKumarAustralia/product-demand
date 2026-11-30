import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { createRegisteredPortalSession, verifyRegisteredPortalSession, revokeRegisteredPortalSession, revokeAllRegisteredPortalSessions } from '../app/mcp/portal-session.server.mjs';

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
    await db.$disconnect();
  }
});
