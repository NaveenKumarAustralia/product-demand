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
