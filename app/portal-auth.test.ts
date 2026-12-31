import { test } from "node:test";
import assert from "node:assert/strict";
import { actAsPortalUser, portalLoginCookie, portalUserIdFromRequest } from "./portal-auth.server.ts";

const koku = { id: "11111111-aaaa", passwordHash: "hash-1", active: true };
const staff = { id: "22222222-bbbb", passwordHash: "hash-2", active: true };
const bot = { id: "mcp-chatgpt", passwordHash: "", active: true };
const users = [koku, staff, bot];
const req = (cookie?: string) => new Request("http://x/portal", cookie ? { headers: { cookie } } : {});
const pair = (c: string) => c.split(";")[0];

test("a signed login works", () => {
  assert.equal(portalUserIdFromRequest(req(`a=1; ${pair(portalLoginCookie(koku))}`), users), koku.id);
});
test("a bare id, as in the old cookie, is refused", () => {
  for (const u of users) assert.equal(portalUserIdFromRequest(req(`supplier_portal_user=${u.id}`), users), null);
  assert.equal(portalUserIdFromRequest(req(), users), null);
});
test("changing the id or expiry breaks the signature", () => {
  const c = pair(portalLoginCookie(staff));
  assert.equal(portalUserIdFromRequest(req(c.replace(staff.id, koku.id)), users), null);
  assert.equal(portalUserIdFromRequest(req(c.replace(/\.(\d+)\./, (_m, n) => `.${Number(n) + 1}.`)), users), null);
});
test("expiry, password change, deactivation and removal end the login", () => {
  const c = pair(portalLoginCookie(koku));
  assert.equal(portalUserIdFromRequest(req(c), users, Date.now() + 31 * 864e5), null);
  assert.equal(portalUserIdFromRequest(req(c), [{ ...koku, passwordHash: "new" }]), null);
  assert.equal(portalUserIdFromRequest(req(c), [{ ...koku, active: false }]), null);
  assert.equal(portalUserIdFromRequest(req(c), []), null);
});
test("an account without a password cannot log in, only the server can act as it", () => {
  assert.equal(portalUserIdFromRequest(req(pair(portalLoginCookie(bot))), users), null);
  const r = req(); actAsPortalUser(r, bot.id);
  assert.equal(portalUserIdFromRequest(r, users), bot.id);
});
test("garbage cookies do not throw", () => {
  for (const v of ["%", "%E0%A4%A", "...", "a.1.b"]) assert.equal(portalUserIdFromRequest(req(`supplier_portal_user=${v}`), users), null);
});
