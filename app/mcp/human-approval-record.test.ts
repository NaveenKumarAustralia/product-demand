import assert from "node:assert/strict";
import test from "node:test";
import { approvalAuthorityMatches, recordStoredApproval, staffReplyScopeAllowed } from "./human-approval-record.js";

test("human approval authority rejects stale, ambiguous or unauthorized grants", () => {
  const now = new Date("2026-11-29T00:00:00Z");
  const user = { id: "owner", role: "admin", active: true };
  const change = { grantId: "grant", portalUserId: "owner" };
  const token = { ...change, scope: "portal:read portal:write", revokedAt: null, rotatedAt: null,
    refreshExpiresAt: new Date(now.getTime()+60000) };
  const check = (users: unknown, tokens: unknown, id = "owner") => approvalAuthorityMatches(users, tokens, change, id, now);
  assert.equal(check([user], [token]), true);
  assert.equal(check([{ ...user, role: "superadmin" }], [token]), true);
  assert.equal(check([user], [{ ...token, rotatedAt: now }, token]), true);
  for (const users of [null, [], [user,user], [{ ...user, role: "user" }], [{ ...user, active: false }], [{ ...user, active: "true" }]]) {
    assert.equal(check(users, [token]), false);
  }
  for (const tokens of [[], [token,token], [{ ...token, grantId: "wrong" }], [{ ...token, portalUserId: "wrong" }],
    [{ ...token, scope: "portal:read" }], [{ ...token, scope: "portal:write-extra" }],
    [{ ...token, revokedAt: now }], [{ ...token, rotatedAt: now }],
    [{ ...token, refreshExpiresAt: now }], [{ ...token, refreshExpiresAt: "bad" }],
    [{ ...token, rotatedAt: now, revokedAt: now }, token]]) {
    assert.equal(check([user], tokens), false);
  }
  assert.equal(check([user], [token], "other"), false);
});

test("invalid record input cannot start a database transaction", async () => {
  const db = { $transaction() { throw new Error("unexpected DB call"); } };
  for (const args of [["", "owner", "a".repeat(64)], ["id", "", "a".repeat(64)], ["id", "owner", "bad"]]) {
    assert.equal(await recordStoredApproval(db, args[0], args[1], args[2]), false);
  }
});


test("fabric reply permission follows current Fabric page grant", () => {
  const user = { id: "owner", name: "Synthetic owner", role: "admin", active: true };
  const check = (users: unknown) => staffReplyScopeAllowed(users, "owner", "fabric_row");
  const allowed = { ...user, pageAccess: { fabric: true } };
  assert.equal(check([allowed]), true);
  assert.equal(check([{ ...user, role: "superadmin" }]), true);
  for (const users of [[user], [{ ...user, pageAccess: { reorder: true } }],
    [{ ...allowed, pageAccess: { fabric: "true" } }], [{ ...allowed, active: false }],
    [{ ...allowed, role: "user" }], [allowed, allowed]]) assert.equal(check(users), false);
  const now = new Date("2026-11-29T00:00:00Z");
  const change = { grantId: "grant", portalUserId: "owner", kind: "staff_reply", before: { entityType: "fabric_row" } };
  const token = { grantId: "grant", portalUserId: "owner", scope: "portal:read portal:write",
    revokedAt: null, rotatedAt: null, refreshExpiresAt: new Date(now.getTime()+60000) };
  assert.equal(approvalAuthorityMatches([allowed], [token], change, "owner", now), true);
  assert.equal(approvalAuthorityMatches([user], [token], change, "owner", now), false);
  const newMessage = { ...change, kind: "fabric_staff_message", before: { entityKey: "synthetic-row" } };
  assert.equal(approvalAuthorityMatches([allowed], [token], newMessage, "owner", now), true);
  assert.equal(approvalAuthorityMatches([user], [token], newMessage, "owner", now), false);
  assert.equal(approvalAuthorityMatches([{ ...user, role: "superadmin" }], [token], newMessage, "owner", now), true);
});
