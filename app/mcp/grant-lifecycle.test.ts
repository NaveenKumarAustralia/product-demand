import assert from "node:assert/strict";
import test from "node:test";
import { scopeIsSubset, rotateGrantToken, revokeGrantTokens } from "./grant-lifecycle.js";
test("grant rotation cannot broaden or invent scopes", () => {
  const full = "portal:read portal:write";
  for (const s of [full, "portal:read", " portal:read  portal:write "]) assert.equal(scopeIsSubset(s, full), true);
  for (const s of ["", "portal:write", "portal:read portal:admin", "portal:read portal:write-extra"]) assert.equal(scopeIsSubset(s, full), false);
  assert.equal(scopeIsSubset(full, "portal:read"), false);
  assert.equal(scopeIsSubset("portal:read", ""), false);
});
test("invalid grant inputs never open a transaction", async () => {
  const db = { $transaction() { throw new Error("unexpected transaction"); } };
  assert.equal(await revokeGrantTokens(db, ""), false);
  assert.equal(await rotateGrantToken(db, "", 1, {}), "denied");
  assert.equal(await rotateGrantToken(db, "g", 0, {}), "denied");
  assert.equal(await rotateGrantToken(db, "g", 1, {}), "denied");
});
