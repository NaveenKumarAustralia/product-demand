import test from "node:test";
import assert from "node:assert/strict";
import { loadPortalForCurrentUser } from "./portal-loader-gate.ts";

test("signed-out loader returns only the login flag and never runs business data loading", async () => {
  let calls = 0;
  const result = await loadPortalForCurrentUser(async () => null, async () => {
    calls++;
    return { orders: ["private synthetic order"] };
  });
  assert.deepEqual(result, { loginBlocked: true });
  assert.equal(calls, 0);
});
test("authenticated loader passes the verified identity to the normal data loader", async () => {
  const identity = { id: "synthetic-user" };
  const expected = { loginBlocked: false, orders: ["synthetic order"] };
  assert.equal(await loadPortalForCurrentUser(async () => identity, async (actual) => {
    assert.equal(actual, identity);
    return expected;
  }), expected);
});
test("identity lookup failure does not fall back to business data loading", async () => {
  let calls = 0;
  await assert.rejects(loadPortalForCurrentUser(async () => { throw new Error("synthetic database error"); }, async () => { calls++; }), /synthetic database error/);
  assert.equal(calls, 0);
});
