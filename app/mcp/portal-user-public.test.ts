import test from "node:test";
import assert from "node:assert/strict";
import { publicPortalUser } from "./portal-user-public.ts";

test("public portal user omits credentials without mutating stored records", () => {
  const stored = { id: "fixture", name: "Synthetic user", passwordHash: "synthetic-hash", role: "user", pageAccess: { restock: true } };
  const result = publicPortalUser(stored);
  assert.deepEqual(result, { id: "fixture", name: "Synthetic user", role: "user", pageAccess: { restock: true } });
  assert.equal(stored.passwordHash, "synthetic-hash");
  assert.equal(Object.hasOwn(result, "passwordHash"), false);
});
test("active user preserves presence metadata but never serializes hash", () => {
  const result = publicPortalUser({ id: "fixture", passwordHash: "synthetic-hash", initials: "SU", lastSeen: 123 });
  assert.deepEqual(result, { id: "fixture", initials: "SU", lastSeen: 123 });
  assert.equal(JSON.stringify(result).includes("synthetic-hash"), false);
});
