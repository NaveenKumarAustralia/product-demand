import assert from "node:assert/strict";
import test from "node:test";
import { approvalPreviewDigest } from "./approval-preview-binding.js";

const row = {
  id: "synthetic-id",
  grantId: "synthetic-grant",
  portalUserId: "synthetic-user",
  kind: "amend_quantities",
  summary: "Synthetic change",
  payload: { sizes: [{ size: "S", qty: 10 }, { size: "M", qty: 20 }], orderId: 42 },
  before: { qty: 5, label: "Test" },
  createdAt: new Date("2026-11-29T00:00:00Z"),
  expiresAt: new Date("2026-11-29T00:30:00Z"),
};

test("deterministic canonical binding, independent of object key order", () => {
  const reordered = { ...row, payload: { orderId: 42, sizes: [{ qty: 10, size: "S" }, { qty: 20, size: "M" }] }, before: { label: "Test", qty: 5 } };
  assert.match(approvalPreviewDigest(row), /^[a-f0-9]{64}$/);
  assert.equal(approvalPreviewDigest(row), approvalPreviewDigest(reordered));
});

test("identity, operation, summary, payload, snapshot and timestamps are bound", () => {
  const changes = [
    { id: "different" }, { grantId: "different" }, { portalUserId: "different" },
    { kind: "delete_order" }, { summary: "Changed" },
    { payload: { ...row.payload, orderId: 43 } },
    { payload: { ...row.payload, sizes: [...row.payload.sizes].reverse() } },
    { before: { ...row.before, qty: 6 } }, { before: null },
    { createdAt: new Date("2026-11-29T00:01:00Z") },
    { expiresAt: new Date("2026-11-29T00:31:00Z") },
  ];
  for (const patch of changes) assert.notEqual(approvalPreviewDigest(row), approvalPreviewDigest({ ...row, ...patch }));
});

test("malformed or incomplete stored snapshots fail closed", () => {
  const malformed = [
    { id: "" }, { grantId: "" }, { portalUserId: "" }, { kind: "" }, { summary: "" },
    { payload: undefined }, { before: undefined }, { payload: { qty: Infinity } },
    { payload: { invalid: undefined } }, { payload: new Date() },
    { payload: Array(2) }, { expiresAt: new Date(NaN) },
    { expiresAt: row.createdAt },
  ];
  for (const patch of malformed) assert.throws(() => approvalPreviewDigest({ ...row, ...patch }), TypeError);
});
