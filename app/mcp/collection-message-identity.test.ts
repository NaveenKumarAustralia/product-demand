import assert from "node:assert/strict";
import { test } from "node:test";
import { collapseCollectionMessages } from "./collection-message-identity.js";

const legacy = { id: 1, field: "task:a", parentMessageId: null, logicalMessageId: null, fromName: "Staff", body: "Done", createdAt: new Date(0) };
test("legacy identical comments on different tasks stay visible", () => {
  const other = { ...legacy, id: 2, field: "task:b" };
  assert.deepEqual(collapseCollectionMessages([legacy, other]), [legacy, other]);
});
test("legacy recipient copies still group only within the same field and timestamp", () => {
  const copy = { ...legacy, id: 2, fromName: "staff" };
  const later = { ...legacy, id: 3, createdAt: new Date(1) };
  assert.deepEqual(collapseCollectionMessages([legacy, copy, later]), [legacy, later]);
});
test("identified sends group by ID without collapsing identical independent sends or legacy rows", () => {
  const first = { ...legacy, id: 2, logicalMessageId: "send-1" };
  const copy = { ...first, id: 3, createdAt: new Date(1) };
  const second = { ...first, id: 4, logicalMessageId: "send-2" };
  const otherTask = { ...first, id: 5, field: "task:b" };
  const otherParent = { ...first, id: 6, parentMessageId: 99 };
  assert.deepEqual(collapseCollectionMessages([legacy, first, copy, second, otherTask, otherParent]), [legacy, first, second, otherTask, otherParent]);
});
