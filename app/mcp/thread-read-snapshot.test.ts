import assert from "node:assert/strict";
import { test } from "node:test";
import { threadReadSnapshotFilter } from "./thread-read-snapshot.js";

test("read receipt applies only to the current user's unread snapshot copies", () => {
  const rows = [
    { id: 1, userId: "staff-a", readAt: null },
    { id: 2, userId: "staff-b", readAt: null },
    { id: 3, userId: "staff-a", readAt: new Date() },
    { id: 4, userId: "staff-a", readAt: null },
  ];
  assert.deepEqual(threadReadSnapshotFilter(rows, "staff-a"), {
    userId: "staff-a", readAt: null, id: { in: [1, 4] }
  });
  assert.deepEqual(threadReadSnapshotFilter([], "staff-a").id.in, []);
  assert.deepEqual(threadReadSnapshotFilter(rows, "staff-c").id.in, []);
});
