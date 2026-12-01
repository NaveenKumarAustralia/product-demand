import assert from "node:assert/strict";
import { test } from "node:test";
import { sampleUnreadMentionFilter } from "./sample-note-notification-filter.js";

test("legacy sample note cleanup targets only unread top-level mentions", () => {
  assert.deepEqual(sampleUnreadMentionFilter(42), {
    orderId: 42, field: "sample_notes", readAt: null, parentMessageId: null
  });
});
