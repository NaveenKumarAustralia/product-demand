// Sample notes use a legacy cell identity (orderId + sample_notes).
// Preserve unread replies on note edits: only top-level notification copies
// are eligible for the existing stale-mention cleanup. This deliberately
// does not migrate legacy identities or change parent-retention semantics.
export function sampleUnreadMentionFilter(iterationId) {
  return { orderId: iterationId, field: "sample_notes", readAt: null, parentMessageId: null };
}
