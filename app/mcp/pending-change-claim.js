// Claim is bound to the authenticated actor/grant and valid expiry at request time.
// This is replay/expiry protection, not independent proof of human approval.
// Only explicitly supported legacy operations may use this claim. Independent
// messaging approval and any future/unknown kind must never fall through.
export const LEGACY_CHANGE_KINDS = Object.freeze(["create_order", "amend_quantities", "update_order", "add_note", "replace_note", "delete_order", "create_fabric_order"]);
async function claimPendingChange(db, id, principal, now = new Date()) {
  return db.mcpPendingChange.updateMany({
    where: { id, kind: { in: [...LEGACY_CHANGE_KINDS] }, grantId: principal.grantId, portalUserId: principal.portalUserId, status: "pending", expiresAt: { gt: now } },
    data: { status: "executing" },
  });
}
export { claimPendingChange };
