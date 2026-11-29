// Claim is bound to the authenticated actor/grant and valid expiry at request time.
// This is replay/expiry protection, not independent proof of human approval.
async function claimPendingChange(db, id, principal, now = new Date()) {
  return db.mcpPendingChange.updateMany({
    where: { id, grantId: principal.grantId, portalUserId: principal.portalUserId, status: "pending", expiresAt: { gt: now } },
    data: { status: "executing" },
  });
}
export { claimPendingChange };
