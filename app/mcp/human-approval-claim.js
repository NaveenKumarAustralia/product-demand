import { approvalPreviewDigest } from "./approval-preview-binding.js";
import { approvalAuthorityMatches, lockApprovalAuthority, storedReplyCellAllowed } from "./human-approval-record.js";

// Development prototype only. No runtime caller or human approval route.
// The future caller MUST supply the authenticated bearer token's database ID
// and client ID (not caller-controlled tool parameters). The candidate MCP
// principal now carries tokenId; the human route and executor remain unwired.
// The standalone claim wrapper is not sufficient for later business writes.
// The in-transaction helper permits a narrowly scoped executor to hold authority locks through commit.
export function approvalMatches(change, approval, principal, now, digest) {
  return Boolean(change && approval && principal && now instanceof Date && Number.isFinite(now.getTime()) &&
    change.status === "pending" && change.id === approval.changeId &&
    change.grantId === principal.grantId && change.portalUserId === principal.portalUserId &&
    approval.grantId === principal.grantId && approval.approverPortalUserId === principal.portalUserId &&
    approval.bindingVersion === 1 && typeof digest === "string" && /^[a-f0-9]{64}$/.test(digest) &&
    approval.digest === digest && approval.revokedAt === null && approval.consumedAt === null &&
    change.createdAt instanceof Date && change.expiresAt instanceof Date &&
    approval.approvedAt instanceof Date && approval.expiresAt instanceof Date &&
    change.createdAt <= approval.approvedAt && approval.approvedAt <= now &&
    approval.approvedAt < approval.expiresAt && now < approval.expiresAt &&
    approval.expiresAt <= change.expiresAt && now < change.expiresAt);
}

// Both future approval/revocation routes must use the same lock order.
// DB clock is sampled after obtaining locks; no business executor is called.
export async function claimWithStoredApproval(db, id, principal) {
  return db.$transaction(tx => claimStoredApprovalInTransaction(tx, id, principal), { maxWait: 10000, timeout: 20000 });
}

// Internal transaction helper: caller MUST roll back on execution failure.
export async function claimStoredApprovalInTransaction(tx, id, principal, expectedKind = null) {
    const locked = await tx.$queryRaw`SELECT "id" FROM "McpPendingChange" WHERE "id" = ${id} FOR UPDATE`;
    if (locked.length !== 1) return false;
    const lockedApproval = await tx.$queryRaw`SELECT "changeId" FROM "McpHumanApproval" WHERE "changeId" = ${id} FOR UPDATE`;
    if (lockedApproval.length !== 1) return false;
    const change = await tx.mcpPendingChange.findUnique({ where: { id } });
    const approval = await tx.mcpHumanApproval.findUnique({ where: { changeId: id } });
    if (!change || (expectedKind !== null && change.kind !== expectedKind) || !principal || change.grantId !== principal.grantId || change.portalUserId !== principal.portalUserId ||
        !Number.isSafeInteger(principal.tokenId) || principal.tokenId < 1 || typeof principal.clientId !== "string") return false;
    const authority = await lockApprovalAuthority(tx, change.grantId);
    if (!authority || !approvalAuthorityMatches(authority.users, authority.tokens, change, principal.portalUserId, authority.now)) return false;
    if (!await storedReplyCellAllowed(tx, authority.users, principal.portalUserId, change)) return false;
    const { now, tokens } = authority;
    const current = tokens.find(t => t.rotatedAt === null);
    if (!current || current.id !== principal.tokenId || current.clientId !== principal.clientId ||
        !(current.accessExpiresAt instanceof Date) || current.accessExpiresAt <= now) return false;
    let digest;
    try { digest = approvalPreviewDigest(change); } catch { return false; }
    if (!approvalMatches(change, approval, principal, now, digest)) return false;
    const claimed = await tx.mcpPendingChange.updateMany({
      where: { id, grantId: principal.grantId, portalUserId: principal.portalUserId, status: "pending", expiresAt: { gt: now } },
      data: { status: "executing" },
    });
    if (claimed.count !== 1) throw new Error("Pending claim lost; transaction rolled back");
    const consumed = await tx.mcpHumanApproval.updateMany({
      where: { changeId: id, digest, bindingVersion: 1, grantId: principal.grantId, approverPortalUserId: principal.portalUserId, consumedAt: null, revokedAt: null, expiresAt: { gt: now } },
      data: { consumedAt: now },
    });
    if (consumed.count !== 1) throw new Error("Approval consumption lost; transaction rolled back");
    return true;
}
