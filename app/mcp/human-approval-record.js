import { firstOrderApprovalFields } from "./first-order-approval-fields.js";
import { approvalPreviewDigest } from "./approval-preview-binding.js";
import { normalizePortalAuthUsers, canReadPortalPage, canReadPortalCollectionKind, canReadPortalSupplierOrderParent, canReadPortalSampleNoteParent } from "./portal-session.server.mjs";

// Candidate human approval route uses this helper; not deployed to production.
// The caller MUST separately authenticate and reauthenticate the human,
// verify CSRF/session challenge and render the full supported action.
// A supplied portalUserId or digest alone is NOT evidence of consent.
const USER_KEY = "supplier-portal-users-v1";
const MAX_APPROVAL_MS = 5 * 60 * 1000;

const COLLECTION_HUB_TYPES = new Set(["collection_group", "collection_sheet", "collection_task"]);

// Match the same conservative Collection Hub role boundary as the connector
// reader. The approval transaction must not accept an earlier elevated role.
export function staffReplyScopeAllowed(users, portalUserId, entityType) {
  if (!Array.isArray(users) || typeof portalUserId !== "string" || !portalUserId ||
      typeof entityType !== "string" || !entityType) return false;
  const matches = users.filter(u => u && typeof u === "object" && String(u.id ?? "") === portalUserId);
  if (matches.length !== 1 || !["admin", "superadmin"].includes(matches[0].role) ||
      !(matches[0].active === true || matches[0].active === undefined)) return false;
  // Fabric replies disclose the parent and participant list just like reads.
  // Reuse the same current page grant for preview, human review, confirmation
  // and stored reply disclosure. A revoked grant must not survive in a token.
  if (entityType === "fabric_row") {
    const actor = normalizePortalAuthUsers(users).find(u => u.id === portalUserId);
    return !!actor?.admin && canReadPortalPage(actor, "fabric");
  }
  return !COLLECTION_HUB_TYPES.has(entityType) || matches[0].role === "superadmin";
}

// Supplier and collection-row reply authority follows the actual current cell,
// not only its entity type. The stored snapshot is not a permission grant.
export async function staffReplyCellAllowed(tx, users, portalUserId, snapshot) {
  if (!snapshot || !staffReplyScopeAllowed(users, portalUserId, snapshot.entityType)) return false;
  if (!["supplier_order", "collection_row"].includes(snapshot.entityType)) return true;
  if (!Number.isSafeInteger(snapshot.id) || snapshot.id <= 0) return false;
  const parent = await tx.portalMessage.findUnique({ where: { id: snapshot.id },
    select: { entityType: true, orderId: true, entityKey: true, field: true } });
  if (!parent || ["entityType", "orderId", "entityKey", "field"].some(key => parent[key] !== snapshot[key])) return false;
  const actor = normalizePortalAuthUsers(users).find(u => u.id === portalUserId);
  if (!actor?.admin) return false;
  const {entityType, orderId, entityKey, field} = parent;
  if (entityType === "supplier_order") {
    if (entityKey !== null) return false;
    return field === "sample_notes"
      ? canReadPortalSampleNoteParent(tx, actor, orderId, entityType, field, entityKey)
      : canReadPortalSupplierOrderParent(tx, actor, orderId, field);
  }
  if (!Number.isSafeInteger(orderId) || orderId <= 0 || !entityKey ||
      !["factoryNotes", "notes", "loadingNotes"].includes(field) ||
      (!canReadPortalPage(actor, "collections") && !canReadPortalPage(actor, "jj-new-products"))) return false;
  const sheet = await tx.collection.findUnique({where:{id:orderId},select:{kind:true,rows:true}});
  return !!sheet && canReadPortalCollectionKind(actor,sheet.kind) &&
    Array.isArray(sheet.rows) && sheet.rows.filter(row => row && typeof row === "object" && !Array.isArray(row) && row.__rowKey === entityKey).length === 1;
}

export async function storedReplyCellAllowed(tx, users, portalUserId, change) {
  if (change.kind === "first_order_staff_message") {
    const p = firstOrderApprovalFields(change);
    if (!p || !Array.isArray(users) || change.portalUserId !== portalUserId) return false;
    const directory = normalizePortalAuthUsers(users);
    if (directory.length !== users.length) return false;
    const order = await tx.supplierOrder.findUnique({where:{id:p.expected.id},select:{
      id:true,supplier:true,productId:true,productTitle:true,notes:true,factoryNotes:true
    }});
    if (!order || ["id","supplier","productId","productTitle"].some(k => order[k] !== p.expected[k])) return false;
    const column = p.expected.field === "notes" ? "notes" : "factoryNotes";
    if (order[column] !== p.expected.note) return false;
    const page = order.supplier.trim().toLowerCase() === "jj" ? "jj-restock" : "restock";
    const actor = directory.find(u => u.id === portalUserId);
    if (!actor?.admin || actor.id === "mcp-chatgpt" || !canReadPortalPage(actor,page)) return false;
    if (p.recipients.some(r => {
      const user = directory.find(u => u.id === r.id);
      return !user || user.id === "__note__" || user.name !== r.name || !canReadPortalPage(user,page);
    })) return false;
    return await tx.portalMessage.count({where:{entityType:"supplier_order",orderId:order.id,entityKey:null,field:p.expected.field}}) === 0;
  }
  return change.kind !== "staff_reply" || await staffReplyCellAllowed(tx, users, portalUserId, change.before);
}

export function approvalAuthorityMatches(users, tokens, change, portalUserId, now) {
  if (!change || typeof portalUserId !== "string" || !portalUserId ||
      change.portalUserId !== portalUserId || !Array.isArray(users) ||
      !Array.isArray(tokens) || !(now instanceof Date) || !Number.isFinite(now.getTime())) return false;
  const matches = users.filter(u => u && typeof u === "object" && String(u.id ?? "") === portalUserId);
  if (matches.length !== 1 || !["admin", "superadmin"].includes(matches[0].role) ||
      !(matches[0].active === true || matches[0].active === undefined)) return false;
  if (change.kind === "staff_reply" && !staffReplyScopeAllowed(users, portalUserId, change.before?.entityType)) return false;
  if (change.kind === "fabric_staff_message" && !staffReplyScopeAllowed(users, portalUserId, "fabric_row")) return false;
  if (!tokens.length || tokens.some(t => !t || t.grantId !== change.grantId ||
      t.portalUserId !== portalUserId || t.revokedAt !== null)) return false;
  const current = tokens.filter(t => t.rotatedAt === null);
  return current.length === 1 && current[0].refreshExpiresAt instanceof Date &&
    current[0].refreshExpiresAt > now && typeof current[0].scope === "string" &&
    current[0].scope.split(/\s+/).includes("portal:write");
}

// Only writes the proposed approval record, never the pending change or
// business data. Lock pending first, as in claimWithStoredApproval.
// Grant rotation/revocation uses the same stable oldest-token lock.
// Lock pending -> grant root -> staff directory -> token rows, and re-read
// token metadata in a separate statement after acquiring the root lock.
export async function lockApprovalAuthority(tx, grantId) {
  const root = await tx.$queryRaw`SELECT "id" FROM "McpOAuthToken" WHERE "grantId" = ${grantId} ORDER BY "id" LIMIT 1 FOR UPDATE`;
  if (root.length !== 1) return null;
  const settings = await tx.$queryRaw`SELECT "value" FROM "PortalSetting" WHERE "key" = ${USER_KEY} FOR SHARE`;
  const tokens = await tx.$queryRaw`SELECT "id", "clientId", "grantId", "portalUserId", "scope", "rotatedAt", "revokedAt", "accessExpiresAt", "refreshExpiresAt"
    FROM "McpOAuthToken" WHERE "grantId" = ${grantId} ORDER BY "id" FOR SHARE`;
  const [{ now }] = await tx.$queryRaw`SELECT clock_timestamp() AS now`;
  return settings.length === 1 ? { users: settings[0].value, tokens, now } : null;
}

// Check current grant authority before disclosing any preview details.
// Locks are released before rendering; recording and execution recheck independently.
export async function mayReviewStoredApproval(db, id, authenticatedPortalUserId, expectedDigest) {
  return db.$transaction(async tx => {
    const locked = await tx.$queryRaw`SELECT "id" FROM "McpPendingChange" WHERE "id" = ${id} FOR UPDATE`;
    if (locked.length !== 1) return false;
    const change = await tx.mcpPendingChange.findUnique({ where: { id } });
    if (!change || change.status !== "pending" || change.portalUserId !== authenticatedPortalUserId ||
        await tx.mcpHumanApproval.findUnique({ where: { changeId: id } })) return false;
    const authority = await lockApprovalAuthority(tx, change.grantId);
    if (!authority || !approvalAuthorityMatches(authority.users, authority.tokens, change, authenticatedPortalUserId, authority.now)) return false;
    if (!await storedReplyCellAllowed(tx, authority.users, authenticatedPortalUserId, change)) return false;
    return authority.now >= change.createdAt && authority.now < change.expiresAt &&
      approvalPreviewDigest(change) === expectedDigest;
  }, { maxWait: 10000, timeout: 20000 });
}

export async function recordStoredApproval(db, id, authenticatedPortalUserId, renderedDigest) {
  if (typeof id !== "string" || !id || typeof authenticatedPortalUserId !== "string" ||
      !authenticatedPortalUserId || typeof renderedDigest !== "string" ||
      !/^[a-f0-9]{64}$/.test(renderedDigest)) return false;
  return db.$transaction(async tx => {
    const locked = await tx.$queryRaw`SELECT "id" FROM "McpPendingChange" WHERE "id" = ${id} FOR UPDATE`;
    if (locked.length !== 1) return false;
    const change = await tx.mcpPendingChange.findUnique({ where: { id } });
    if (!change || change.status !== "pending" || change.portalUserId !== authenticatedPortalUserId) return false;
    if (await tx.mcpHumanApproval.findUnique({ where: { changeId: id } })) return false;
    const authority = await lockApprovalAuthority(tx, change.grantId);
    if (!authority || !approvalAuthorityMatches(authority.users, authority.tokens, change, authenticatedPortalUserId, authority.now)) return false;
    if (!await storedReplyCellAllowed(tx, authority.users, authenticatedPortalUserId, change)) return false;
    const { now } = authority;
    let digest;
    try { digest = approvalPreviewDigest(change); } catch { return false; }
    if (digest !== renderedDigest || now < change.createdAt || now >= change.expiresAt) return false;
    const expiresAt = new Date(Math.min(change.expiresAt.getTime(), now.getTime() + MAX_APPROVAL_MS));
    await tx.mcpHumanApproval.create({ data: {
      changeId: id, approverPortalUserId: authenticatedPortalUserId, grantId: change.grantId,
      bindingVersion: 1, digest, approvedAt: now, expiresAt,
    } });
    return true;
  }, { maxWait: 10000, timeout: 20000 });
}
