// Review-only prototype. The live OAuthStore does not call these helpers.
// All future grant rotation/revocation callers must use the same stable root
// lock; do not delete historical token rows or reuse a grant ID.
// No access/refresh token plaintext is passed here.
export function scopeIsSubset(requested, existing) {
  if (typeof requested !== "string" || typeof existing !== "string") return false;
  const a = requested.trim().split(/\s+/), b = existing.trim().split(/\s+/);
  return a.includes("portal:read") && a.every(s => ["portal:read", "portal:write"].includes(s) && b.includes(s));
}

async function lockGrant(tx, grantId) {
  const roots = await tx.$queryRaw`SELECT "id" FROM "McpOAuthToken"
    WHERE "grantId" = ${grantId} ORDER BY "id" LIMIT 1 FOR UPDATE`;
  return roots.length === 1;
}
const options = { maxWait: 10000, timeout: 20000 };

// Caller must already authenticate the refresh token, client and active admin.
// Rotation plus replacement insert are atomic. A replay revokes the full
// grant inside this same transaction; return a status rather than throwing
// inside the transaction, so that revocation is committed.
export async function rotateGrantToken(db, grantId, oldId, replacement) {
  if (typeof grantId !== "string" || !grantId || !Number.isSafeInteger(oldId) || oldId < 1 ||
      !replacement || typeof replacement.clientId !== "string" || typeof replacement.portalUserId !== "string" ||
      typeof replacement.accessTokenHash !== "string" || !/^[a-f0-9]{64}$/.test(replacement.accessTokenHash) ||
      typeof replacement.refreshTokenHash !== "string" || !/^[a-f0-9]{64}$/.test(replacement.refreshTokenHash) ||
      replacement.accessTokenHash === replacement.refreshTokenHash) return "denied";
  return db.$transaction(async tx => {
    if (!await lockGrant(tx, grantId)) return "denied";
    const rows = await tx.mcpOAuthToken.findMany({ where: { grantId }, select: {
      id: true, clientId: true, portalUserId: true, scope: true,
      rotatedAt: true, revokedAt: true, refreshExpiresAt: true,
    } });
    const old = rows.find(r => r.id === oldId);
    if (!old || rows.some(r => r.revokedAt !== null || r.clientId !== old.clientId || r.portalUserId !== old.portalUserId) ||
        old.clientId !== replacement.clientId || old.portalUserId !== replacement.portalUserId) return "denied";
    const [{ now }] = await tx.$queryRaw`SELECT clock_timestamp() AS now`;
    if (old.rotatedAt !== null) {
      await tx.mcpOAuthToken.updateMany({ where: { grantId, revokedAt: null }, data: { revokedAt: now } });
      return "replayed";
    }
    if (rows.filter(r => r.rotatedAt === null).length !== 1 || old.refreshExpiresAt <= now ||
        !scopeIsSubset(replacement.scope, old.scope) ||
        !(replacement.accessExpiresAt instanceof Date) || !(replacement.refreshExpiresAt instanceof Date) ||
        !Number.isFinite(replacement.accessExpiresAt.getTime()) || !Number.isFinite(replacement.refreshExpiresAt.getTime()) ||
        replacement.accessExpiresAt <= now || replacement.refreshExpiresAt < replacement.accessExpiresAt) return "denied";
    const changed = await tx.mcpOAuthToken.updateMany({ where: { id: oldId, grantId, rotatedAt: null, revokedAt: null }, data: { rotatedAt: now } });
    if (changed.count !== 1) throw new Error("Grant rotation lost; transaction rolled back");
    await tx.mcpOAuthToken.create({ data: {
      grantId, clientId: replacement.clientId, portalUserId: replacement.portalUserId, scope: replacement.scope,
      accessTokenHash: replacement.accessTokenHash, refreshTokenHash: replacement.refreshTokenHash,
      accessExpiresAt: replacement.accessExpiresAt, refreshExpiresAt: replacement.refreshExpiresAt,
    } });
    return "rotated";
  }, options);
}

export async function revokeGrantTokens(db, grantId) {
  if (typeof grantId !== "string" || !grantId) return false;
  return db.$transaction(async tx => {
    if (!await lockGrant(tx, grantId)) return false;
    const [{ now }] = await tx.$queryRaw`SELECT clock_timestamp() AS now`;
    await tx.mcpOAuthToken.updateMany({ where: { grantId, revokedAt: null }, data: { revokedAt: now } });
    return true;
  }, options);
}
