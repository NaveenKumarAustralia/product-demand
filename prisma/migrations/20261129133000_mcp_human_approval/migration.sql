-- Additive development-only schema. No existing records modified.
CREATE TABLE "McpHumanApproval" (
  "changeId" TEXT NOT NULL,
  "approverPortalUserId" TEXT NOT NULL,
  "grantId" TEXT NOT NULL,
  "bindingVersion" INTEGER NOT NULL DEFAULT 1,
  "digest" TEXT NOT NULL,
  "approvedAt" TIMESTAMP(3) NOT NULL,
  "expiresAt" TIMESTAMP(3) NOT NULL,
  "consumedAt" TIMESTAMP(3),
  "revokedAt" TIMESTAMP(3),
  CONSTRAINT "McpHumanApproval_pkey" PRIMARY KEY ("changeId"),
  CONSTRAINT "McpHumanApproval_changeId_fkey" FOREIGN KEY ("changeId") REFERENCES "McpPendingChange"("id") ON DELETE RESTRICT ON UPDATE RESTRICT
);
