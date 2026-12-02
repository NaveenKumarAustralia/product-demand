-- Additive only: no existing business tables or records are modified.
CREATE TABLE "PortalLoginSession" (
    "tokenDigest" TEXT NOT NULL,
    "userId" TEXT NOT NULL,
    "expiresAt" TIMESTAMP(3) NOT NULL,
    "createdAt" TIMESTAMP(3) NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT "PortalLoginSession_pkey" PRIMARY KEY ("tokenDigest")
);
CREATE INDEX "PortalLoginSession_userId_idx" ON "PortalLoginSession"("userId");
CREATE INDEX "PortalLoginSession_expiresAt_idx" ON "PortalLoginSession"("expiresAt");
