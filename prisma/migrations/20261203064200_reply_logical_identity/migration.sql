-- Additive only: do not infer groups or rewrite historical messages.
ALTER TABLE "PortalMessage" ADD COLUMN "logicalMessageId" TEXT;
