import { createHash } from "node:crypto";

// Prototype only: not wired into confirm_change. A digest is not human consent.
// Only use with authoritative persisted JSON, never a caller-supplied preview.
function canonical(value) {
  if (value === null || typeof value === "string" || typeof value === "boolean") return JSON.stringify(value);
  if (typeof value === "number" && Number.isFinite(value)) return JSON.stringify(value);
  if (Array.isArray(value)) {
    if (Object.keys(value).length !== value.length) throw new TypeError("Invalid JSON array");
    return "[" + Array.from(value, canonical).join(",") + "]";
  }
  if (typeof value === "object" && (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)) {
    return "{" + Object.keys(value).sort().map(key => JSON.stringify(key) + ":" + canonical(value[key])).join(",") + "}";
  }
  throw new TypeError("Invalid JSON value");
}

function requiredText(value) {
  if (typeof value !== "string" || !value.trim()) throw new TypeError("Missing preview identity");
  return value;
}

function iso(value) {
  if (!(value instanceof Date) || !Number.isFinite(value.getTime())) throw new TypeError("Invalid persisted timestamp");
  return value.toISOString();
}

export function approvalPreviewDigest(change) {
  const binding = {
    domain: "karma-east:production-portal:human-approval:v1",
    id: requiredText(change.id),
    grantId: requiredText(change.grantId),
    portalUserId: requiredText(change.portalUserId),
    kind: requiredText(change.kind),
    summary: requiredText(change.summary),
    payload: change.payload,
    before: change.before,
    createdAt: iso(change.createdAt),
    expiresAt: iso(change.expiresAt),
  };
  if (change.expiresAt <= change.createdAt) throw new TypeError("Invalid preview lifetime");
  return createHash("sha256").update(canonical(binding), "utf8").digest("hex");
}
