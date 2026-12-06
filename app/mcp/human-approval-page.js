import { createHmac, randomBytes, timingSafeEqual } from "node:crypto";
import { approvalPreviewDigest } from "./approval-preview-binding.js";
import { firstOrderApprovalFields } from "./first-order-approval-fields.js";

export const COOKIE_NAME = "__Host-ke_mcp_approval";
const TTL = 5 * 60 * 1000;
const isToken = v => typeof v === "string" && /^[A-Za-z0-9_-]{43}$/.test(v);
export const validChangeId = v => typeof v === "string" && /^chg_[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(v);

export function approvalPageConfig(publicUrl, secret) {
  if (typeof secret !== "string" || !/^[A-Za-z0-9_-]{43,128}$/.test(secret)) return null;
  try {
    const u = new URL(publicUrl);
    if (u.protocol !== "https:" || u.username || u.password || u.search || u.hash || u.pathname !== "/") return null;
    return { origin: u.origin, secret };
  } catch { return null; }
}

export function humanRequestAllowed(request, config, post = false) {
  if (!config || request.headers.has("authorization") ||
      request.headers.get("sec-fetch-site") === "cross-site" && post) return false;
  return !post || request.headers.get("origin") === config.origin;
}

const mac = (value, secret) => createHmac("sha256", secret).update("ke-human-approval-v1:" + value).digest("base64url");
export function issuePageChallenge(config, change, now = Date.now()) {
  if (!validChangeId(change.id)) throw new Error("Invalid change");
  const nonce = randomBytes(32).toString("base64url");
  const expires = Math.min(now + TTL, change.expiresAt.getTime());
  if (!Number.isSafeInteger(now) || expires <= now) throw new Error("Expired preview");
  const data = Buffer.from(JSON.stringify({ id: change.id, owner: change.portalUserId,
    digest: approvalPreviewDigest(change), nonce, expires }), "utf8").toString("base64url");
  return { nonce, cookie: data + "." + mac(data, config.secret) };
}

export function verifyPageChallenge(config, cookie, nonce, change, owner, now = Date.now()) {
  if (!config || !isToken(nonce) || typeof cookie !== "string" || cookie.length > 2048 ||
      !Number.isSafeInteger(now) || !validChangeId(change?.id)) return false;
  try {
    const parts = cookie.split(".");
    if (parts.length !== 2 || !/^[A-Za-z0-9_-]+$/.test(parts[0]) || !isToken(parts[1])) return false;
    const expected = mac(parts[0], config.secret);
    if (!timingSafeEqual(Buffer.from(expected), Buffer.from(parts[1]))) return false;
    const p = JSON.parse(Buffer.from(parts[0], "base64url").toString("utf8"));
    return p.id === change.id && p.owner === owner && owner === change.portalUserId &&
      p.nonce === nonce && p.digest === approvalPreviewDigest(change) &&
      Number.isSafeInteger(p.expires) && p.expires > now && p.expires <= change.expiresAt.getTime() &&
      p.expires <= now + TTL;
  } catch { return false; }
}

export function readChallengeCookie(header) {
  const matches = String(header || "").split(";").map(x => x.trim()).filter(x => x.startsWith(COOKIE_NAME + "="));
  return matches.length === 1 ? matches[0].slice(COOKIE_NAME.length + 1) : null;
}
export const challengeCookie = (value, age = 300) =>
  COOKIE_NAME + "=" + value + "; Path=/; Secure; HttpOnly; SameSite=Strict; Max-Age=" + age;

export const escapeApprovalHtml = value => String(value).replace(/[&<>"']/g, c =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

// Only the exact currently supported write kind is rendered. Reject extra
// payload fields instead of silently presenting an incomplete approval.
const exactKeys = (obj, keys) => obj && typeof obj === "object" && !Array.isArray(obj) &&
  Object.keys(obj).sort().join("|") === keys.slice().sort().join("|");
const visible = (v, max) => typeof v === "string" && v.length <= max &&
  !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f\u202a-\u202e\u2066-\u2069]/u.test(v);
export function fabricApprovalFields(change) {
  if (change?.kind !== "fabric_staff_message" || change.status !== "pending") return null;
  const p = change.payload;
  if (!exactKeys(p, ["expected", "message", "recipients"])) return null;
  const e = p.expected;
  if (!exactKeys(e, ["entityKey", "sheetId", "name", "fabricType", "note"]) ||
      !exactKeys(change.before, ["entityKey", "sheetId", "name", "fabricType", "note"]) ||
      Object.keys(e).some(k => e[k] !== change.before[k]) || e.note !== "" ||
      !["entityKey", "sheetId", "name"].every(k => visible(e[k], 200) && e[k].trim()) ||
      !visible(e.fabricType, 100) || !visible(p.message, 1500) || !p.message.trim() ||
      !Array.isArray(p.recipients) || !p.recipients.length || p.recipients.length > 20 ||
      !p.recipients.every(r => exactKeys(r, ["id", "name"]) &&
        visible(r.id, 200) && r.id.trim() && visible(r.name, 200) && r.name.trim()) ||
      new Set(p.recipients.map(r => r.id)).size !== p.recipients.length) return null;
  return p;
}

// Exact reply payload and complete parent identity, with no hidden fields.
export function replyApprovalFields(change) {
  if (change?.kind !== "staff_reply" || change.status !== "pending") return null;
  const p = change.payload, parent = change.before;
  const positive = v => Number.isSafeInteger(v) && v > 0;
  const optionalText = (v,max) => v === null || visible(v,max);
  const iso = v => typeof v === "string" && Number.isFinite(Date.parse(v)) && new Date(v).toISOString() === v;
  if (!exactKeys(p,["parentMessageId","body","recipients"]) || !positive(p.parentMessageId) ||
      !visible(p.body,2000) || !p.body.trim() || p.body !== p.body.trim() ||
      !exactKeys(parent,["id","entityType","orderId","entityKey","field","parentMessageId","productTitle",
        "body","fromName","userId","userName","createdAt","editedAt"]) || parent.id !== p.parentMessageId ||
      !Number.isSafeInteger(parent.orderId) || parent.orderId < 0 ||
      !["entityType","field","userId","userName"].every(k => visible(parent[k],200) && parent[k].trim()) ||
      !optionalText(parent.entityKey,200) || !optionalText(parent.productTitle,1000) ||
      !optionalText(parent.fromName,200) || !visible(parent.body,20000) ||
      !(parent.parentMessageId === null || positive(parent.parentMessageId)) ||
      !iso(parent.createdAt) || !(parent.editedAt === null || iso(parent.editedAt)) ||
      !Array.isArray(p.recipients) || !p.recipients.length || p.recipients.length > 100 ||
      !p.recipients.every(r => exactKeys(r,["id","name"]) && visible(r.id,200) && r.id.trim() &&
        visible(r.name,200) && r.name.trim()) || new Set(p.recipients.map(r=>r.id)).size !== p.recipients.length) return null;
  return {parent, ...p};
}

export async function boundedApprovalForm(request) {
  if (!/^application\/x-www-form-urlencoded(?:;.*)?$/i.test(request.headers.get("content-type") || "") ||
      !request.body) return null;
  const reader = request.body.getReader();
  const chunks = [];
  let size = 0;
  try {
    while (true) {
      const {done, value} = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > 16384) { await reader.cancel(); return null; }
      chunks.push(Buffer.from(value));
    }
    const form = new URLSearchParams(new TextDecoder("utf-8", {fatal:true}).decode(Buffer.concat(chunks)));
    const keys = [...form.keys()];
    if (new Set(keys).size !== keys.length ||
        keys.some(k => !["decision", "username", "password", "nonce"].includes(k))) return null;
    return form;
  } catch { return null; }
}

// Render only the exact validated snapshot. Authority and consent are checked by
// the route independently; rendering does not grant access or send a message.
export function firstOrderApprovalPresentation(change) {
  const p = firstOrderApprovalFields(change);
  if (!p) return null;
  const e = p.expected;
  const visibility = e.field === "factory_notes" ? "Factory notes (visible to factory)" : "Notes (internal)";
  const details = "<h1>Approve a new production order message?</h1><dl><dt>Product</dt><dd>"+escapeApprovalHtml(e.productTitle)+
    "</dd><dt>Product ID</dt><dd>"+escapeApprovalHtml(e.productId)+
    "</dd><dt>Supplier</dt><dd>"+escapeApprovalHtml(e.supplier)+
    "</dd><dt>Order ID</dt><dd>"+escapeApprovalHtml(e.id)+
    "</dd><dt>Target field</dt><dd>"+escapeApprovalHtml(e.field)+" — "+escapeApprovalHtml(visibility)+
    "</dd><dt>Existing note</dt><dd>"+(e.note === null ? "Empty (null)" : "Empty string")+
    "</dd></dl><p>Exact requested message:</p><pre>"+escapeApprovalHtml(p.message)+
    "</pre><p>Exact new note and notification text:</p><pre>"+escapeApprovalHtml(p.postedText)+"</pre>";
  return {details, recipients:p.recipients};
}
