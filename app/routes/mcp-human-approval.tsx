import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { portalUserDirectory } from "../mcp/oauth-store.server";
import { rateLimited, clientIp } from "../mcp/http.server";
import { mayReviewStoredApproval, recordStoredApproval } from "../mcp/human-approval-record.js";
import { approvalPreviewDigest } from "../mcp/approval-preview-binding.js";
import { previewNewFabricStaffMessage } from "../mcp/fabric-staff-message-store.js";
import { previewAuthorizedReply } from "../mcp/staff-reply-store.js";
import { isDeepStrictEqual } from "node:util";
import { normalizePortalMessageUsers, taggedUsersFromText } from "../portal-messages.server";
import { approvalPageConfig, humanRequestAllowed, validChangeId, issuePageChallenge,
  verifyPageChallenge, readChallengeCookie, challengeCookie, escapeApprovalHtml as esc,
  fabricApprovalFields, replyApprovalFields, firstOrderApprovalPresentation, boundedApprovalForm } from "../mcp/human-approval-page.js";

// Review branch only. Disabled unless a dedicated secret and fixed HTTPS
// origin are explicitly configured. Never accepts MCP bearer authentication.
// Records consent only; does not send a message or call confirm_change.
const config = () => approvalPageConfig(process.env.MCP_PUBLIC_URL, process.env.MCP_HUMAN_APPROVAL_SECRET);
const headers = {
  "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store",
  "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'",
  "X-Frame-Options": "DENY", "X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer",
};
function page(body: string, status = 200, cookie = challengeCookie("", 0)) {
  return new Response('<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Production Portal approval</title><style>body{font:16px system-ui,sans-serif;max-width:650px;margin:30px auto;padding:16px}label{display:block;margin:12px 0}input{display:block;padding:8px}pre{white-space:pre-wrap;overflow-wrap:anywhere;border:1px solid #ccc;padding:12px}button{padding:10px;margin:8px 8px 8px 0}dt{font-weight:bold}dd{overflow-wrap:anywhere;margin:0 0 8px}</style></head><body><main>' + body + "</main></body></html>",
    {status,headers:{...headers,"Set-Cookie":cookie}});
}
const denied = (status = 403) => page("<h1>Approval unavailable</h1><p>No approval was recorded. Sign in again or request a fresh preview.</p>", status);
const credentials = '<label>Portal username<input name="username" autocomplete="username" maxlength="200" required></label><label>Password<input name="password" type="password" autocomplete="current-password" maxlength="512" required></label>';
const login = () => page('<h1>Review a Production Portal change</h1><p>Sign in as the admin who owns this connection. No change details are shown before sign-in.</p><form method="post">' + credentials + '<button name="decision" value="review">Review change</button></form>');

export const loader = async ({request}: LoaderFunctionArgs) => {
  const c = config();
  if (!humanRequestAllowed(request,c) || !validChangeId(new URL(request.url).searchParams.get("change_id"))) return denied(c ? 403 : 404);
  return login();
};

export const action = async ({request}: ActionFunctionArgs) => {
  const c = config();
  const id = new URL(request.url).searchParams.get("change_id");
  if (!c || request.method !== "POST" || !humanRequestAllowed(request,c,true) || !validChangeId(id)) return denied(c ? 403 : 404);
  const form = await boundedApprovalForm(request);
  if (!form || !id) return denied(400);
  const decision = form.get("decision");
  if (decision === "cancel") return page("<h1>Review cancelled</h1><p>No approval was recorded by this request.</p>");
  if (decision !== "review" && decision !== "approve") return denied(400);
  if (rateLimited("human-approval:global",60,15*60*1000) ||
      rateLimited("human-approval:ip:"+clientIp(request),10,15*60*1000)) return denied(429);
  const username = form.get("username") || "", password = form.get("password") || "";
  if (!username.trim() || username.length > 200 || !password || password.length > 512) return denied(400);
  try {
    const user = await portalUserDirectory.verifyLogin(username,password);
    if (!user?.isAdmin || !user.active) return denied();
    const change = await prisma.mcpPendingChange.findUnique({where:{id}});
    if (!change || change.portalUserId !== user.id || change.expiresAt.getTime() <= Date.now() ||
        await prisma.mcpHumanApproval.findUnique({where:{changeId:id},select:{changeId:true}})) return denied();
    if (!await mayReviewStoredApproval(prisma,id,user.id,approvalPreviewDigest(change))) return denied();
    const fields = fabricApprovalFields(change);
    const reply = replyApprovalFields(change);
    const first = firstOrderApprovalPresentation(change);
    if (!fields && !reply && !first) return denied();
    if (decision === "approve" && !verifyPageChallenge(c,readChallengeCookie(request.headers.get("cookie")),
      form.get("nonce"),change,user.id)) return denied();
    // Recompute exact text and target using the same read-only validations as
    // the actual executor; stale rows or recipient changes cannot be approved.
    let details: string;
    if (fields) {
      const preview = await previewNewFabricStaffMessage(prisma,fields.expected,fields.message,fields.recipients,
        normalizePortalMessageUsers,taggedUsersFromText);
      const e = fields.expected;
      details = "<h1>Approve a new fabric message?</h1><dl><dt>Fabric</dt><dd>"+esc(e.name)+
        "</dd><dt>Fabric type</dt><dd>"+esc(e.fabricType || "(none)")+
        "</dd><dt>Sheet ID</dt><dd>"+esc(e.sheetId)+"</dd><dt>Exact row ID</dt><dd>"+esc(e.entityKey)+
        "</dd><dt>Existing note</dt><dd>Empty</dd></dl><p>Exact new note and notification text:</p><pre>"+esc(preview.body)+"</pre>";
    } else if (reply) {
      const plan = await previewAuthorizedReply(prisma,reply.parentMessageId,reply.body,normalizePortalMessageUsers,taggedUsersFromText,user.id);
      if (!isDeepStrictEqual(plan.parent,reply.parent) || !isDeepStrictEqual(plan.recipients,reply.recipients)) return denied();
      // Render every bound parent field, including nullable values and exact body.
      details = "<h1>Approve a staff conversation reply?</h1><p>Exact original message and target:</p><pre>"+
        esc(JSON.stringify(reply.parent,null,2))+"</pre><p>Exact reply text:</p><pre>"+esc(reply.body)+"</pre>";
    } else if (first) {
      // mayReviewStoredApproval checks current order identity, note, all existing
      // messages, current grant and recipient access. recordStoredApproval repeats
      // those checks under its own transaction before saving the exact digest.
      details = first.details;
    } else return denied();
    if (decision === "approve") {
      const recorded = await recordStoredApproval(prisma,id,user.id,approvalPreviewDigest(change));
      return recorded ? page("<h1>Approval recorded</h1><p>No message has been sent by this page. This approval expires within five minutes. Execution must use the separately verified confirmation path.</p>") : denied();
    }
    const challenge = issuePageChallenge(c,change);
    const recipients = fields ? fields.recipients : reply ? reply.recipients : first!.recipients;
    return page(details+"<dl><dt>Change ID</dt><dd>"+esc(id)+
      "</dd><dt>Recipients (name and ID)</dt><dd>"+recipients.map((r:{name:string;id:string})=>esc(r.name)+" ("+esc(r.id)+")").join("; ")+
      "</dd><dt>Expires</dt><dd>"+esc(change.expiresAt.toISOString())+
      '</dd></dl><p>Re-enter your admin credentials to record approval for this exact message. No other action is authorized.</p><form method="post"><input type="hidden" name="nonce" value="'+esc(challenge.nonce)+'">'+credentials+
      '<button name="decision" value="approve">Approve this message</button><button name="decision" value="cancel" formnovalidate>Cancel</button></form>',200,challengeCookie(challenge.cookie));
  } catch {
    // Never log credentials, challenge, message or raw database errors here.
    return denied();
  }
};
