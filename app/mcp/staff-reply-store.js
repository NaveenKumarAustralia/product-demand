import { randomUUID } from "node:crypto";
import { isDeepStrictEqual } from "node:util";
import { resolveHistoricalReplyAuthor, isActiveReplyRecipient } from "./reply-recipient-safety.js";
import { claimStoredApprovalInTransaction } from "./human-approval-claim.js";
import { staffReplyCellAllowed } from "./human-approval-record.js";

const STAFF_KEY = "supplier-portal-users-v1";
const SENDER = "mcp-chatgpt";

// Shared recipient resolution for the existing portal and future MCP executor.
// All reads use the supplied client, never an implicit global database.
export async function resolveReplyRecipientsOn(db, {parentMessageId, fromUserId, body}, normalizeUsers, taggedUsers) {
  const parent = await db.portalMessage.findUnique({where:{id:parentMessageId}});
  if (!parent) return null;
  const setting = await db.portalSetting.findUnique({where:{key:STAFF_KEY},select:{value:true}});
  const users = normalizeUsers(setting?.value);
  const explicitlyTagged = taggedUsers(body,users);
  const threadKey = {entityType:parent.entityType,orderId:parent.orderId,entityKey:parent.entityKey,field:parent.field};
  const allInThread = await db.portalMessage.findMany({where:threadKey,select:{userId:true,fromName:true}});
  const participantUserIds = new Set(allInThread.map(m=>m.userId));
  const allFromNames = new Set(allInThread.filter(m=>m.fromName).map(m=>m.fromName.toLowerCase()));
  if (parent.fromName) allFromNames.add(parent.fromName.toLowerCase());
  const recipientsByUserId = new Map();
  for (const u of explicitlyTagged) recipientsByUserId.set(u.id,u);
  for (const name of allFromNames) {
    const user = resolveHistoricalReplyAuthor(users,name);
    if (user) recipientsByUserId.set(user.id,user);
  }
  for (const id of participantUserIds) {
    const user = users.find(u=>u.id===id);
    if (user && isActiveReplyRecipient(user)) recipientsByUserId.set(id,user);
  }
  recipientsByUserId.delete(fromUserId);
  return {parent,recipientsByUserId};
}

function snapshotParent(p) {
  return {id:p.id,entityType:p.entityType,orderId:p.orderId,entityKey:p.entityKey,
    field:p.field,parentMessageId:p.parentMessageId,productTitle:p.productTitle,
    body:p.body,fromName:p.fromName,userId:p.userId,userName:p.userName,
    createdAt:p.createdAt.toISOString(),editedAt:p.editedAt?.toISOString() ?? null};
}
async function planReply(tx,parentMessageId,body,normalizeUsers,taggedUsers) {
  if (!Number.isSafeInteger(parentMessageId) || parentMessageId<1 ||
      typeof body!=="string" || !body.trim() || body!==body.trim() || body.length>2000) throw new Error("Invalid reply");
  const resolved = await resolveReplyRecipientsOn(tx,{parentMessageId,fromUserId:SENDER,body},normalizeUsers,taggedUsers);
  if (!resolved) throw new Error("Parent message no longer exists");
  const recipients = [...resolved.recipientsByUserId.values()].map(({id,name})=>({id,name})).sort((a,b)=>a.id<b.id?-1:a.id>b.id?1:0);
  if (!recipients.length || recipients.length>100 || recipients.some(r=>typeof r.id!=="string" || !r.id.trim() || typeof r.name!=="string" || !r.name.trim())) throw new Error("Invalid reply recipients");
  return {parent:snapshotParent(resolved.parent),recipients,body};
}

export async function previewApprovedReply(db,parentMessageId,body,normalizeUsers,taggedUsers) {
  return db.$transaction(tx=>planReply(tx,parentMessageId,body,normalizeUsers,taggedUsers),{isolationLevel:"Serializable"});
}

// Runtime preview callers must use this authorization wrapper. Keep the
// planner above for isolated tests. The role and parent are read in the same
// transaction as the full reply plan; denied accounts never see thread details.
export async function previewAuthorizedReply(db,parentMessageId,body,normalizeUsers,taggedUsers,portalUserId) {
  return db.$transaction(async tx => {
    const setting = await tx.portalSetting.findUnique({where:{key:STAFF_KEY},select:{value:true}});
    const parent = await tx.portalMessage.findUnique({where:{id:parentMessageId},select:{id:true,entityType:true,orderId:true,entityKey:true,field:true}});
    if (!parent || !await staffReplyCellAllowed(tx,setting?.value,portalUserId,parent)) {
      throw new Error("Staff reply unavailable for the current account or message");
    }
    return planReply(tx,parentMessageId,body,normalizeUsers,taggedUsers);
  },{isolationLevel:"Serializable"});
}

// Approved executor; current role is also checked under the authority locks.
// Full parent identity and exact recipient names/IDs must match the stored
// independently approved preview. Never accepts the old reply payload shape.
export async function executeApprovedReply(db,id,principal,normalizeUsers,taggedUsers) {
  return db.$transaction(async tx=>{
    if (!await claimStoredApprovalInTransaction(tx,id,principal,"staff_reply")) return null;
    const change = await tx.mcpPendingChange.findUniqueOrThrow({where:{id}});
    const p=change.payload;
    if (!p || Object.keys(p).sort().join("|")!=="body|parentMessageId|recipients") throw new Error("Unsupported reply preview");
    // Lock the actual parent so concurrent edits/deletes cannot occur during
    // execution. Serializable transaction also covers the participant scan.
    const locked=await tx.$queryRaw`SELECT "id" FROM "PortalMessage" WHERE "id" = ${p.parentMessageId} FOR SHARE`;
    if(locked.length!==1) throw new Error("Parent message no longer exists");
    const plan=await planReply(tx,p.parentMessageId,p.body,normalizeUsers,taggedUsers);
    if(!isDeepStrictEqual(plan.parent,change.before) || !isDeepStrictEqual(plan.recipients,p.recipients)) throw new Error("Reply context or recipients changed since preview");
    const parent=plan.parent;
    const createdAt=new Date();
    const logicalMessageId=randomUUID();
    const replyIds=[];
    for(const r of plan.recipients){
      const row=await tx.portalMessage.create({data:{
        userId:r.id,userName:r.name,orderId:parent.orderId,field:parent.field,
        entityType:parent.entityType,entityKey:parent.entityKey,parentMessageId:parent.id,
        fromName:"ChatGPT",productTitle:parent.productTitle,body:plan.body,createdAt,logicalMessageId
      },select:{id:true}});
      replyIds.push(row.id);
    }
    const result={entityId:String(parent.id),after:{body:plan.body,reply_ids:replyIds,notified:plan.recipients}};
    const finished=await tx.mcpPendingChange.updateMany({
      where:{id,status:"executing",grantId:principal.grantId,portalUserId:principal.portalUserId},
      data:{status:"done",executedAt:new Date(),result}
    });
    if(finished.count!==1) throw new Error("Reply outcome persistence lost");
    await tx.mcpAuditLog.create({data:{
      grantId:principal.grantId,clientId:principal.clientId,portalUserId:principal.portalUserId,
      actorName:`ChatGPT (approved by ${principal.portalUserName || principal.portalUserId})`,
      tool:"confirm_change",kind:"staff_reply",changeId:id,entityType:"portal_message",
      entityId:result.entityId,outcome:"applied",input:p,before:change.before,after:result.after
    }});
    return result;
  },{isolationLevel:"Serializable",maxWait:10000,timeout:20000});
}
