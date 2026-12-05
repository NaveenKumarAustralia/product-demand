import { claimStoredApprovalInTransaction } from "./human-approval-claim.js";
import { firstOrderApprovalFields } from "./first-order-approval-fields.js";
import { planFirstOrderStaffMessage } from "./first-order-staff-message.js";
const KIND = "first_order_staff_message";
const STAFF_KEY = "supplier-portal-users-v1";
const NOTE_ID = "__note__";

// Review only: no runtime caller. Requires an authenticated principal and
// separately recorded consent. Approval disclosure and browser-writer
// coordination remain release blockers. No side effects outside this tx.
export async function executeApprovedFirstOrderMessage(db, id, principal, taggedUsers) {
  return db.$transaction(async tx => {
    if (!await claimStoredApprovalInTransaction(tx, id, principal, KIND)) return null;
    const change = await tx.mcpPendingChange.findUniqueOrThrow({where:{id}});
    if (change.status !== "executing" || change.kind !== KIND) throw new Error("Invalid claimed change");
    // The claim bound the unchanged payload to stored human consent.
    const p = firstOrderApprovalFields({...change,status:"pending"});
    if (!p || p.recipients.some(r=>r.id===NOTE_ID) || principal.portalUserId===NOTE_ID)
      throw new Error("Invalid approved message");
    const locked = await tx.$queryRaw`SELECT "id" FROM "SupplierOrder" WHERE "id" = ${p.expected.id} FOR UPDATE`;
    if (locked.length !== 1) throw new Error("Order unavailable");
    const order = await tx.supplierOrder.findUnique({where:{id:p.expected.id},select:{
      id:true,supplier:true,productId:true,productTitle:true,notes:true,factoryNotes:true
    }});
    const staff = await tx.portalSetting.findUnique({where:{key:STAFF_KEY},select:{value:true}});
    const anchor = {entityType:"supplier_order",orderId:p.expected.id,entityKey:null,field:p.expected.field};
    const conversationCount = await tx.portalMessage.count({where:anchor});
    const plan = planFirstOrderStaffMessage({
      order,expected:p.expected,field:p.expected.field,actorId:principal.portalUserId,
      rawUsers:staff?.value,recipients:p.recipients,message:p.message,conversationCount,taggedUsers
    });
    if (plan.after !== p.postedText) throw new Error("Approved message changed");
    const saved = await tx.supplierOrder.updateMany({
      where:{id:order.id,supplier:order.supplier,productId:order.productId,
        productTitle:order.productTitle,[plan.column]:plan.before},
      data:{[plan.column]:plan.after}
    });
    if (saved.count !== 1) throw new Error("Order changed during save");
    // Preserve browser drawer's canonical read note separately from unread
    // per-recipient bell copies. Retain existing top-level grouping semantics.
    const now = new Date();
    const records = [{...plan.anchor,userId:NOTE_ID,userName:"ChatGPT",fromName:"ChatGPT",
      productTitle:order.productTitle,body:plan.after,parentMessageId:null,readAt:now,createdAt:now},
      ...plan.notifications.map(n=>({...n,readAt:null,createdAt:now}))];
    const created = await tx.portalMessage.createMany({data:records});
    if (created.count !== records.length) throw new Error("Incomplete note or notifications");
    await tx.activityLog.create({data:{
      userName:"ChatGPT",action:"Updated",entity:"Restock Order",entityId:String(order.id),
      entityName:order.productTitle,field:plan.column==="factoryNotes"?"Factory notes":"Notes",toValue:plan.after
    }});
    const result = {entityId:String(order.id),after:{body:plan.after,field:p.expected.field,notified:p.recipients}};
    const finished = await tx.mcpPendingChange.updateMany({
      where:{id,status:"executing",grantId:principal.grantId,portalUserId:principal.portalUserId},
      data:{status:"done",executedAt:now,result}
    });
    if (finished.count !== 1) throw new Error("Message outcome persistence lost");
    await tx.mcpAuditLog.create({data:{
      grantId:principal.grantId,clientId:principal.clientId,portalUserId:principal.portalUserId,
      actorName:`ChatGPT (approved by ${principal.portalUserName || principal.portalUserId})`,
      tool:"confirm_change",kind:KIND,changeId:id,entityType:"supplier_order",
      entityId:result.entityId,outcome:"applied",input:p,before:change.before,after:result.after
    }});
    return result;
  },{isolationLevel:"Serializable",maxWait:10000,timeout:20000});
}
