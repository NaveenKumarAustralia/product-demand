import { isDeepStrictEqual } from "node:util";
import { planOrderAmendment } from "./order-amendment-plan.js";
import { claimStoredApprovalInTransaction } from "./human-approval-claim.js";

// Review-only prototype. No runtime preview, approval page or confirm caller.
// The shop argument must be obtained from trusted server configuration.
async function loadPlan(tx,shop,orderId,changes,lock=false) {
  if (typeof shop!=="string" || !shop.trim() || !Number.isSafeInteger(orderId) || orderId<1)
    throw new Error("Invalid order or shop");
  if (lock) {
    const rows=await tx.$queryRaw`SELECT "id" FROM "SupplierOrder" WHERE "id"=${orderId} AND "shop"=${shop} FOR UPDATE`;
    if(rows.length!==1) throw new Error("Order not found in authorized shop");
    await tx.$queryRaw`SELECT "id" FROM "OrderLine" WHERE "orderId"=${orderId} ORDER BY "id" FOR UPDATE`;
  }
  const order=await tx.supplierOrder.findUnique({where:{id:orderId},include:{lines:{orderBy:{id:"asc"}}}});
  if(!order || order.shop!==shop) throw new Error("Order not found in authorized shop");
  const cut=await tx.productionCutRecord.findUnique({where:{supplierOrderId:orderId}});
  return planOrderAmendment(order,cut,changes);
}

export async function previewApprovedOrderAmendment(db,shop,orderId,changes) {
  return db.$transaction(tx=>loadPlan(tx,shop,orderId,changes),{isolationLevel:"Serializable"});
}

export async function executeApprovedOrderAmendment(db,id,principal,shop) {
  return db.$transaction(async tx=>{
    if(!await claimStoredApprovalInTransaction(tx,id,principal,"amend_quantities")) return null;
    const change=await tx.mcpPendingChange.findUniqueOrThrow({where:{id}});
    const p=change.payload;
    if(!p || Object.keys(p).sort().join("|")!=="changes|orderId|totalAfter|updates")
      throw new Error("Unsupported order amendment preview");
    const plan=await loadPlan(tx,shop,p.orderId,p.changes,true);
    if(!isDeepStrictEqual(plan.before,change.before) ||
       !isDeepStrictEqual(plan.updates,p.updates) || plan.totalAfter!==p.totalAfter)
      throw new Error("Order changed since preview");
    for(const u of plan.updates) {
      const result=await tx.orderLine.updateMany({
        where:{id:u.lineId,orderId:p.orderId,variantId:u.variantId,qtyOrdered:u.before,qtyReceived:0},
        data:{qtyOrdered:u.after}
      });
      if(result.count!==1) throw new Error("Order line changed; amendment rolled back");
    }
    const updated=await tx.supplierOrder.updateMany({
      where:{id:p.orderId,shop,status:"open",supplierStatus:"on_order",totalQty:plan.before.totalQty,
        packingListId:null,productionDate:null,fabricConsumed:false},
      data:{totalQty:plan.totalAfter}
    });
    if(updated.count!==1) throw new Error("Order changed; amendment rolled back");
    const after=JSON.parse(JSON.stringify(await tx.supplierOrder.findUniqueOrThrow({
      where:{id:p.orderId},include:{lines:{orderBy:{id:"asc"}}}
    })));
    const expected={...plan.before,totalQty:plan.totalAfter,updatedAt:after.updatedAt,
      lines:plan.before.lines.map(l=>({...l,qtyOrdered:plan.updates.find(u=>u.lineId===l.id)?.after??l.qtyOrdered}))};
    if(!isDeepStrictEqual(after,expected) || await tx.productionCutRecord.findUnique({where:{supplierOrderId:p.orderId}}))
      throw new Error("Unexpected order or cut change; amendment rolled back");
    // Match normal portal activity history, but make it part of the same
    // transaction as the amendment, approval and connector audit.
    const actorName=`ChatGPT (approved by ${principal.portalUserName || principal.portalUserId})`;
    for (const u of plan.updates) {
      const size=u.size.trim().toUpperCase().replace(/\s*[-/]\s*/g,"/");
      await tx.activityLog.create({data:{
        userName:actorName,action:"Updated",entity:"Restock Order",
        entityId:String(p.orderId),entityName:after.productTitle,
        field:`Qty (${size})`,toValue:String(u.after)
      }});
    }
    const result={entityId:String(p.orderId),after};
    const finished=await tx.mcpPendingChange.updateMany({
      where:{id,status:"executing",grantId:principal.grantId,portalUserId:principal.portalUserId},
      data:{status:"done",executedAt:new Date(),result}
    });
    if(finished.count!==1) throw new Error("Order amendment outcome persistence lost");
    await tx.mcpAuditLog.create({data:{
      grantId:principal.grantId,clientId:principal.clientId,portalUserId:principal.portalUserId,
      actorName,
      tool:"confirm_change",kind:"amend_quantities",changeId:id,entityType:"supplier_order",
      entityId:result.entityId,outcome:"applied",input:p,before:change.before,after
    }});
    return result;
  },{isolationLevel:"Serializable",maxWait:10000,timeout:20000});
}
