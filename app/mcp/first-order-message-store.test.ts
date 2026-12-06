// @ts-nocheck
import test from "node:test";
import assert from "node:assert/strict";
import { approvalPreviewDigest } from "./approval-preview-binding.js";
import { executeApprovedFirstOrderMessage, previewFirstOrderMessage, firstOrderReplayVisible } from "./first-order-message-store.js";
const now=new Date("2026-01-01T00:01:00Z"), createdAt=new Date(now.getTime()-30000), expiresAt=new Date(now.getTime()+30000);
const principal={grantId:"g",portalUserId:"owner",portalUserName:"Owner",clientId:"client",tokenId:1};
const expected={id:12,supplier:"Karma East",productId:"gid://shopify/Product/9",productTitle:"Fixture",field:"factory_notes",note:null};
const body="@StaffOne Please check fabric — sent by ChatGPT for Koku";
const change={id:"c",grantId:"g",portalUserId:"owner",kind:"first_order_staff_message",status:"pending",summary:"Fixture",createdAt,expiresAt,before:expected,payload:{expected,message:"Please check fabric",recipients:[{id:"staff",name:"Staff One"}],postedText:body}};
const users=[{id:"owner",name:"Owner",role:"superadmin",active:true},{id:"staff",name:"Staff One",role:"user",active:true,pageAccess:{restock:true}}];
const token={id:1,clientId:"client",grantId:"g",portalUserId:"owner",scope:"portal:read portal:write",rotatedAt:null,revokedAt:null,accessExpiresAt:expiresAt,refreshExpiresAt:expiresAt};
const tags=(body,staff)=>staff.filter(u=>body.includes("@"+u.name.replace(/\s+/g,"")));
const copy=structuredClone;
function fake(opts={}){
 let state={change:copy(change),approval:opts.noConsent?null:{changeId:"c",grantId:"g",approverPortalUserId:"owner",bindingVersion:1,digest:approvalPreviewDigest(change),approvedAt:createdAt,expiresAt,revokedAt:null,consumedAt:null},
 order:{id:12,supplier:expected.supplier,productId:expected.productId,productTitle:expected.productTitle,notes:"keep",factoryNotes:null},
 messages:opts.existing?[{id:3,readAt:now,body:"keep"}]:[],activity:[],audit:[]};
 let options;
 const staff=copy(users);if(opts.revoked)staff[1].pageAccess={};
 if(opts.stale)state.order.factoryNotes="old";
 if(opts.tampered)state.change.payload.postedText+=" changed";
 return {get state(){return copy(state)},get options(){return options},async $transaction(fn,o){
  options=o;const s=copy(state);
  const tx={
   async $queryRaw(parts,...args){
    const q=parts.join("?");
    if(q.includes('"McpPendingChange"'))return [{id:"c"}];
    if(q.includes('"McpHumanApproval"'))return s.approval?[{changeId:"c"}]:[];
    if(q.includes('"McpOAuthToken"'))return [token];
    if(q.includes('"PortalSetting"'))return [{value:staff}];
    if(q.includes("clock_timestamp"))return [{now}];
    if(q.includes('"SupplierOrder"'))return [{id:12}];
    throw Error("unexpected query");
   },
   mcpPendingChange:{findUnique:async()=>s.change,findUniqueOrThrow:async()=>s.change,updateMany:async({where,data})=>{
    if(s.change.status!==where.status||opts.finishFail&&data.status==="done")return {count:0};
    Object.assign(s.change,data);return {count:1};
   }},
   mcpHumanApproval:{findUnique:async()=>s.approval,updateMany:async({data})=>{Object.assign(s.approval,data);return {count:1}}},
   supplierOrder:{findUnique:async()=>s.order,updateMany:async({where,data})=>{
    if(opts.conflict||where.factoryNotes!==s.order.factoryNotes)return {count:0};
    Object.assign(s.order,data);return {count:1};
   }},
   portalSetting:{findUnique:async()=>({value:staff})},
   portalMessage:{count:async()=>s.messages.length,createMany:async({data})=>{
    s.messages.push(...copy(data));if(opts.notifyFail)throw Error("notification failure");
    return {count:opts.partial?data.length-1:data.length};
   }},
   activityLog:{create:async({data})=>{s.activity.push(data);if(opts.activityFail)throw Error("activity failure")}},
   mcpAuditLog:{create:async({data})=>{s.audit.push(data);if(opts.auditFail)throw Error("audit failure")}}
  };
  const result=await fn(tx);state=s;return result;
 }};
}
const run=db=>executeApprovedFirstOrderMessage(db,"c",principal,tags);
test("approved order message saves canonical read note, unread bell, activity, audit and outcome",async()=>{
 const db=fake();const result=await run(db);
 assert.equal(result.after.body,body);assert.equal(db.state.order.factoryNotes,body);assert.equal(db.state.order.notes,"keep");
 assert.equal(db.state.messages.length,2);
 assert.equal(db.state.messages[0].userId,"__note__");assert.ok(db.state.messages[0].readAt instanceof Date);
 assert.equal(db.state.messages[1].userId,"staff");assert.equal(db.state.messages[1].readAt,null);
 assert.equal(db.state.activity.length,1);assert.equal(db.state.audit.length,1);
 assert.equal(db.state.change.status,"done");assert.ok(db.state.approval.consumedAt);
 assert.equal(db.options.isolationLevel,"Serializable");
 const before=db.state;assert.equal(await run(db),null);assert.deepEqual(db.state,before);
});
for(const opts of [{noConsent:true},{tampered:true},{existing:true},{stale:true},{revoked:true}]){
 test("invalid consent blocks all writes "+Object.keys(opts)[0],async()=>{const db=fake(opts),before=db.state;assert.equal(await run(db),null);assert.deepEqual(db.state,before);});
}
for(const [opts,error] of [
 [{conflict:true},/Order changed/],[{notifyFail:true},/notification failure/],[{partial:true},/Incomplete/],
 [{activityFail:true},/activity failure/],[{finishFail:true},/outcome persistence/],[{auditFail:true},/audit failure/]
]){
 test("rollback "+Object.keys(opts)[0],async()=>{const db=fake(opts),before=db.state;await assert.rejects(()=>run(db),error);assert.deepEqual(db.state,before);});
}

test("first-order preview reads only and returns exact independent approval payload", async()=>{
 const db=fake();
 const before=db.state;
 const result=await previewFirstOrderMessage(db,12,"factory_notes","owner",["staff"],"Please check fabric",
   ()=>({ok:true,users:[{id:"staff",name:"Staff One"}]}),tags);
 assert.deepEqual(result,change.payload);
 assert.deepEqual(db.state,before);
});
test("first-order preview denies stale conversations, recipient grants, wrong actors and duplicate targets",async()=>{
 const match=()=>({ok:true,users:[{id:"staff",name:"Staff One"}]});
 for(const db of [fake({existing:true}),fake({stale:true}),fake({revoked:true})])
   assert.equal(await previewFirstOrderMessage(db,12,"factory_notes","owner",["staff"],"Please check fabric",match,tags),null);
 assert.equal(await previewFirstOrderMessage(fake(),12,"factory_notes","staff",["staff"],"Please check fabric",match,tags),null);
 assert.equal(await previewFirstOrderMessage(fake(),12,"factory_notes","owner",["staff","staff"],"Please check fabric",match,tags),null);
});
test("done replay requires current original-order access and returns only a permission boolean",async()=>{
 const order={...expected,notes:null,factoryNotes:body};
 const tx={supplierOrder:{findUnique:async()=>order}};
 const done={...change,status:"done"};
 assert.equal(await firstOrderReplayVisible(tx,users,"owner",done),true);
 assert.equal(await firstOrderReplayVisible(tx,users,"staff",done),false);
 assert.equal(await firstOrderReplayVisible(tx,users.map(u=>u.id==="owner"?{...u,active:false}:u),"owner",done),false);
 assert.equal(await firstOrderReplayVisible(tx,users,"owner",{...done,status:"pending"}),false);
 assert.equal(await firstOrderReplayVisible({supplierOrder:{findUnique:async()=>({...order,productTitle:"changed"})}},users,"owner",done),false);
});
