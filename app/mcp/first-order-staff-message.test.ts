import test from "node:test";
import assert from "node:assert/strict";
import { planFirstOrderStaffMessage } from "./first-order-staff-message.js";
const order = {id:12,supplier:"Karma East",productId:"gid://shopify/Product/9",productTitle:"Fixture",notes:null,factoryNotes:null};
const expected = {id:12,supplier:order.supplier,productId:order.productId,productTitle:order.productTitle,field:"factory_notes",note:null};
const rawUsers = [
 {id:"owner",name:"Owner",role:"superadmin",active:true},
 {id:"staff",name:"Staff One",role:"user",active:true,pageAccess:{restock:true}},
 {id:"jj",name:"JJ Staff",role:"admin",active:true,pageAccess:{"jj-restock":true}},
 {id:"other",name:"Other",role:"user",active:true,pageAccess:{restock:true}},
];
const args = {order,expected,field:"factory_notes",actorId:"owner",rawUsers,
 recipients:[{id:"staff",name:"Staff One"}],message:"Fixture message",conversationCount:0,
 taggedUsers:()=>[{id:"staff"}]};
const plan = (overrides={})=>planFirstOrderStaffMessage({...args,...overrides});
test("first message builds exact cell and recipient without mutation",()=>{
 const snapshot=JSON.stringify(args);const out=plan();
 assert.equal(out.column,"factoryNotes");assert.equal(out.before,null);
 assert.equal(out.notifications.length,1);assert.equal(out.notifications[0].userId,"staff");
 assert.deepEqual(out.anchor,{entityType:"supplier_order",orderId:12,entityKey:null,field:"factory_notes"});
 assert.equal(out.notifications[0].body,out.after);assert.equal(JSON.stringify(args),snapshot);
});
test("current actor must have correct department and admin role",()=>{
 for(const actorId of ["jj","staff","missing","mcp-chatgpt"]) assert.throws(()=>plan({actorId}),/permission/);
});
test("recipient must have current matching department, name and active status",()=>{
 assert.throws(()=>plan({recipients:[{id:"jj",name:"JJ Staff"}]}),/Recipient/);
 assert.throws(()=>plan({recipients:[{id:"staff",name:"Old name"}]}),/Recipient/);
 assert.throws(()=>plan({rawUsers:rawUsers.map(u=>u.id==="staff"?{...u,active:false}:u)}),/Recipient/);
});
test("duplicate or malformed staff directory and recipients fail closed",()=>{
 assert.throws(()=>plan({rawUsers:[...rawUsers,rawUsers[1]]}),/Staff/);
 assert.throws(()=>plan({recipients:[args.recipients[0],args.recipients[0]]}),/recipients/);
 assert.throws(()=>plan({recipients:[]}),/recipients/);
});
test("any existing conversation including already read, or unknown count, is blocked",()=>{
 for(const conversationCount of [1,5,undefined,null,-1]) assert.throws(()=>plan({conversationCount}),/Existing/);
 assert.throws(()=>plan({order:{...order,factoryNotes:"Old"},expected:{...expected,note:"Old"}}),/Existing/);
});
test("stale product, supplier or cell prevents the send",()=>{
 for(const changes of [{productId:"another"},{productTitle:"Changed"},{supplier:"JJ"},{id:13}])
  assert.throws(()=>plan({order:{...order,...changes}}),/identity/);
 assert.throws(()=>plan({order:{...order,factoryNotes:"New"}}),/Note/);
 assert.throws(()=>plan({field:"notes"}),/Note/);
});
test("ambiguous or added mentions and invalid message are rejected",()=>{
 for(const taggedUsers of [()=>[],()=>[{id:"staff"},{id:"other"}],()=>[{id:"other"}]])
  assert.throws(()=>plan({taggedUsers}),/recipients/);
 assert.throws(()=>plan({message:"   "}),/Invalid message/);
});
test("JJ order requires JJ access; ordinary Restock grant alone is insufficient",()=>{
 const jjOrder={...order,supplier:"JJ"}, jjExpected={...expected,supplier:"JJ"};
 assert.throws(()=>plan({order:jjOrder,expected:jjExpected}),/Recipient/);
 const out=plan({order:jjOrder,expected:jjExpected,actorId:"jj",recipients:[{id:"jj",name:"JJ Staff"}],taggedUsers:()=>[{id:"jj"}]});
 assert.equal(out.notifications[0].userId,"jj");
});
