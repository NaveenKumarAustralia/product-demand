import assert from "node:assert/strict";
import test from "node:test";
import { approvalPageConfig, humanRequestAllowed, issuePageChallenge, verifyPageChallenge,
  challengeCookie, readChallengeCookie, fabricApprovalFields, replyApprovalFields, firstOrderApprovalPresentation, escapeApprovalHtml, boundedApprovalForm } from "./human-approval-page.js";

const config = approvalPageConfig("https://portal.example.test", "A".repeat(43))!;
const now = Date.parse("2026-11-30T00:00:00Z");
const expected = {entityKey:"row",sheetId:"sheet",name:"<Fabric>",fabricType:"cotton",note:""};
const change = {id:"chg_00000000-0000-4000-8000-000000000001",grantId:"g",portalUserId:"owner",
  kind:"fabric_staff_message",status:"pending",summary:"test",payload:{expected,message:"Check <stock>",recipients:[{id:"r",name:"Recipient"}]},
  before:{...expected},createdAt:new Date(now-1000),expiresAt:new Date(now+600000)};
test("human route requires dedicated config and same-origin browser POST, never bearer",()=>{
  assert.ok(config);
  for(const url of ["http://portal.example.test","https://u:p@portal.example.test","https://portal.example.test/path","https://portal.example.test/?x=1"]) {
    assert.equal(approvalPageConfig(url,"A".repeat(43)),null);
  }
  assert.equal(approvalPageConfig("https://portal.example.test","dev-secret"),null);
  const req=(headers:Record<string,string>)=>new Request(config.origin,{method:"POST",headers});
  assert.equal(humanRequestAllowed(req({origin:config.origin}),config,true),true);
  for(const headers of [{},{origin:"https://evil.test"},{origin:"null"},{origin:config.origin,authorization:"Bearer fake"},
    {origin:config.origin,"sec-fetch-site":"cross-site"}]) {
    assert.equal(humanRequestAllowed(req(headers as Record<string,string>),config,true),false);
  }
});
test("challenge is bound to owner, exact digest, nonce and expiry",()=>{
  const c=issuePageChallenge(config,change,now);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,change,"owner",now),true);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,change,"other",now),false);
  assert.equal(verifyPageChallenge(config,c.cookie,"B".repeat(43),change,"owner",now),false);
  assert.equal(verifyPageChallenge(config,c.cookie+"x",c.nonce,change,"owner",now),false);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,change,"owner",now+300000),false);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,{...change,payload:{...change.payload,message:"Changed"}},"owner",now),false);
  assert.equal(readChallengeCookie(challengeCookie(c.cookie).split(";")[0]),c.cookie);
  assert.equal(readChallengeCookie("__Host-ke_mcp_approval=x; __Host-ke_mcp_approval=y"),null);
  assert.match(challengeCookie(c.cookie),/Secure; HttpOnly; SameSite=Strict/);
});
test("fabric renderer refuses unsupported or incomplete previews and escapes HTML",()=>{
  assert.deepEqual(fabricApprovalFields(change),change.payload);
  assert.equal(fabricApprovalFields({...change,kind:"delete_order"}),null);
  assert.equal(fabricApprovalFields({...change,status:"done"}),null);
  assert.equal(fabricApprovalFields({...change,payload:{...change.payload,unexpected:true}}),null);
  assert.equal(fabricApprovalFields({...change,before:{...expected,note:"Existing note"}}),null);
  assert.equal(fabricApprovalFields({...change,payload:{...change.payload,recipients:[{id:"r",name:"R"},{id:"r",name:"R"}]}}),null);
  assert.equal(fabricApprovalFields({...change,payload:{...change.payload,message:"hidden\u202e"}}),null);
  assert.equal(escapeApprovalHtml('<script>&"'),"&lt;script&gt;&amp;&quot;");
});
test("form parser rejects duplicate, unknown and oversized fields",async()=>{
  const req=(body:string,type="application/x-www-form-urlencoded")=>new Request(config.origin,{method:"POST",headers:{"content-type":type},body});
  assert.equal((await boundedApprovalForm(req("decision=review&username=fake&password=sample")))?.get("username"),"fake");
  for(const body of ["decision=approve&decision=review","decision=approve&actor=owner","password="+"x".repeat(17000)]) {
    assert.equal(await boundedApprovalForm(req(body)),null);
  }
  assert.equal(await boundedApprovalForm(req("{}","application/json")),null);
});

test("reply approval refuses legacy, incomplete, stale-target and hidden payload fields",()=>{
  const parent={id:1,entityType:"fabric_row",orderId:0,entityKey:"row",field:"notes",parentMessageId:null,
    productTitle:"Fabric",body:"Original",fromName:"Staff",userId:"r",userName:"Recipient",
    createdAt:new Date(now).toISOString(),editedAt:null};
  const payload={parentMessageId:1,body:"Reply",recipients:[{id:"r",name:"Recipient"}]};
  const reply={...change,kind:"staff_reply",before:parent,payload};
  assert.deepEqual(replyApprovalFields(reply),{parent,...payload});
  for(const p of [{...payload,parentMessageId:2},{...payload,extra:true},
    {...payload,body:"hidden\u202e"},{...payload,recipients:[...payload.recipients,...payload.recipients]},
    {parentMessageId:1,body:"Reply",recipientIds:["r"]}]) assert.equal(replyApprovalFields({...reply,payload:p}),null);
  assert.equal(replyApprovalFields({...reply,before:{...parent,createdAt:"invalid"}}),null);
  assert.equal(replyApprovalFields({...reply,before:{...parent,extra:true}}),null);
  assert.equal(replyApprovalFields({...reply,status:"done"}),null);
  const c=issuePageChallenge(config,reply,now);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,{...reply,before:{...parent,field:"other"}},"owner",now),false);
});

test("first-order review shows exact target, visibility, body and recipients; rejects tampering",()=>{
  const expected={id:42,supplier:"<Supplier>",productId:"gid://shopify/Product/9",productTitle:"Dress & Top",field:"factory_notes",note:null};
  const message="Check <stock>\nPlease confirm";
  const recipients=[{id:"staff-1",name:"Staff Name"}];
  const postedText="@StaffName "+message+" — sent by ChatGPT for Koku";
  const first={...change,kind:"first_order_staff_message",before:{...expected},payload:{expected,message,recipients,postedText}};
  const presentation=firstOrderApprovalPresentation(first);
  assert.ok(presentation);
  for(const value of ["42","gid://shopify/Product/9","&lt;Supplier&gt;","Dress &amp; Top","factory_notes","visible to factory","Empty (null)","Check &lt;stock&gt;\nPlease confirm","@StaffName","sent by ChatGPT for Koku"]) assert.ok(presentation.details.includes(value),value);
  assert.deepEqual(presentation.recipients,recipients);
  assert.ok(!presentation.details.includes("<stock>"));
  const internal={...expected,field:"notes",note:""};
  assert.match(firstOrderApprovalPresentation({...first,before:internal,payload:{...first.payload,expected:internal}})!.details,/Notes \(internal\)/);
  for(const invalid of [{...first,status:"done"},{...first,kind:"unknown"},{...first,before:{...expected,id:43}},
    {...first,payload:{...first.payload,postedText:"changed"}},{...first,payload:{...first.payload,extra:true}}]) assert.equal(firstOrderApprovalPresentation(invalid),null);
  const c=issuePageChallenge(config,first,now);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,first,"owner",now),true);
  assert.equal(verifyPageChallenge(config,c.cookie,c.nonce,{...first,payload:{...first.payload,postedText:"changed"}},"owner",now),false);
});
