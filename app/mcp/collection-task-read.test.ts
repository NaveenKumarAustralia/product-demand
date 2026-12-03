import test from "node:test";
import assert from "node:assert/strict";
import { listCollectionTasks } from "./collection-task-read.js";
const sample = {id:"t2",scopeType:"group" as const,scopeId:"G",scopeName:"Group",text:"x".repeat(2001),assigneeId:"staff",assigneeName:"Synthetic",due:null,done:false,doneAt:null,imageKey:"private",createdBy:null,createdAt:"2026-01-01"};
const admin = async () => ({active:true,isSuperAdmin:true});
const args = {scope_type:"group",scope_id:"G"};
test("collection task connector scopes, bounds and projects read-only results", async () => {
 const load = async () => [sample,{...sample,id:"t1"},{...sample,id:"t3",scopeId:"other"}];
 const first = await listCollectionTasks(admin,load,"actor",{...args,limit:1});
 assert.equal(first.total,2); assert.equal(first.next_offset,1); assert.equal(first.tasks[0].id,"t1");
 assert.equal(first.tasks[0].text.length,2000); assert.equal(first.tasks[0].text_truncated,true); assert.equal("imageKey" in first.tasks[0],false);
 const second = await listCollectionTasks(admin,load,"actor",{...args,offset:1,limit:1});
 assert.equal(second.tasks[0].id,"t2"); assert.equal(second.next_offset,null);
});
test("collection task connector refuses unauthorized and invalid requests before storage read", async () => {
 let reads=0; const load=async()=>{reads++;return [sample]};
 await assert.rejects(listCollectionTasks(async()=>({active:true,isSuperAdmin:false}),load,"actor",args),/Super Admin/);
 await assert.rejects(listCollectionTasks(async()=>({active:false,isSuperAdmin:true}),load,"actor",args),/Super Admin/);
 await assert.rejects(listCollectionTasks(admin,load,"actor",{scope_type:"collection",scope_id:"01"}),/Invalid/);
 await assert.rejects(listCollectionTasks(admin,load,"actor",{...args,limit:51}),/Invalid/);
 assert.equal(reads,0);
});
test("collection task connector rejects ambiguous identities and propagates database failures", async () => {
 await assert.rejects(listCollectionTasks(admin,async()=>[sample,sample],"actor",args),/ambiguous/);
 await assert.rejects(listCollectionTasks(admin,async()=>{throw new Error("DB unavailable")},"actor",args),/DB unavailable/);
});
