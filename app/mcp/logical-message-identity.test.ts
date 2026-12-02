import assert from "node:assert/strict";
import { test } from "node:test";
import { logicalThreadGroupKey, logicalCopyIdentity } from "./logical-message-identity.js";

const legacy={parentMessageId:7,logicalMessageId:null,fromName:"Staff",body:"Yes"};
const first={...legacy,logicalMessageId:"first-send"};
const second={...legacy,logicalMessageId:"second-send"};

test("recipient copies of one new send group together; identical repeated sends remain separate",()=>{
  assert.equal(logicalThreadGroupKey(first),logicalThreadGroupKey({...first,userId:"recipient-b"}));
  assert.notEqual(logicalThreadGroupKey(first),logicalThreadGroupKey(second));
  assert.notEqual(logicalThreadGroupKey(first),logicalThreadGroupKey(legacy));
});
test("legacy display grouping stays compatible, without guessing historical IDs",()=>{
  assert.equal(logicalThreadGroupKey(legacy),logicalThreadGroupKey({...legacy,fromName:"staff"}));
  assert.notEqual(logicalThreadGroupKey(legacy),logicalThreadGroupKey({...legacy,parentMessageId:null}));
});
test("copy selector excludes independent sends and excludes new copies from legacy mutations",()=>{
  assert.deepEqual(logicalCopyIdentity(first),{logicalMessageId:"first-send",fromName:"Staff",body:"Yes"});
  assert.deepEqual(logicalCopyIdentity(legacy),{logicalMessageId:null,fromName:"Staff",body:"Yes"});
  const rows=[legacy,first,second];
  for(const target of rows){
    const where=logicalCopyIdentity(target);
    assert.deepEqual(rows.filter(r=>Object.entries(where).every(([k,v])=>r[k as keyof typeof r]===v)),[target]);
  }
});
