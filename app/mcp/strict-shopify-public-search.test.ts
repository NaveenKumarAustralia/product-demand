import test from "node:test";
import assert from "node:assert/strict";
import { readStrictPublicSearch } from "./strict-shopify-public-search.js";
const id="gid://shopify/Product/1";
const page=(nodes,hasNextPage=false,endCursor=null)=>({nodes,pageInfo:{hasNextPage,endCursor}});
const variant=(n,size)=>({id:"gid://shopify/ProductVariant/"+n,title:size,sku:"SKU"+n,selectedOptions:[{name:"Size",value:size}]});
const product=()=>({data:{products:page([{id,title:"Synthetic dress"}])}});
const variants=(nodes,hasNextPage=false,endCursor=null)=>({data:{product:{id,variants:page(nodes,hasNextPage,endCursor)}}});
const allow=async()=>{};
test("authorized indexed read paginates variants and preserves ambiguity",async()=>{
 const calls=[];let checks=0;
 const r=await readStrictPublicSearch({query:'Dress "x"',authorize:async()=>{checks++},graphql:async(doc,v)=>{calls.push(v);return doc.includes("McpProductSearch")?product():v.after===null?variants([variant(1,"M")],true,"v2"):variants([variant(2,"m")])}});
 assert.equal(checks,2);assert.equal(calls[0].query,'title:"Dress \\"x\\"" OR sku:"Dress \\"x\\""');assert.equal(calls[2].after,"v2");assert.deepEqual(r.products[0].skus,["SKU1","SKU2"]);assert.equal(r.products[0].can_resolve_size_quantities,false);assert.equal(r.exact_identity_verified,false);
});
test("denied before transport",async()=>{let calls=0;await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:async()=>{throw Error("denied")},graphql:async()=>{calls++;return product()}}),/denied/);assert.equal(calls,0)});
test("revocation before result blocks even empty result",async()=>{let checks=0;await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:async()=>{if(++checks===2)throw Error("revoked")},graphql:async()=>({data:{products:page([])}})}),/revoked/)});
test("no result explicitly not proof of absence",async()=>{const r=await readStrictPublicSearch({query:"Dress",authorize:allow,graphql:async()=>({data:{products:page([])}})});assert.deepEqual(r.products,[]);assert.equal(r.search_index_only,true);assert.equal(r.exact_identity_verified,false)});
test("broad search and partial results fail instead of truncation",async()=>{await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:allow,graphql:async()=>({data:{products:page([{id,title:"Synthetic"}],true,"more")}})}),/page limit/);await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:allow,graphql:async(doc)=>doc.includes("McpProductSearch")?product():{...variants([variant(1,"M")]),errors:[{message:"throttle"}]}}),/partial GraphQL/)});
test("wrong variant parent and search warnings rejected",async()=>{await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:allow,graphql:async(doc)=>doc.includes("McpProductSearch")?product():{data:{product:{id:"wrong",variants:page([variant(1,"M")])}}}}),/missing connection/);await assert.rejects(()=>readStrictPublicSearch({query:"Dress",authorize:allow,graphql:async()=>({...product(),extensions:{search:[{warnings:[{message:"invalid filter"}]}]}})}),/request failed/)});
