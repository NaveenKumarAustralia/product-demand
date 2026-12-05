import test from "node:test";
import { collectStrictShopifyPages, projectStrictShopifyVariants } from "./strict-shopify-search.js";

function check(ok, message="assertion failed"){if(!ok)throw new Error(message)}

function same(actual,expected){check(JSON.stringify(actual)===JSON.stringify(expected),"unexpected result")}

async function rejects(fn,pattern){try{await fn()}catch(e){check(pattern.test(String(e)),`wrong rejection: ${String(e)}`);return}throw new Error("expected rejection")}

function page(ids, next=false, cursor=null){return {data:{products:{nodes:ids.map(id=>({id})),pageInfo:{hasNextPage:next,endCursor:cursor}}}}}

function pick(data){return data.products}

function variant(id, size, sku=id){return {id,title:size??"Color only",sku,selectedOptions:size===null?[{name:"Color",value:"Blue"}]:[{name:"Size",value:size}]}}

test("complete empty connection is distinguishable from missing data", async()=>{same(await collectStrictShopifyPages(async()=>page([]),pick),[]);await rejects(()=>collectStrictShopifyPages(async()=>({data:{}}),pick),/missing connection/)});
test("collects all returned pages and forwards cursor", async()=>{const seen=[];const r=await collectStrictShopifyPages(async c=>{seen.push(c);return c===null?page(["a"],true,"next"):page(["b"])},pick);same(seen,[null,"next"]);same(r,[{id:"a"},{id:"b"}])});
test("refuses partial GraphQL response even if some results exist", async()=>{await rejects(()=>collectStrictShopifyPages(async()=>({...page(["a"]),errors:[{message:"THROTTLED"}]}),pick),/partial GraphQL/)});
test("refuses transport failure without leaking upstream detail", async()=>{await rejects(()=>collectStrictShopifyPages(async()=>{throw Error("secret sample")},pick),/^Error: Shopify search unavailable: request failed$/)});
test("refuses truncated result at page limit", async()=>{await rejects(()=>collectStrictShopifyPages(async()=>page(["a"],true,"next"),pick,1),/page limit/)});
test("refuses missing and repeated cursors", async()=>{await rejects(()=>collectStrictShopifyPages(async()=>page(["a"],true,null),pick),/cursor/);await rejects(()=>collectStrictShopifyPages(async c=>c===null?page(["a"],true,"same"):page(["b"],true,"same"),pick),/cursor/)});
test("refuses duplicate node identities across pages", async()=>{await rejects(()=>collectStrictShopifyPages(async c=>c===null?page(["a"],true,"next"):page(["a"]),pick),/repeated node/)});
test("retains same-size variants and SKUs and marks ambiguity", async()=>{const r=projectStrictShopifyVariants([variant("a","M","SKU1"),variant("b","m","SKU2")]);same(r.skus,["SKU1","SKU2"]);same(r.variants.map(v=>v.id),["a","b"]);same(r.ambiguous_sizes,[{size:"M",variant_ids:["a","b"]}]);check(!r.can_resolve_size_quantities)});
test("supports single free-size product without guessing multi-variant sizes", async()=>{const one=projectStrictShopifyVariants([variant("a",null)]);same(one.sizes,["Free Size"]);check(one.can_resolve_size_quantities);const multi=projectStrictShopifyVariants([variant("a",null),variant("b","L")]);same(multi.unmapped_variant_ids,["a"]);check(!multi.can_resolve_size_quantities)});
test("rejects duplicate and malformed variant identities", async()=>{await rejects(async()=>projectStrictShopifyVariants([variant("a","S"),variant("a","L")]),/repeated identity/);await rejects(async()=>projectStrictShopifyVariants([{id:"a",title:"M"}]),/invalid/)});
test("unique size projection preserves every variant and SKU", async()=>{const r=projectStrictShopifyVariants([variant("a","S"),variant("b","M")]);same(r.sizes,["S","M"]);same(r.skus,["a","b"]);check(r.can_resolve_size_quantities)});
