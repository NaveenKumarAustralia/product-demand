import assert from "node:assert/strict";
import test from "node:test";
import { planOrderAmendment } from "./order-amendment-plan.js";
const fixture = () => ({
  id:1,shop:"synthetic.test",supplier:"Karma East",productId:"gid://shopify/Product/1",productTitle:"Example",
  status:"open",supplierStatus:"on_order",packingListId:null,productionDate:null,fabricConsumed:false,
  fabricConsumedMeters:null,fabricKey:"example",metersPerPiece:2,totalQty:30,notes:"Keep",
  lines:[{id:11,orderId:1,variantId:"v1",variantTitle:"S-M",qtyOrdered:10,qtyReceived:0,sku:"sku1",barcode:"b1",costPrice:5},
  {id:12,orderId:1,variantId:"v2",variantTitle:"L",qtyOrdered:20,qtyReceived:0,sku:"sku2",barcode:"b2",costPrice:6}]
});
test("plans two sizes, retains actual alias, identity and costs, does not mutate input",()=>{
 const o=fixture(), orig=JSON.stringify(o), p=planOrderAmendment(o,null,[{size:"s / m",add:5},{size:"L",setTo:25}]);
 assert.equal(p.totalAfter,40); assert.deepEqual(p.updates,[{lineId:11,variantId:"v1",size:"S-M",before:10,after:15},{lineId:12,variantId:"v2",size:"L",before:20,after:25}]);
 assert.equal(JSON.stringify(o),orig); assert.equal(p.before.lines[0].sku,"sku1");assert.equal(p.before.lines[0].costPrice,5);assert.equal(p.before.lines[0].barcode,"b1"); o.lines[0].sku="changed";assert.equal(p.before.lines[0].sku,"sku1");
});
test("rejects changed business states and cut history",()=>{
 for(const delta of [{status:"closed"},{supplierStatus:"on_production"},{supplierStatus:"ready"},{supplierStatus:"in_shipment"},{supplierStatus:"cancelled"},{packingListId:4},{productionDate:"2026-01-01"},{fabricConsumed:true},{fabricConsumedMeters:3},{supplier:"JJ"}])
 assert.throws(()=>planOrderAmendment({...fixture(),...delta},null,[{size:"L",add:1}]),/manual amendment/);
 assert.throws(()=>planOrderAmendment(fixture(),{id:1},[{size:"L",add:1}]),/manual amendment/);
});
test("rejects duplicate sizes, variant ids, line ids and wrong order identity",()=>{
 for(const delta of [{variantTitle:"S/M"},{variantId:"v1"},{id:11},{orderId:3},{variantId:""}]){
 const o=fixture();Object.assign(o.lines[1],delta);assert.throws(()=>planOrderAmendment(o,null,[{size:"L",add:1}]));
 }
});
test("rejects received stock and inconsistent or overflowing totals",()=>{
 const o=fixture();o.lines[0].qtyReceived=1;assert.throws(()=>planOrderAmendment(o,null,[{size:"L",add:1}]),/received/);
 assert.throws(()=>planOrderAmendment({...fixture(),totalQty:31},null,[{size:"L",add:1}]),/total/);
 assert.throws(()=>planOrderAmendment(fixture(),null,[{size:"L",setTo:2147483647}]),/total/);
});
test("rejects new size, deletion, duplicate alias, ambiguous operations and no-op",()=>{
 for(const changes of [[{size:"XL",add:5}],[{size:"L",setTo:0}],[{size:"L",add:-21}],[{size:"L",add:1.5}],[{size:"L",add:1,setTo:25}],[{size:"L"}],[{size:"L",add:0}],[{size:"L",add:1,hidden:true}],[{size:"S-M",add:1},{size:"S/M",add:2}],[{size:"L",add:2147483647}]])
 assert.throws(()=>planOrderAmendment(fixture(),null,changes));
});
test("deterministic snapshot and updates across line and change order",()=>{
 const a=fixture(), b=fixture(); b.lines.reverse();
 assert.deepEqual(planOrderAmendment(a,null,[{size:"L",add:-5},{size:"S/M",add:5}]),planOrderAmendment(b,null,[{size:"S-M",add:5},{size:"L",add:-5}]));
});
