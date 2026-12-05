import test from "node:test";
import assert from "node:assert/strict";
import { projectMcpReorderOverview } from "./reorder-overview-projection.js";
const fixture = (salesAvailable = true, totalSold = 3) => ({
  ok: true, salesAvailable, page: 1, products: [{
    id: "fixture", sizes: [{ size: "M", stock: 2, unitsSold: 0 }, { size: "L", stock: 0, unitsSold: 0 }],
    totalSold, weeksCover: 2.3,
    onOrder: { bySize: { M: 27 }, entries: [
      { orderId: 1, supplier: "Karma East", total: 10 },
      { orderId: 2, supplier: " JJ ", total: 17 },
    ] },
  }],
});
test("catalog never exposes unloaded size sales as zero, even with a genuine zero aggregate", () => {
  for (const total of [3,0]) {
    const source = fixture(true,total), original = structuredClone(source);
    const output = projectMcpReorderOverview(source,{restock:true,jjRestock:true});
    assert.deepEqual(output.products[0].sizes.map(s=>s.unitsSold),[null,null]);
    assert.equal(output.products[0].totalSold,total);
    assert.equal(output.sizeSalesStatus,"unloaded");
    assert.equal(output.recommendationRequiresProductView,true);
    assert.deepEqual(source,original);
  }
});
test("unavailable aggregate sales do not masquerade as zero or valid stock cover", () => {
  const output = projectMcpReorderOverview(fixture(false,0),{restock:false,jjRestock:false});
  assert.equal(output.products[0].totalSold,null);
  assert.equal(output.products[0].weeksCover,null);
  assert.equal(output.aggregateSalesStatus,"unavailable");
  assert.equal(output.stockCompleteness,"unverified");
  assert.equal(output.onOrderQuantityBasis,"ordered_not_remaining");
});
test("current department grants scope individual entries, never reduce combined ordered quantities", () => {
  for (const [restock,jjRestock,expected] of [[false,false,[]],[true,false,[1]],[false,true,[2]],[true,true,[1,2]]] as const) {
    const output=projectMcpReorderOverview(fixture(),{restock,jjRestock});
    assert.deepEqual(output.products[0].onOrder.entries.map(e=>e.orderId),expected);
    assert.deepEqual(output.products[0].onOrder.bySize,{M:27});
    assert.equal(output.products[0].onOrder.detailScope, expected.length===2?"complete":"restricted");
  }
});
