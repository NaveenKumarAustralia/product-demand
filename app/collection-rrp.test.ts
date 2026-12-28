import { test } from "node:test";
import assert from "node:assert/strict";
import { rrpFromShopify, withRowRrp, wouldLowerShopifyPrice } from "./collection-rrp.ts";
import { createKeyedQueue } from "./keyed-queue.ts";

test("a sale never changes the RRP, and its end leaves it at full price", () => {
  assert.equal(rrpFromShopify("89", "71.20", "89.00"), null);
  assert.equal(rrpFromShopify("89", "89.00", "89.00"), "89");
});
test("a row stuck at the sale price heals once Shopify is back at full price", () => {
  assert.equal(rrpFromShopify("71.2", "89.00", "89.00"), "89");
});
test("a real price change in Shopify still reaches the portal", () => {
  assert.equal(rrpFromShopify("89", "95.00", "95.00"), "95");
  assert.equal(rrpFromShopify("89", "79.00", ""), "79");
});
test("a permanently reduced product keeps the row's price", () => {
  assert.equal(rrpFromShopify("79", "79.00", "99.00"), null);
});
test("an empty RRP, or one below the sale price, is filled from compare-at", () => {
  assert.equal(rrpFromShopify("", "71.20", "89.00"), "89");
  assert.equal(rrpFromShopify("60", "71.20", "89.00"), "89");
});
test("withRowRrp only touches price", () => {
  assert.deepEqual(withRowRrp({ price: "89" }, { name: "A", price: "71.2", compareAtPrice: "89.00" }), { name: "A", compareAtPrice: "89.00" });
  assert.deepEqual(withRowRrp({ price: "89" }, { name: "A" }), { name: "A" });
});
test("a lower price is never pushed", () => {
  assert.equal(wouldLowerShopifyPrice("71.2", ["89.00", "89.00"]), true);
  assert.equal(wouldLowerShopifyPrice("89", ["89.00"]), false);
  assert.equal(wouldLowerShopifyPrice("95", ["89.00"]), false);
});
test("queue: one at a time, de-duplicates waiting, re-runs a key changed mid-run, retries", async () => {
  let active = 0, max = 0, failed = false;
  const ran: string[] = [];
  const q = createKeyedQueue(async (key) => {
    active++; max = Math.max(max, active);
    await new Promise((r) => setTimeout(r, 2));
    active--; ran.push(key);
    if (key === "a" && ran.length === 1) q.add("a");
    if (key === "f" && !failed) { failed = true; throw new Error("pool"); }
  }, { retryDelayMs: 1 });
  for (const k of ["a", "b", "b", "f"]) q.add(k);
  await new Promise((r) => setTimeout(r, 80));
  assert.equal(max, 1);
  assert.deepEqual([...ran].sort(), ["a", "a", "b", "f", "f"]);
});
