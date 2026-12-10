import { test } from "node:test";
import assert from "node:assert/strict";
import { pickOversoldLines, spareForHeldPreorders, overReleasedUnits } from "./preorder-oversell.ts";

const L = (key: string, createdMs: number, qty = 1, alreadyPreorder = false) => ({ key, createdMs, qty, alreadyPreorder });

test("buying the LAST in-stock pieces is NOT a pre-order (available 0, not negative)", () => {
  // on_hand 5, five orders → available 0 → deficit 0
  assert.deepEqual(pickOversoldLines([L("a", 1), L("b", 2), L("c", 3), L("d", 4), L("e", 5)], 0), []);
});

test("only the NEWEST oversold units are pre-orders", () => {
  // on_hand 5, eight orders → available -3 → newest 3 are pre-orders
  const lines = [1, 2, 3, 4, 5, 6, 7, 8].map((n) => L(`o${n}`, n));
  assert.deepEqual(pickOversoldLines(lines, 3), ["o8", "o7", "o6"]);
});

test("already-captured pre-orders use up the deficit first", () => {
  const lines = [L("old", 1), L("p1", 2, 1, true), L("new", 3)];
  // deficit 1: newest unit is "new" → it's the pre-order; p1 stays as is
  assert.deepEqual(pickOversoldLines(lines, 1), ["new"]);
  // deficit 2: "new" + p1(already) → nothing more
  assert.deepEqual(pickOversoldLines(lines, 2), ["new"]);
});

test("a line partly inside the deficit counts as a pre-order", () => {
  assert.deepEqual(pickOversoldLines([L("a", 1, 2), L("b", 2, 2)], 3), ["b", "a"]);
});

test("spare for held pre-orders = on_hand − committed + held", () => {
  assert.equal(spareForHeldPreorders(5, 5, 5), 5); // Boxy L: 5 on shelf, 5 wrongly held → all 5 ship
  assert.equal(spareForHeldPreorders(5, 8, 8), 5); // Boxy M: 5 on shelf, 8 held → oldest 5 ship
  assert.equal(spareForHeldPreorders(5, 1, 1), 5); // returns came back: held customer ships first
  assert.equal(spareForHeldPreorders(5, 10, 0), 0); // oversold regular orders → nothing spare
});

test("over-released units", () => {
  assert.equal(overReleasedUnits(5, 8, 3), 0); // 5 shipping, 5 on shelf → fine
  assert.equal(overReleasedUnits(5, 8, 1), 2); // 7 shipping, 5 on shelf → 2 must go back on hold
});

import { allocateShelfFifo } from "./preorder-oversell.ts";
test("FIFO shelf: Boxy M — 5 on shelf, 11 unshipped → oldest 5 ship, rest wait", () => {
  const lines = Array.from({ length: 11 }, (_, i) => ({ lineId: `l${String(i).padStart(2, "0")}`, createdMs: i, qty: 1 }));
  const r = allocateShelfFifo(5, lines);
  assert.deepEqual([...r.entries()].filter(([, v]) => v === "ships").map(([k]) => k), ["l00", "l01", "l02", "l03", "l04"]);
  assert.equal([...r.values()].filter((v) => v === "waits").length, 6);
});
test("FIFO shelf: returns put 5 back, 1 waiting customer → ships", () => {
  assert.equal(allocateShelfFifo(5, [{ lineId: "kate", createdMs: 1, qty: 1 }]).get("kate"), "ships");
});
test("FIFO shelf: a 2-qty line that doesn't fit waits, and so does everyone after it", () => {
  const r = allocateShelfFifo(2, [{ lineId: "a", createdMs: 1, qty: 1 }, { lineId: "b", createdMs: 2, qty: 2 }, { lineId: "c", createdMs: 3, qty: 1 }]);
  assert.deepEqual([r.get("a"), r.get("b"), r.get("c")], ["ships", "waits", "waits"]);
});
test("FIFO shelf: nothing on shelf → everyone waits", () => {
  const r = allocateShelfFifo(0, [{ lineId: "a", createdMs: 1, qty: 1 }]);
  assert.equal(r.get("a"), "waits");
});
