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
