import assert from "node:assert/strict";
import { test } from "node:test";
import { readCollectionTaskSnapshot, scopedCollectionTaskIndex } from "./collection-task-mutation-guard.js";

const task = { id: "a", scopeType: "group", scopeId: "g" };
const normalize = (value: unknown) => {
  const raw = Array.isArray(value) ? value : value && typeof value === "object" && "tasks" in value && Array.isArray(value.tasks) ? value.tasks : [];
  return raw.filter(t => t && typeof t === "object" && t.id);
};
test("mutation read errors propagate instead of becoming an empty task list", async () => {
  const load = async () => { throw new Error("DB unavailable"); };
  await assert.rejects(readCollectionTaskSnapshot(load, normalize, true), /DB unavailable/);
  assert.deepEqual(await readCollectionTaskSnapshot(load, normalize, false), []);
});
test("strict reads accept absent, valid legacy and current snapshots", async () => {
  assert.deepEqual(await readCollectionTaskSnapshot(async () => null, normalize, true), []);
  for (const value of [[task], { tasks: [task] }]) {
    assert.deepEqual(await readCollectionTaskSnapshot(async () => ({ value }), normalize, true), [task]);
  }
});
test("strict reads reject malformed snapshots and silently dropped rows", async () => {
  for (const value of [null, {}, { tasks: "invalid" }, { tasks: [task, null] }]) {
    await assert.rejects(readCollectionTaskSnapshot(async () => ({ value }), normalize, true), /mutation refused/);
  }
});
test("task lookup cannot cross collection group or sheet boundaries", () => {
  const tasks = [task, { ...task, scopeType: "collection", scopeId: "g" }, { ...task, scopeId: "other" }];
  assert.equal(scopedCollectionTaskIndex(tasks, "group", "g", "a"), 0);
  assert.equal(scopedCollectionTaskIndex(tasks, "collection", "g", "a"), 1);
  assert.equal(scopedCollectionTaskIndex(tasks, "group", "missing", "a"), -1);
  assert.equal(scopedCollectionTaskIndex(tasks, "wrong", "g", "a"), -1);
  assert.equal(scopedCollectionTaskIndex(tasks, "group", "", "a"), -1);
  assert.equal(scopedCollectionTaskIndex([task, task], "group", "g", "a"), -1);
});
