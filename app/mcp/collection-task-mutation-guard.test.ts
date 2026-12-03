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

import { buildCollectionTaskMutationValue } from "./collection-task-mutation-guard.js";
test("task patches preserve unknown row and wrapper metadata, and do not mutate the input", () => {
  const a = { ...task, text: "A", future: { v: 1 } };
  const b = { ...task, id: "b", text: "B", future: true };
  const raw = { tasks: [a, b], futureWrapper: { x: 1 } };
  const original = structuredClone(raw);
  assert.deepEqual(buildCollectionTaskMutationValue(raw, { kind: "update", index: 0, patch: { done: true } }), { ...raw, tasks: [{ ...a, done: true }, b] });
  assert.deepEqual(raw, original);
  assert.deepEqual(buildCollectionTaskMutationValue(raw, { kind: "delete", index: 0 }), { ...raw, tasks: [b] });
});
test("task mutations preserve legacy array format and initialize only absent snapshots", () => {
  assert.deepEqual(buildCollectionTaskMutationValue([task], { kind: "add", task: { ...task, id: "b" } }), [task, { ...task, id: "b" }]);
  assert.deepEqual(buildCollectionTaskMutationValue(undefined, { kind: "add", task }), { tasks: [task] });
  assert.throws(() => buildCollectionTaskMutationValue(null, { kind: "add", task }), /malformed/);
  assert.throws(() => buildCollectionTaskMutationValue({ tasks: [null] }, { kind: "add", task }), /malformed/);
  assert.throws(() => buildCollectionTaskMutationValue([task], { kind: "update", index: 0, patch: { id: "b" } }), /Invalid task patch/);
  assert.throws(() => buildCollectionTaskMutationValue([task], { kind: "delete", index: 1 }), /Invalid task index/);
});
