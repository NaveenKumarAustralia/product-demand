import { createHash } from "node:crypto";

// A failed or malformed read must never become an empty writable task list.
/** @template T,V
 * @param {() => Promise<{value:V}|null>} load
 * @param {(value:V) => T[]} normalize
 * @param {boolean} strict
 * @returns {Promise<T[]>}
 */
export async function readCollectionTaskSnapshot(load, normalize, strict) {
  let row;
  try { row = await load(); }
  catch (error) { if (strict) throw error; return []; }
  if (!row) return [];
  const tasks = normalize(row.value);
  if (strict) {
    const value = row.value;
    const raw = Array.isArray(value) ? value : value && typeof value === "object" && "tasks" in value && Array.isArray(value.tasks) ? value.tasks : null;
    if (!raw || raw.length !== tasks.length) throw new Error("Collection task snapshot is malformed; mutation refused");
  }
  return tasks;
}

/** @param {{id:string,scopeType:string,scopeId:string}[]} tasks
 * @param {string} scopeType
 * @param {string} scopeId
 * @param {string} taskId
 */
export function scopedCollectionTaskIndex(tasks, scopeType, scopeId, taskId) {
  if ((scopeType !== "group" && scopeType !== "collection") || !scopeId || !taskId) return -1;
  let found = -1;
  for (let i = 0; i < tasks.length; i++) {
    const task = tasks[i];
    if (task.id !== taskId || task.scopeType !== scopeType || task.scopeId !== scopeId) continue;
    if (found !== -1) return -1;
    found = i;
  }
  return found;
}

// Retain the raw JSON shape, unknown metadata and untouched rows. The caller must
// use a strict snapshot and a scoped index, then compare-and-swap the raw value.
/**
 * @param {any} value
 * @param {{kind:'add',task:object}|{kind:'update',index:number,patch:object}|{kind:'delete',index:number}} operation
 * @returns {any}
 */
export function buildCollectionTaskMutationValue(value, operation) {
  const wrapped = value !== undefined && value !== null && typeof value === "object" && !Array.isArray(value) && "tasks" in value && Array.isArray(value.tasks);
  const raw = value === undefined ? [] : Array.isArray(value) ? value : wrapped ? value.tasks : null;
  if (!raw || raw.some(t => !t || typeof t !== "object" || Array.isArray(t))) throw new Error("Collection task snapshot is malformed; mutation refused");
  const tasks = [...raw];
  if (operation.kind === "add") {
    if (!operation.task || typeof operation.task !== "object" || Array.isArray(operation.task)) throw new Error("Invalid task");
    tasks.push(operation.task);
  } else {
    const index = operation.index;
    if (!Number.isInteger(index) || index < 0 || index >= tasks.length) throw new Error("Invalid task index");
    if (operation.kind === "delete") tasks.splice(index, 1);
    else if (operation.kind === "update") {
      const allowed = new Set(["text", "due", "imageKey", "assigneeId", "assigneeName", "done", "doneAt"]);
      if (!operation.patch || Object.keys(operation.patch).some(k => !allowed.has(k))) throw new Error("Invalid task patch");
      tasks[index] = { ...tasks[index], ...operation.patch };
    } else throw new Error("Invalid task operation");
  }
  return Array.isArray(value) ? tasks : { ...(wrapped ? value : {}), tasks };
}


// Shared by the application and the real disposable-Postgres regression test.
// Keep notification writes in this same transaction; no upsert on a missing row.
/**
 * @param {import('@prisma/client').PrismaClient} db
 * @param {string} key
 * @param {{value: import('@prisma/client').Prisma.JsonValue, updatedAt: Date}|null} row
 * @param {import('@prisma/client').Prisma.InputJsonValue} value
 * @param {(tx: import('@prisma/client').Prisma.TransactionClient) => Promise<void>} [notify]
 */
export async function commitCollectionTaskSnapshot(db, key, row, value, notify) {
  await db.$transaction(async tx => {
    if (row) {
      const changed = await tx.portalSetting.updateMany({
        where: { key, updatedAt: row.updatedAt, value: { equals: /** @type {import('@prisma/client').Prisma.InputJsonValue} */ (row.value) } },
        data: { value },
      });
      if (changed.count !== 1) throw new CollectionTaskConflictError();
    } else {
      await tx.portalSetting.create({ data: { key, value } });
    }
    if (notify) await notify(tx);
  });
}

// Opaque revision of the exact server snapshot displayed to the browser.
// Include both timestamp and JSON so a same-millisecond change is not missed.
// This is a concurrency precondition, NOT an authorization credential.
export class CollectionTaskConflictError extends Error {
  constructor() {
    super("Collection tasks changed; refresh and try again");
    this.name = "CollectionTaskConflictError";
  }
}

/** @param {{value: unknown, updatedAt: Date}|null} row */
export function collectionTaskViewRevision(row) {
  const input = row ? ["present", row.updatedAt.toISOString(), row.value] : ["absent"];
  return createHash("sha256").update(JSON.stringify(input)).digest("hex");
}

/** @param {unknown} expected
 * @param {{value: unknown, updatedAt: Date}|null} row */
export function matchesCollectionTaskView(expected, row) {
  return typeof expected === "string" && expected === collectionTaskViewRevision(row);
}
