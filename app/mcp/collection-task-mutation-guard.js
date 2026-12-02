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
