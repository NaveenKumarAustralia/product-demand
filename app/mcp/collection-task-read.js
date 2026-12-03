// Connector reads only; never call the collection loader (which can mark messages read).
/**
 * @param {(id:string) => Promise<{active?:boolean,isSuperAdmin?:boolean}|null|undefined>} resolveUser
 * @param {() => Promise<import("../collection-tasks.server").CollectionTask[]>} load
 * @param {string} actorId
 * @param {Record<string,unknown>} args
 */
export async function listCollectionTasks(resolveUser, load, actorId, args) {
  const scopeType = args.scope_type;
  const scopeId = args.scope_id;
  const offset = args.offset === undefined ? 0 : args.offset;
  const limit = args.limit === undefined ? 20 : args.limit;
  if ((scopeType !== "group" && scopeType !== "collection") ||
      typeof scopeId !== "string" || scopeId.length < 1 || scopeId.length > 200 || scopeId.trim() !== scopeId ||
      (scopeType === "collection" && (!/^[1-9]\d{0,9}$/.test(scopeId) || Number(scopeId) > 2147483647)) ||
      typeof offset !== "number" || !Number.isInteger(offset) || offset < 0 || offset > 10000 ||
      typeof limit !== "number" || !Number.isInteger(limit) || limit < 1 || limit > 50) {
    throw new Error("Invalid collection scope or pagination");
  }
  const user = await resolveUser(actorId);
  if (!user || user.active !== true || user.isSuperAdmin !== true) {
    throw new Error("Collection task connector access requires an active Super Admin");
  }
  const tasks = (await load()).filter(t => t.scopeType === scopeType && t.scopeId === scopeId);
  if (new Set(tasks.map(t => t.id)).size !== tasks.length) {
    throw new Error("Collection task identities are ambiguous");
  }
  tasks.sort((a,b) => a.id < b.id ? -1 : a.id > b.id ? 1 : 0);
  return {
    scope_type: scopeType, scope_id: scopeId, total: tasks.length,
    next_offset: offset + limit < tasks.length && offset + limit <= 10000 ? offset + limit : null,
    truncated: offset + limit < tasks.length,
    tasks: tasks.slice(offset, offset + limit).map(t => ({
      id: t.id, scope_name: t.scopeName, text: t.text.slice(0, 2000),
      text_truncated: t.text.length > 2000,
      assignee_id: t.assigneeId, assignee_name: t.assigneeName,
      due: t.due, done: t.done, done_at: t.doneAt,
    })),
  };
}
