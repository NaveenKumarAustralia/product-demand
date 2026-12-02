// Keep legacy display grouping within a single field; do not infer historical IDs.
/** @param {{field:string,parentMessageId:number|null,logicalMessageId:string|null,fromName:string|null,body:string,createdAt:Date}} m */
export function collectionMessageGroupKey(m) {
  return m.logicalMessageId
    ? JSON.stringify(["identified", m.field, m.parentMessageId, m.logicalMessageId])
    : JSON.stringify(["legacy", m.field, m.parentMessageId, (m.fromName ?? "").toLowerCase(), m.body, new Date(m.createdAt).getTime()]);
}

/** @template {{field:string,parentMessageId:number|null,logicalMessageId:string|null,fromName:string|null,body:string,createdAt:Date}} T
 * @param {T[]} rows
 * @returns {T[]}
 */
export function collapseCollectionMessages(rows) {
  const seen = new Set();
  return rows.filter(m => {
    const key = collectionMessageGroupKey(m);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
