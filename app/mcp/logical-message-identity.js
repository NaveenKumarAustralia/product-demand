// New reply sends use an explicit immutable group ID. Legacy note and reply
// records are deliberately not backfilled by text or timestamp.
 /** @param {{parentMessageId:number|null,logicalMessageId:string|null,fromName:string|null,body:string}} m */
export function logicalThreadGroupKey(m) {
  return m.logicalMessageId
    ? JSON.stringify(["reply-id",m.parentMessageId,m.logicalMessageId])
    : JSON.stringify(["legacy",m.parentMessageId,(m.fromName??"").toLowerCase(),m.body]);
}
 /** @param {{logicalMessageId:string|null,fromName:string|null,body:string}} m */
export function logicalCopyIdentity(m) {
  // The caller also constrains the cell and parent. A legacy mutation must
  // never select a new independently identified send with the same text.
  return {logicalMessageId:m.logicalMessageId,fromName:m.fromName,body:m.body};
}
