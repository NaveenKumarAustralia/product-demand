// Mark only copies actually returned by the thread snapshot, not arrivals
// between the SELECT and UPDATE. Keep the cell, owner and unread constraints
// in the database predicate as well.
 /**
  * @param {{id:number,userId:string,readAt:Date|null}[]} messages
  * @param {string} userId
  */
export function threadReadSnapshotFilter(messages, userId) {
  return { userId, readAt: null, id: { in: messages.filter(m => m.userId === userId && m.readAt === null).map(m => m.id) } };
}
