// Serializes read-modify-write of one collection's rows, so two writers (portal
// saves, Shopify sync) can't overwrite each other.
const collectionWriteQueues = new Map<number, Promise<unknown>>();
export function withCollectionLock<T>(id: number, fn: () => Promise<T>): Promise<T> {
  const prev = collectionWriteQueues.get(id) ?? Promise.resolve();
  const result = prev.then(() => fn());
  collectionWriteQueues.set(id, result.then(() => undefined, () => undefined));
  return result;
}
