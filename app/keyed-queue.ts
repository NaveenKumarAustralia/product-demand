// Runs jobs one at a time. A key that is already waiting is not queued twice;
// a key that arrives while its job is RUNNING is queued again, so the newest
// change is always read. A failed job is retried after a pause.
// (No imports, so node --test can run it directly.)
export function createKeyedQueue(run: (key: string) => Promise<void>, opts: { retries?: number; retryDelayMs?: number; onGiveUp?: (key: string, error: unknown) => void } = {}) {
  const { retries = 3, retryDelayMs = 15_000, onGiveUp } = opts;
  const waiting = new Map<string, number>(); // key → attempts already made
  let running = false;
  const pump = async () => {
    if (running) return;
    running = true;
    try {
      while (waiting.size) {
        const [key, attempts] = waiting.entries().next().value as [string, number];
        waiting.delete(key);
        try {
          await run(key);
        } catch (error) {
          if (attempts >= retries) onGiveUp?.(key, error);
          else setTimeout(() => add(key, attempts + 1), retryDelayMs * (attempts + 1));
        }
      }
    } finally { running = false; }
  };
  const add = (key: string, attempts = 0) => {
    if (!waiting.has(key)) waiting.set(key, attempts);
    void pump();
  };
  return { add: (key: string) => add(key), size: () => waiting.size };
}
