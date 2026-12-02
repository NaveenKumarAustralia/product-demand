// Use only the existing server-side identity lookup here. Never fetch business
// data or run authenticated loader side effects until that lookup succeeds.
export async function loadPortalForCurrentUser<T, R>(
  readIdentity: () => Promise<T | null>,
  loadAuthenticated: (identity: T) => Promise<R>,
): Promise<{ loginBlocked: true } | R> {
  const identity = await readIdentity();
  if (identity === null) return { loginBlocked: true };
  return loadAuthenticated(identity);
}
