// Never mutate stored user records: login must retain its server-side hash.
export function publicPortalUser<T extends { passwordHash?: string }>(user: T): Omit<T, "passwordHash"> {
  const { passwordHash: _passwordHash, ...publicUser } = user;
  return publicUser;
}
