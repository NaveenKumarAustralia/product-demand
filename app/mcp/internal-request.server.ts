export const internalMcpRequests = new WeakSet<Request>();

// Only the in-process, OAuth-authenticated fabric read bridge can register a principal.
// No browser header, cookie or query string can supply this marker.
export const internalMcpFabricReads = new WeakMap<Request, string>();
