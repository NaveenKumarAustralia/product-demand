export const internalMcpRequests = new WeakSet<Request>();

// Only the in-process, OAuth-authenticated fabric read bridge can register a principal.
// No browser header, cookie or query string can supply this marker.
export const internalMcpFabricReads = new WeakMap<Request, string>();

// Restricted in-process capability for the per-product reorder read only.
export const internalMcpReorderPlanReads = new WeakMap<Request, string>();

// Exact catalog overview read capability; cannot authorize the single-product read or any write.
export const internalMcpReorderOverviewReads = new WeakMap<Request, string>();
