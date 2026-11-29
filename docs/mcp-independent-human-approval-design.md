# Independent human approval — implementation design (review only)

This proposal is not active authorization. Current chat confirmation and OAuth bearer checks are unchanged. The existing pending-claim hardening is necessary but does not prove human consent. No schema or production data changes are included in this commit.

## Existing implementation anchors

- app/routes/oauth.authorize.tsx: existing password-based admin login, rate limit, consent page and restrictive response headers; authorizes a connection rather than one change.
- app/mcp/oauth-store.server.ts: portalUserDirectory verifies login, active status and admin role.
- app/portal.session.server.ts: portal session cookie is scoped to /portal. Source includes a development-secret fallback; actual production value is NOT verified. Do not rely on that fallback for approval authentication; require explicit secure config before rollout.
- app/mcp/tools.server.ts: immutable preview data, confirm_change and cancel_change. app/mcp/pending-change-claim.js: atomic pending claim.
- prisma/schema.prisma: McpPendingChange stores id, grantId, portalUserId, kind, payload, before, summary, status, createdAt and expiresAt.

## Proposed enforcement

1. Preview returns a same-origin approval-page URL containing only the opaque change ID (not a bearer token, business payload, or secret). GET is read-only, no caching, no third-party assets; require a human-authenticated session before displaying any preview. Route under /portal if using existing scoped session, or use isolated reauthentication. Verify actual admin identity via portalUserDirectory; re-check active status and grant ownership on each request. No MCP bearer authentication on the approval-writing endpoint. Never request credentials in chat.
2. Render exact server-loaded action, targets, quantities, notes, recipients and before/after where applicable; escape all HTML. Human approves by POST, same-origin CSRF validation plus one-time challenge bound to session, preview and expiry; explicitly reject cross-origin and replay. Reauthenticate the owning active admin (not a supplied name or assistant-supplied checkbox). Reject any unsupported change kind or incomplete presentation rather than approving a vague summary. Apply rate limits; no credentials, tokens, raw payloads or challenge values in logs.
3. Add separate additive McpHumanApproval table (unique changeId, approverPortalUserId, grantId, versioned digest, approvedAt, expiresAt, consumedAt, revokedAt; relation to pending change). No destructive migration, no auto-approval or backfill. Use database transaction and lock the pending row while verifying it is still pending, the grant and actor are active, the exact digest matches the rendered preview, and both expiry times are valid at DB time. Insert once, record only through the human route. Cancel/revoke races use the same row-lock order.
4. At confirm_change: within a single database transaction lock pending row and approval row, recheck matching actor/grant, live grant, status, digest, expiry (database clock after lock), unrevoked and unconsumed approval; claim pending -> executing and consume approval atomically. Missing or mismatched approval fails closed. Existing done result can be read without re-executing. No fallback to model assertion or an environment flag that silently bypasses approval. Keep existing interactive production code unchanged until explicit rollout.
5. Execution must also verify current business snapshot under transaction/row locks; approval of an old preview is not approval of changed data. Multi-size order and multi-field updates require all-or-nothing changes. If external calls or completion recording fail, keep an explicit reconciliation-required state; do not retry ambiguous writes. Separate failure-before-write from unknown outcome. No automatic inventory or advertising actions.
6. Read-only autonomous grants remain preferred. Production activation requires verified backup and restore, reviewed additive migration, explicit deployment approval, and test of existing interactive order and messaging workflows. Rollback must not resurrect consumed approval or allow unapproved writes; disable writes if enforcement cannot operate.

## Verification matrix (before activation)

- Digest stability under key reordering; reject missing fields; changes to actor, grant, kind, ID, payload, previous values, summary, expiry or array order invalidate binding. This commit adds a pure digest prototype and unit tests only. A digest is NOT a signature or authorization; it must be stored by an independently authenticated human-only route and verified against DB records.
- Real HTTP tests with synthetic users: unauthenticated and bearer-only rejected; staff/nonowner/inactive/revoked grant rejected; CSRF and replay rejected; correct active owner sees exact escaped preview; cancel does not approve.
- Disposable PostgreSQL: no approval, expired, tampered, revoked, cross-grant/actor, changed payload, duplicate approval, cancellation and 20 concurrent confirm attempts. One approval consumed at most once; no business writes in denied cases. Confirm against changed business snapshot fails.
- Test rollback on partial size changes and errors after actual write; demonstrate safe reconciliation status and no automatic retry. Verify all existing read and messaging regressions plus build and typecheck.
- No real staff messages, inventory or production writes in tests. Kat retains advertising control.
