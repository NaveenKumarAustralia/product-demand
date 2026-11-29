// Real built HTTP routes + real Prisma store. No production database or remote requests.
import assert from "node:assert/strict";
import test from "node:test";
import { randomBytes, createHash } from "node:crypto";

const dbUrl = "postgresql://mcp_test:mcp_test@127.0.0.1:5432/mcp_audit_test?schema=mcp_http_test";
if (process.env.CI !== "true" || process.env.MCP_DISPOSABLE_DB !== "yes" ||
    process.env.DATABASE_URL !== dbUrl || process.env.SHOPIFY_API_KEY !== "synthetic-ci-key" ||
    process.env.SHOPIFY_API_SECRET !== "synthetic-ci-secret" ||
    process.env.SHOPIFY_APP_URL !== "http://localhost:3000" || process.env.PORTAL_BACKGROUND_JOBS !== "off") {
  throw new Error("Refusing HTTP regression outside disposable CI");
}
const { PrismaClient } = await import("@prisma/client");
const { default: bcrypt } = await import("bcryptjs");
const { createRequestHandler } = await import("react-router");
const build = await import("../build/server/index.js");
const handle = createRequestHandler(build, "production");
const db = new PrismaClient({ datasourceUrl: dbUrl });
const origin = "http://localhost:3000";
const redirect = "https://chatgpt.com/connector_platform_oauth_redirect";
const userKey = "supplier-portal-users-v1";
const hash = s => createHash("sha256").update(s).digest("hex");

async function post(path, body, bearer) {
  const headers = new Headers();
  headers.set("content-type", body instanceof URLSearchParams ? "application/x-www-form-urlencoded" : "application/json");
  if (bearer) headers.set("authorization", "Bearer " + bearer);
  // Call the actual built React Router request handler; no outgoing network or redirects.
  return handle(new Request(origin + path, {
    method: "POST", headers,
    body: body instanceof URLSearchParams ? body : JSON.stringify(body)
  }));
}
async function rpc(method, params, bearer) {
  return post("/mcp", { jsonrpc: "2.0", id: 1, method, params }, bearer);
}
async function call(name, args, bearer) {
  const res = await rpc("tools/call", { name, arguments: args }, bearer);
  assert.equal(res.status, 200, "expected JSON-RPC response");
  const payload = await res.json();
  assert.ok(payload.result, "expected tool result");
  return payload.result;
}
async function refresh(client, token, scope) {
  return post("/oauth/token", new URLSearchParams({
    grant_type: "refresh_token", client_id: client, refresh_token: token,
    ...(scope ? { scope } : {})
  }));
}
async function connect(username, password) {
  const registered = await post("/oauth/register", {
    redirect_uris: [redirect], client_name: "Synthetic CI client", token_endpoint_auth_method: "none"
  });
  assert.equal(registered.status, 201);
  const { client_id: client } = await registered.json();
  const verifier = randomBytes(32).toString("base64url");
  const form = new URLSearchParams({
    response_type: "code", client_id: client, redirect_uri: redirect,
    code_challenge: createHash("sha256").update(verifier).digest("base64url"),
    code_challenge_method: "S256", state: "synthetic-state",
    scope: "portal:read portal:write", username, password, decision: "approve"
  });
  const approved = await post("/oauth/authorize", form);
  if (username !== "Synthetic Admin") {
    assert.equal(approved.status, 200, "non-admin must not be redirected with a code");
    assert.equal(approved.headers.has("location"), false);
    return null;
  }
  assert.equal(approved.status, 303);
  const location = new URL(approved.headers.get("location"));
  assert.equal(location.origin, "https://chatgpt.com");
  assert.equal(location.searchParams.get("state"), "synthetic-state");
  const code = location.searchParams.get("code");
  assert.ok(code);
  const request = new URLSearchParams({
    grant_type: "authorization_code", client_id: client, code,
    code_verifier: verifier, redirect_uri: redirect
  });
  const exchanged = await post("/oauth/token", request);
  assert.equal(exchanged.status, 200);
  const tokens = await exchanged.json();
  assert.equal(tokens.scope, "portal:read portal:write");
  assert.equal((await post("/oauth/token", request)).status, 400, "code replay");
  return { client, tokens };
}

test("built OAuth/MCP routes enforce real DB grant scope, revocation, replay and active admin", { timeout: 60000 }, async () => {
  try {
    assert.equal(await db.portalSetting.count(), 0, "expected fresh isolated schema");
    assert.equal(await db.mcpOAuthToken.count(), 0);
    assert.equal(await db.mcpPendingChange.count(), 0);
    assert.equal(await db.portalMessage.count(), 0);
    const password = randomBytes(24).toString("hex");
    const passwordHash = await bcrypt.hash(password, 4);
    const users = [
      { id: "ci-admin", name: "Synthetic Admin", role: "admin", active: true, passwordHash },
      { id: "ci-staff", name: "Synthetic Staff", role: "user", active: true, passwordHash }
    ];
    await db.portalSetting.create({ data: { key: userKey, value: users } });
    assert.equal((await rpc("tools/list", {}, null)).status, 401);
    await connect("Synthetic Staff", password);
    assert.equal(await db.mcpOAuthToken.count(), 0);
    const { client, tokens } = await connect("Synthetic Admin", password);
    const listed = await rpc("tools/list", {}, tokens.access_token);
    assert.equal(listed.status, 200);
    const { result } = await listed.json();
    assert.ok(result.tools.some(t => t.name === "list_staff_users"));
    assert.ok(result.tools.some(t => t.name === "preview_send_staff_message"));
    const staff = await call("list_staff_users", {}, tokens.access_token);
    assert.equal(staff.isError, false);
    assert.ok(staff.structuredContent.staff.some(u => u.id === "ci-staff"));
    assert.ok(staff.structuredContent.staff.every(u => Object.keys(u).every(k => ["id","name"].includes(k))));
    const args = { to: ["ci-staff"], message: "Synthetic only", order_id: 2147483647 };
    const write = await call("preview_send_staff_message", args, tokens.access_token);
    assert.equal(write.isError, true);
    assert.match(write.structuredContent.error, /not found/i);
    const narrowed = await refresh(client, tokens.refresh_token, "portal:read");
    assert.equal(narrowed.status, 200);
    const read = await narrowed.json();
    assert.equal(read.scope, "portal:read");
    assert.equal((await rpc("tools/list", {}, tokens.access_token)).status, 401);
    assert.equal((await call("list_staff_users", {}, read.access_token)).isError, false);
    for (const name of ["preview_send_staff_message", "preview_staff_thread_reply",
      "preview_create_production_order", "confirm_change", "cancel_change"]) {
      const denied = await call(name, {}, read.access_token);
      assert.equal(denied.isError, true, name);
      assert.match(denied.structuredContent.error, /lacks the portal:write permission/, name);
    }
    assert.equal((await refresh(client, read.refresh_token, "portal:read portal:write")).status, 400);
    assert.equal((await rpc("tools/list", {}, read.access_token)).status, 200);
    // Inject a real database revocation failure, only in this disposable schema.
    await db.$executeRawUnsafe(`CREATE FUNCTION mcp_http_test.reject_test_revocation()
      RETURNS trigger LANGUAGE plpgsql AS 'BEGIN
        RAISE EXCEPTION ''synthetic revocation failure'';
      END;'`);
    try {
      await db.$executeRawUnsafe(`CREATE TRIGGER reject_test_revocation
        BEFORE UPDATE OF "revokedAt" ON mcp_http_test."McpOAuthToken"
        FOR EACH ROW EXECUTE FUNCTION mcp_http_test.reject_test_revocation()`);
      try {
        const failed = await post("/oauth/revoke", new URLSearchParams({ token: tokens.access_token }));
        assert.equal(failed.status, 503, "failed revocation must not report success");
        assert.equal(failed.headers.get("cache-control"), "no-store");
        assert.equal(failed.headers.get("retry-after"), "5");
        assert.equal(await failed.text(), "", "no internal details leaked");
        assert.equal((await rpc("tools/list", {}, read.access_token)).status, 200,
          "failed revocation rolled back; client must assume token remains active");
        assert.equal(await db.mcpOAuthToken.count({ where: { clientId: client, revokedAt: { not: null } } }), 0);
      } finally {
        await db.$executeRawUnsafe(`DROP TRIGGER reject_test_revocation ON mcp_http_test."McpOAuthToken"`);
      }
    } finally {
      await db.$executeRawUnsafe(`DROP FUNCTION mcp_http_test.reject_test_revocation()`);
    }
    assert.equal((await post("/oauth/revoke", new URLSearchParams({ token: "unknown-synthetic-token" }))).status, 200,
      "RFC 7009 unknown tokens remain idempotent");
    const revoked = await post("/oauth/revoke", new URLSearchParams({ token: tokens.access_token }));
    assert.equal(revoked.status, 200);
    assert.equal((await rpc("tools/list", {}, read.access_token)).status, 401);
    assert.equal((await refresh(client, read.refresh_token)).status, 400);
    const rows = await db.mcpOAuthToken.findMany({ where: { clientId: client } });
    assert.equal(rows.length, 2);
    assert.ok(rows.every(r => r.revokedAt !== null));
    assert.ok(rows.some(r => r.accessTokenHash === hash(tokens.access_token)));
    assert.ok(rows.some(r => r.refreshTokenHash === hash(read.refresh_token)));
    assert.ok(rows.every(r => /^[a-f0-9]{64}$/.test(r.accessTokenHash) && /^[a-f0-9]{64}$/.test(r.refreshTokenHash)));
    const second = await connect("Synthetic Admin", password);
    const rotated = await refresh(second.client, second.tokens.refresh_token);
    assert.equal(rotated.status, 200);
    const successor = await rotated.json();
    assert.equal((await refresh(second.client, second.tokens.refresh_token)).status, 400);
    assert.equal((await rpc("tools/list", {}, successor.access_token)).status, 401);
    const third = await connect("Synthetic Admin", password);
    await db.portalSetting.update({ where: { key: userKey }, data: { value: users.map(u => u.id === "ci-admin" ? { ...u, role: "user" } : u) } });
    assert.equal((await rpc("tools/list", {}, third.tokens.access_token)).status, 401);
    assert.equal((await refresh(third.client, third.tokens.refresh_token)).status, 400);
    assert.equal(await db.mcpPendingChange.count(), 0, "no pending business changes");
    assert.equal(await db.portalMessage.count(), 0, "no staff messages");
  } finally {
    await db.$disconnect();
  }
});
