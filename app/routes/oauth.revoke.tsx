import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import { NO_STORE, preflight } from "../mcp/http.server";
import { revokeToken } from "../mcp/oauth-core";
import { prismaOAuthStore } from "../mcp/oauth-store.server";

// Token revocation (RFC 7009). Revoking either token ends the whole connection.
export const loader = async ({ request }: LoaderFunctionArgs) => (request.method === "OPTIONS" ? preflight() : new Response(null, { status: 405 }));

export const action = async ({ request }: ActionFunctionArgs) => {
  if (request.method === "OPTIONS") return preflight();
  const form = new URLSearchParams(await request.text());
  try {
    await revokeToken(prismaOAuthStore, form.get("token") ?? "");
  } catch {
    // RFC 7009: a 503 means the client must assume the token still exists.
    // Do not leak submitted tokens or database error details.
    console.error("OAuth revocation failed; retry required");
    return new Response(null, { status: 503, headers: { ...NO_STORE, "Retry-After": "5" } });
  }
  return new Response(null, { status: 200, headers: NO_STORE });
};
