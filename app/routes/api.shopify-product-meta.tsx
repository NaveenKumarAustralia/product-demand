import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import prisma from "../db.server";

// Lists the distinct product TYPES (or TAGS) that already exist in the store,
// so the UI can offer an autocomplete/picker instead of free-typing.
//   /api/shopify-product-meta            → { types: string[] }
//   /api/shopify-product-meta?kind=tags  → { tags: string[] }
// Both are root StringConnection queries in the Admin API (each node is a
// plain string). Cached briefly so repeated opens don't re-hit Shopify.

let cache: { types?: { at: number; values: string[] }; tags?: { at: number; values: string[] } } = {};
const TTL_MS = 5 * 60 * 1000;

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const kind = new URL(request.url).searchParams.get("kind") === "tags" ? "tags" : "types";
  const cached = cache[kind];
  if (cached && Date.now() - cached.at < TTL_MS) {
    return Response.json({ [kind]: cached.values });
  }

  const session = await prisma.session.findFirst({
    where: { accessToken: { not: "" } },
    orderBy: { isOnline: "asc" },
  }).catch(() => null);
  if (!session?.shop || !session.accessToken) {
    return Response.json({ [kind]: [], error: "no_session" });
  }

  const field = kind === "tags" ? "productTags" : "productTypes";
  // Page through ALL values (250 per page) — a single page cut tags off
  // alphabetically (e.g. nothing after "Blythe Dress").
  const gql = `#graphql
    query ProductMeta($after: String) {
      ${field}(first: 250, after: $after) { nodes pageInfo { hasNextPage endCursor } }
    }
  `;

  let values: string[] = [];
  try {
    let after: string | null = null;
    for (let page = 0; page < 40; page++) {
      const res = await fetch(`https://${session.shop}/admin/api/2025-10/graphql.json`, {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": session.accessToken },
        body: JSON.stringify({ query: gql, variables: { after } }),
      });
      if (!res.ok) break;
      const json = await res.json() as { data?: Record<string, { nodes?: unknown[]; pageInfo?: { hasNextPage?: boolean; endCursor?: string | null } }> };
      const conn = json?.data?.[field];
      values.push(...((conn?.nodes ?? []) as unknown[]).map((n) => String(n)).filter((s) => s.trim().length > 0));
      if (!conn?.pageInfo?.hasNextPage || !conn.pageInfo.endCursor) break;
      after = conn.pageInfo.endCursor;
    }
    values = Array.from(new Set(values));
    values.sort((a, b) => a.localeCompare(b));
    if (values.length) cache = { ...cache, [kind]: { at: Date.now(), values } };
  } catch (e) {
    console.warn("[api.shopify-product-meta] graphql failed:", e);
  }

  return Response.json({ [kind]: values });
};
