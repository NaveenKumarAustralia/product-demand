import type { LoaderFunctionArgs } from "react-router";
import { authenticate } from "../shopify.server";

const respond = (body: object, status = 200) =>
  Response.json(body, { status, headers: { "Cache-Control": "no-store" } });

// Diagnostic only: authenticate the requesting Shopify Admin session.
// Never select an arbitrary stored shop/token or expose raw session/error objects.
export const loader = async ({ request }: LoaderFunctionArgs) => {
  if (!/^Bearer [^\s]+$/i.test(request.headers.get("authorization") ?? "")) {
    return respond({ error: "Unauthorized" }, 401);
  }

  const context = await authenticate.admin(request).catch(() => null);
  if (!context) return respond({ error: "Unauthorized" }, 401);

  const query = new URL(request.url).searchParams.get("q") ?? "test";
  if (query.length > 200) return respond({ error: "Query too long" }, 400);

  try {
    const response = await context.admin.graphql(
      `#graphql
      query DebugProducts($query: String!) {
        products(first: 5, query: $query) {
          edges { node { title } }
        }
      }`,
      { variables: { query } },
    );
    const payload: unknown = await response.json();
    const result = payload as {
      data?: { products?: { edges?: Array<{ node?: { title?: unknown } }> } };
      errors?: unknown;
    } | null;
    if (!response.ok || !result?.data || result.errors) {
      return respond({ error: "Shopify diagnostic unavailable" }, 502);
    }
    const products = (result.data.products?.edges ?? [])
      .map(edge => edge.node?.title)
      .filter((title): title is string => typeof title === "string");
    return respond({ step: "authenticated.admin", shop: context.session.shop, query, products });
  } catch {
    return respond({ error: "Shopify diagnostic unavailable" }, 502);
  }
};
