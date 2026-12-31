import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import prisma from "../db.server";
import { productGroupInfo, realProductGid, rowNumericKey, salesRowKey } from "../variant-group";

// Per-variant, per-country units sold for one product over a date range, for the
// Reorder Planner's expanded breakdown. Uses ShopifyQL (same as the dashboard),
// fetched on demand when a product row is expanded so nothing hangs.
// Response: { ok, rows: [{ variant, country, units }] }.
//
// Re-opening the same product used to run the same ShopifyQL query every time.
// Keep a short-lived in-process cache so normal expand/collapse/reload usage
// doesn't repeatedly call Shopify for identical historical report data.
type CountrySalesRow = { variant: string; country: string; units: number };
type CacheEntry = { expiresAt: number; rows: CountrySalesRow[] };
const COUNTRY_SALES_CACHE_TTL_MS = 10 * 60 * 1000;
const COUNTRY_SALES_CACHE_MAX = 250;
const countrySalesCache = new Map<string, CacheEntry>();

function getCachedRows(key: string): CountrySalesRow[] | null {
  const entry = countrySalesCache.get(key);
  if (!entry) return null;
  if (entry.expiresAt <= Date.now()) {
    countrySalesCache.delete(key);
    return null;
  }
  return entry.rows;
}

function setCachedRows(key: string, rows: CountrySalesRow[]) {
  // Bound the cache so a long-running Railway process can't grow indefinitely.
  if (countrySalesCache.size >= COUNTRY_SALES_CACHE_MAX) {
    const oldestKey = countrySalesCache.keys().next().value as string | undefined;
    if (oldestKey) countrySalesCache.delete(oldestKey);
  }
  countrySalesCache.set(key, { expiresAt: Date.now() + COUNTRY_SALES_CACHE_TTL_MS, rows });
}

async function runShopifyQL(shop: string, token: string, shopifyql: string): Promise<Array<Record<string, string>>> {
  const graphql = `{ shopifyqlQuery(query: ${JSON.stringify(shopifyql)}) { tableData { columns { name } rows } parseErrors } }`;
  const res = await fetch(`https://${shop}/admin/api/unstable/graphql.json`, {
    method: "POST",
    headers: { "X-Shopify-Access-Token": token, "Content-Type": "application/json" },
    body: JSON.stringify({ query: graphql }),
  });
  if (!res.ok) throw new Error(`ShopifyQL HTTP ${res.status}`);
  const json = await res.json() as { data?: { shopifyqlQuery?: { tableData?: { columns?: Array<{ name: string }>; rows?: unknown[] }; parseErrors?: unknown[] } } };
  const result = json.data?.shopifyqlQuery;
  if (result?.parseErrors?.length) throw new Error(`ShopifyQL parse error: ${JSON.stringify(result.parseErrors)}`);
  const cols = (result?.tableData?.columns ?? []).map((c) => c.name);
  const rows = result?.tableData?.rows ?? [];
  return rows.map((row) => {
    const obj: Record<string, string> = {};
    if (Array.isArray(row)) cols.forEach((name, i) => { obj[name] = String((row as unknown[])[i] ?? ""); });
    else Object.assign(obj, row as Record<string, string>);
    return obj;
  });
}

// Length option info for one product (empty map when it has none).
async function lengthGroupsFor(shop: string, token: string, numeric: string): Promise<Map<string, { def: string | null; values: string[] }>> {
  const out = new Map<string, { def: string | null; values: string[] }>();
  try {
    const res = await fetch(`https://${shop}/admin/api/2025-10/graphql.json`, {
      method: "POST",
      headers: { "X-Shopify-Access-Token": token, "Content-Type": "application/json" },
      body: JSON.stringify({ query: `query($id:ID!){ product(id:$id){ options { name optionValues { name } } } }`, variables: { id: `gid://shopify/Product/${numeric}` } }),
    });
    const json = await res.json() as { data?: { product?: { options?: Array<{ name?: string; optionValues?: Array<{ name?: string }> }> } } };
    const info = productGroupInfo(json.data?.product?.options);
    if (info) out.set(numeric, info);
  } catch { /* no split on failure: product-level rows as before */ }
  return out;
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const url = new URL(request.url);
  const productId = (url.searchParams.get("productId") ?? "").trim();
  const since = (url.searchParams.get("since") ?? "").trim();
  const until = (url.searchParams.get("until") ?? "").trim();
  if (!productId || !since || !until) return Response.json({ ok: false, rows: [] });

  const session = await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null);
  if (!session?.shop || !session.accessToken) return Response.json({ ok: false, rows: [], error: "no_session" });

  // Length rows ("…#length=Tall"): query the real product, keep only that length.
  const rowKey = rowNumericKey(productId);
  const numeric = realProductGid(productId).replace(/[^0-9]/g, "");
  if (!numeric) return Response.json({ ok: true, rows: [] });

  const cacheKey = `${session.shop}:${rowKey}:${since}:${until}`;
  const cachedRows = getCachedRows(cacheKey);
  if (cachedRows) {
    return Response.json(
      { ok: true, rows: cachedRows, cached: true },
      { headers: { "Cache-Control": "private, max-age=60" } },
    );
  }

  try {
    const rows = await runShopifyQL(
      session.shop, session.accessToken,
      `FROM sales SHOW net_items_sold WHERE product_id = ${numeric} GROUP BY product_variant_title, shipping_country SINCE ${since} UNTIL ${until}`,
    );
    const groups = await lengthGroupsFor(session.shop, session.accessToken, numeric);
    const out: CountrySalesRow[] = rows
      .map((r) => {
        const split = salesRowKey(numeric, (r.product_variant_title || "").trim(), groups);
        return {
          key: split.key,
          variant: split.size,
          country: (r.shipping_country || "Unknown").trim() || "Unknown",
          units: Math.max(0, parseInt(r.net_items_sold || "0", 10) || 0),
        };
      })
      .filter((r) => r.units > 0 && r.key === rowKey)
      .map(({ key: _k, ...rest }) => rest);
    setCachedRows(cacheKey, out);
    return Response.json(
      { ok: true, rows: out, cached: false },
      { headers: { "Cache-Control": "private, max-age=60" } },
    );
  } catch (e) {
    console.warn("[reorder-country-sales]", e);
    return Response.json({ ok: false, rows: [], error: "unavailable" });
  }
};
