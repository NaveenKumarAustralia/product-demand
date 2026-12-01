import type { ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";

// Auto-pick complementary products for the product editor.
//   POST /api/complementary-suggest  JSON { productId?, style, description }
//   → { ok, products: [{ id, title, why }] }
// 1) Same style in other prints: ACTIVE + in stock, most stock first (2).
// 2) Products linked in the description (/products/<handle>), and for linked
//    collections (/collections/<handle>) the best-selling ACTIVE in-stock item.
const API = "2025-10";
type P = { id: string; title: string; status?: string; totalInventory?: number | null };

export const action = async ({ request }: ActionFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const body = (await request.json().catch(() => ({}))) as { productId?: string; style?: string; description?: string };
  const session = await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null);
  if (!session?.shop || !session.accessToken) return Response.json({ ok: false, error: "no_session", products: [] });
  const gql = async (query: string, variables: Record<string, unknown> = {}) => {
    const r = await fetch(`https://${session.shop}/admin/api/${API}/graphql.json`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": session.accessToken },
      body: JSON.stringify({ query, variables }),
    });
    return r.json() as Promise<any>;
  };
  const selfId = String(body.productId ?? "");
  const usable = (p: P) => p.id && p.id !== selfId && String(p.status ?? "").toUpperCase() === "ACTIVE" && (p.totalInventory ?? 0) > 0;
  const out: Array<{ id: string; title: string; why: string }> = [];
  const add = (p: P, why: string) => { if (!out.some((x) => x.id === p.id)) out.push({ id: p.id, title: p.title, why }); };
  const esc = (s: string) => s.replace(/["\\]/g, "");

  try {
    // 1) Same style, other prints.
    const style = String(body.style ?? "").trim();
    if (style) {
      const j = await gql(`query($q: String!) { products(first: 50, query: $q) { nodes { id title status totalInventory } } }`,
        { q: `status:active AND (tag:"${esc(style)}" OR title:"${esc(style)}*")` });
      const list: P[] = (j?.data?.products?.nodes ?? []).filter(usable)
        .sort((a: P, b: P) => (b.totalInventory ?? 0) - (a.totalInventory ?? 0));
      for (const p of list.slice(0, 2)) add(p, `Same style (${style})`);
    }

    // 2) Links in the description.
    const html = String(body.description ?? "");
    const productHandles = new Set<string>();
    const collectionHandles = new Set<string>();
    for (const m of html.matchAll(/href="([^"]+)"/gi)) {
      const url = m[1];
      const ph = url.match(/\/products\/([a-z0-9-]+)/i);
      const ch = url.match(/\/collections\/([a-z0-9-]+)(?!\/products)/i);
      if (ph) productHandles.add(ph[1].toLowerCase());
      else if (ch) collectionHandles.add(ch[1].toLowerCase());
    }
    for (const h of Array.from(productHandles).slice(0, 4)) {
      const j = await gql(`query($q: String!) { products(first: 1, query: $q) { nodes { id title status totalInventory } } }`, { q: `handle:${esc(h)}` });
      const p: P | undefined = j?.data?.products?.nodes?.[0];
      if (p && usable(p)) add(p, "Linked in description");
    }
    for (const h of Array.from(collectionHandles).slice(0, 4)) {
      const j = await gql(`query($h: String!) { collectionByHandle(handle: $h) { title products(first: 25, sortKey: BEST_SELLING) { nodes { id title status totalInventory } } } }`, { h });
      const c = j?.data?.collectionByHandle;
      const p: P | undefined = (c?.products?.nodes ?? []).find(usable);
      if (p) add(p, `From linked collection ${c?.title ?? h}`);
    }
    return Response.json({ ok: true, products: out.slice(0, 6) });
  } catch {
    return Response.json({ ok: false, error: "failed", products: out });
  }
};
