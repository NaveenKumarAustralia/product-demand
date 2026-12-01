import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";

// Style-tag audit for Judge.me tag-based (dynamic) review groups.
// A product's STYLE tag is a 2+ word tag its title starts with ("Frankie Dress"
// for "Frankie Dress Nila"). Judge.me dynamic groups use one tag per group, so
// every print of a style needs that tag to share reviews automatically.
//   GET  /api/style-tag-audit → { styles, withTag, fixable:[{id,title,style}], unknown:[{id,title}] }
//   POST JSON { ids: string[] } → adds each product's detected style tag (tagsAdd)
const API = "2025-10";
type Prod = { id: string; title: string; tags: string[] };

async function shopSession() {
  return prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null);
}
async function gql(shop: string, token: string, query: string, variables: Record<string, unknown> = {}) {
  const r = await fetch(`https://${shop}/admin/api/${API}/graphql.json`, { method: "POST", headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token }, body: JSON.stringify({ query, variables }) });
  return r.json() as Promise<any>;
}
async function loadActive(shop: string, token: string): Promise<Prod[]> {
  const out: Prod[] = [];
  let after: string | null = null;
  for (let i = 0; i < 40; i++) {
    const j: any = await gql(shop, token, `query($after: String) { products(first: 250, after: $after, query: "status:active") { pageInfo { hasNextPage endCursor } nodes { id title tags } } }`, { after });
    for (const n of j?.data?.products?.nodes ?? []) out.push({ id: String(n.id), title: String(n.title ?? ""), tags: (n.tags ?? []).map(String) });
    const pi = j?.data?.products?.pageInfo;
    if (!pi?.hasNextPage) break;
    after = pi.endCursor;
  }
  return out;
}
const styleTagOf = (p: Prod) => {
  const t = p.title.toLowerCase();
  return p.tags.filter((g) => g.trim().split(/\s+/).length >= 2 && t.startsWith(g.trim().toLowerCase() + " ")).sort((a, b) => b.length - a.length)[0] ?? "";
};
function audit(prods: Prod[]) {
  const styles = new Map<string, string>(); // lower → as written
  for (const p of prods) { const s = styleTagOf(p); if (s) styles.set(s.toLowerCase(), s.trim()); }
  const styleList = Array.from(styles.values()).sort((a, b) => b.length - a.length);
  let withTag = 0;
  const fixable: Array<{ id: string; title: string; style: string }> = [];
  const unknown: Array<{ id: string; title: string }> = [];
  for (const p of prods) {
    if (styleTagOf(p)) { withTag++; continue; }
    const t = p.title.toLowerCase();
    const s = styleList.find((x) => t.startsWith(x.toLowerCase() + " "));
    if (s) fixable.push({ id: p.id, title: p.title, style: s });
    else unknown.push({ id: p.id, title: p.title });
  }
  return { styles: styleList.length, withTag, fixable, unknown };
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const s = await shopSession();
  if (!s?.shop || !s.accessToken) return Response.json({ ok: false, error: "no_session" });
  const prods = await loadActive(s.shop, s.accessToken);
  return Response.json({ ok: true, total: prods.length, ...audit(prods) });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const s = await shopSession();
  if (!s?.shop || !s.accessToken) return Response.json({ ok: false, error: "no_session" });
  const body = (await request.json().catch(() => ({}))) as { ids?: string[] };
  const want = new Set((body.ids ?? []).map(String));
  if (!want.size) return Response.json({ ok: false, error: "no ids" });
  const { fixable } = audit(await loadActive(s.shop, s.accessToken));
  let added = 0; const errors: string[] = [];
  for (const f of fixable.filter((x) => want.has(x.id))) {
    const j = await gql(s.shop, s.accessToken, `mutation($id: ID!, $tags: [String!]!) { tagsAdd(id: $id, tags: $tags) { userErrors { message } } }`, { id: f.id, tags: [f.style] });
    const ue = j?.data?.tagsAdd?.userErrors ?? [];
    if (ue.length || j?.errors) errors.push(`${f.title}: ${ue[0]?.message ?? "error"}`); else added++;
  }
  return Response.json({ ok: true, added, errors });
};
