import type { LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";

// The store's sales channels (publications) for the product editor's
// "Publishing" card.  GET /api/shopify-publications → { ok, publications:[{id,name}] }
// Needs the read_publications permission; without it returns ok:false so the
// editor can say "needs permission" instead of breaking.
export const loader = async ({ request }: LoaderFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const session = await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null);
  if (!session?.shop || !session.accessToken) return Response.json({ ok: false, error: "no_session", publications: [] });
  try {
    const res = await fetch(`https://${session.shop}/admin/api/2025-10/graphql.json`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": session.accessToken },
      body: JSON.stringify({ query: `{ publications(first: 30) { nodes { id name } } }` }),
    });
    const json = (await res.json()) as { data?: { publications?: { nodes?: Array<{ id: string; name: string }> } }; errors?: unknown };
    const nodes = json?.data?.publications?.nodes;
    if (!nodes) return Response.json({ ok: false, error: "needs_permission", publications: [] });
    return Response.json({ ok: true, publications: nodes.map((p) => ({ id: String(p.id), name: String(p.name ?? "") })) });
  } catch {
    return Response.json({ ok: false, error: "failed", publications: [] });
  }
};
