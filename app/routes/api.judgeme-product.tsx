import type { LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";

// Judge.me review stats for one product (product editor "Reviews" card).
//   GET /api/judgeme-product?handle=<shopify handle>
//   → { ok, reviews, rating, judgemeProductId } | { ok:false, error }
// Uses the JUDGEME_PRIVATE_API_TOKEN Railway variable (never sent to the browser).
export const loader = async ({ request }: LoaderFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const handle = new URL(request.url).searchParams.get("handle")?.trim() ?? "";
  if (!handle) return Response.json({ ok: false, error: "no_handle" });
  // Accept the name as it was added in Railway ("Judge-me-API-Private-tokan") too.
  const token = (process.env.JUDGEME_PRIVATE_API_TOKEN ?? process.env["Judge-me-API-Private-tokan"] ?? "").trim();
  if (!token) return Response.json({ ok: false, error: "no_token" });
  const session = await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" }, select: { shop: true } }).catch(() => null);
  const shop = session?.shop ?? "";
  if (!shop) return Response.json({ ok: false, error: "no_session" });
  const base = "https://judge.me/api/v1";
  const q = (extra: Record<string, string>) => new URLSearchParams({ api_token: token, shop_domain: shop, ...extra }).toString();
  try {
    const pr = await fetch(`${base}/products/-1?${q({ handle })}`, { signal: AbortSignal.timeout(10_000) });
    if (pr.status === 401 || pr.status === 403) return Response.json({ ok: false, error: "bad_token" });
    if (!pr.ok) return Response.json({ ok: true, reviews: 0, rating: null, judgemeProductId: null });
    const pj = (await pr.json()) as { product?: { id?: number } };
    const pid = pj?.product?.id;
    if (!pid) return Response.json({ ok: true, reviews: 0, rating: null, judgemeProductId: null });
    // Up to 100 published reviews → count + average rating.
    const rr = await fetch(`${base}/reviews?${q({ product_id: String(pid), per_page: "100", page: "1" })}`, { signal: AbortSignal.timeout(10_000) });
    const rj = rr.ok ? ((await rr.json()) as { reviews?: Array<{ rating?: number; published?: boolean; hidden?: boolean }> }) : { reviews: [] };
    const list = (rj.reviews ?? []).filter((r) => r.published !== false && !r.hidden && typeof r.rating === "number");
    const cr = await fetch(`${base}/reviews/count?${q({ product_id: String(pid) })}`, { signal: AbortSignal.timeout(10_000) }).catch(() => null);
    const count = cr && cr.ok ? Number(((await cr.json()) as { count?: number }).count ?? list.length) : list.length;
    const rating = list.length ? Math.round((list.reduce((a, r) => a + (r.rating ?? 0), 0) / list.length) * 10) / 10 : null;
    return Response.json({ ok: true, reviews: count, rating, judgemeProductId: pid });
  } catch {
    return Response.json({ ok: false, error: "failed" });
  }
};
