import prisma from "./db.server";

// Stitching ₹/piece for a product title — factory tailors (in-house) and
// fabricators (outside) — for the FO Stitching "give" popup (Koku 17 Dec 2026).
// Reads only style names + the two rates via jsonb (the product-info blob
// carries big images). Must match PRODUCT_INFO_KEY in portal._index.tsx.
const PRODUCT_INFO_KEY = "production-portal-product-info-v2";

export async function stitchRatesForTitle(title: string): Promise<{ style: string | null; inhouse: number | null; outside: number | null }> {
  const t = title.trim().toLowerCase().replace(/\s+/g, " ");
  if (!t) return { style: null, inhouse: null, outside: null };
  const rows = await prisma.$queryRawUnsafe<Array<{ styles: unknown; tso: unknown }>>(
    `SELECT
       (SELECT jsonb_agg(jsonb_build_object('id', s->'id', 'name', s->'name', 'sc', s->'stitchingCost', 'scf', s->'stitchingCostFabricator'))
          FROM jsonb_array_elements(value->'categories') cat, jsonb_array_elements(cat->'styles') s) AS styles,
       value->'titleStyleOverrides' AS tso
     FROM "PortalSetting" WHERE key = $1`,
    PRODUCT_INFO_KEY,
  ).catch(() => []);
  const styles = (Array.isArray(rows[0]?.styles) ? rows[0].styles : []) as Array<{ id?: unknown; name?: unknown; sc?: unknown; scf?: unknown }>;
  const tso = (rows[0]?.tso && typeof rows[0].tso === "object" ? rows[0].tso : {}) as Record<string, string>;
  const matches = (name: string) => {
    const n = name.trim().toLowerCase();
    if (!n) return false;
    const forms = [n, n.endsWith("s") ? n.slice(0, -1) : `${n}s`];
    return forms.some((f) => f && (t === f || t.startsWith(f + " ")));
  };
  let style = tso[t] ? styles.find((s) => String(s.id) === tso[t]) : undefined;
  if (!style) style = [...styles].sort((a, b) => String(b.name ?? "").length - String(a.name ?? "").length).find((s) => matches(String(s.name ?? "")));
  if (!style) return { style: null, inhouse: null, outside: null };
  const num = (v: unknown) => { const n = Number(v); return Number.isFinite(n) && n > 0 ? n : null; };
  const inhouse = num(style.sc);
  return { style: String(style.name ?? ""), inhouse, outside: num(style.scf) ?? inhouse };
}
