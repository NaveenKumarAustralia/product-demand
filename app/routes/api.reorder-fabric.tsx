import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import prisma from "../db.server";

// Reorder Planner fabric picker — a self-contained RESOURCE route returning raw
// JSON. (A POST to the /portal action via fetch() re-renders HTML instead of
// returning JSON, and importing the /portal route module here crashes at load,
// so this route reads the settings directly.) The matching logic MIRRORS
// buildFabricStockIndex + the fabric resolution in portal._index.tsx.
//
// GET ?title=<product title> → { ok, candidates, all, chosenKey, pinned }
// The remembered pick is WRITTEN by the /portal set_title_fabric_override action
// (that write persists even though its HTML response is ignored).

const FABRIC_MANUAL_SHEETS_KEY = "production-portal-fabric-manual-sheets-v1";
const PRODUCT_INFO_KEY = "production-portal-product-info-v2";
// Collections → which fabric each collection's print was attached to
// ({ [collectionId]: { [fabricNameLower]: fabricPickKey } }).
const COLLECTION_FABRIC_LINK_KEY = "collections-fabric-link-v1";
// "Remi Pants X" vs "Remi Pant X" are the same product (same as the FO).
const looseTitle = (t: string) => String(t ?? "").toLowerCase().replace(/\bpants\b/g, "pant").replace(/\s*-\s*/g, " - ").replace(/\s+/g, " ").trim();
// Base-fabric words in a collection's name ("Indienne 40x40", "Verdant Rayon").
const collectionTypeHints = (name: string): string[] => {
  const n = String(name ?? "").toLowerCase();
  const out: string[] = [];
  const m = n.match(/(\d{2})\s*[x\/]\s*(\d{2})/);
  if (m) out.push(`${m[1]}x${m[2]}`);
  for (const w of ["rayon", "voil", "corduroy", "velvet", "twill", "seersucker", "lattha", "sheeting"]) if (n.includes(w)) out.push(w);
  return out;
};
const COMBINED_FABRIC_ON_ORDER_GID = "759049382";
const HIDDEN_FABRIC_SHEET_NAMES = new Set(["new fabric on order", "fabric on order"]);
const normName = (name: string) => name.trim().toLowerCase().replace(/\s+/g, " ");

type RawSheet = { gid?: string; name?: string; kind?: string; headers?: unknown[]; rows?: unknown[][] };
type FabricEntry = { name: string; meters: number; sheetName: string; fabricType?: string; kind: "stock" | "order"; styleMeters?: Record<string, number> };

// Verbatim port of buildFabricStockIndex(portal._index) — one entry per fabric
// row in any stock / on-order sheet.
/** Key for one fabric on the Fabric-in-Stock page: sheet + name + fabric type.
 *  The page builds the same key per row to find its "N on order" chip. */
export function fabricTypedKey(sheetName: string, name: string, fabricType: string): string {
  const t = fabricType.trim().toLowerCase().replace(/\s+/g, " ");
  return `${sheetName.trim().toLowerCase()}::${name.trim().toLowerCase()}##${t}`;
}

function buildFabricStockIndex(sheets: Array<{ gid: string; kind: string; name: string; headers: string[]; rows: string[][] }>): FabricEntry[] {
  const out: FabricEntry[] = [];
  for (const sheet of sheets) {
    const isStock = sheet.kind === "stock" || sheet.kind === "simple-stock" || sheet.gid === COMBINED_FABRIC_ON_ORDER_GID;
    const isOrder = !isStock && (sheet.kind === "order" || sheet.kind === "wide-order");
    if (!isStock && !isOrder) continue;
    const nameIdx = sheet.headers.findIndex((h) => /^name$/i.test(h));
    const metersIdx = isStock
      ? sheet.headers.findIndex((h) => /meters?\s*in\s*stock|in\s*stock|meters?\s*available|^meters?$/i.test(h))
      : sheet.headers.findIndex((h) => /quantity\s*ordered|meters?\s*ordered/i.test(h));
    const productsIdx = isStock ? sheet.headers.findIndex((h) => /^products?$/i.test(h)) : -1;
    const fabricTypeIdx = sheet.headers.findIndex((h) => /^fabric\s*type$/i.test(h) || /^type$/i.test(h));
    if (nameIdx < 0) continue;
    for (const row of sheet.rows) {
      const name = (row[nameIdx] ?? "").trim();
      if (!name || name.length < 2) continue;
      const cleaned = metersIdx >= 0 ? (row[metersIdx] ?? "").toString().split(/[^0-9.]/)[0] : "";
      const m = Number(cleaned) || 0;
      if (!Number.isFinite(m)) continue;
      if (isOrder && m === 0) continue;
      let styleMeters: Record<string, number> | undefined;
      if (productsIdx >= 0) {
        try {
          const parsed = JSON.parse((row[productsIdx] ?? "").toString() || "{}");
          if (parsed && Array.isArray(parsed.styles)) {
            const map: Record<string, number> = {};
            for (const item of parsed.styles) {
              const styleId = String(item?.styleId ?? "").trim();
              const meters = Number(String(item?.meters ?? "").trim());
              if (styleId && Number.isFinite(meters) && meters > 0) map[styleId] = meters;
            }
            if (Object.keys(map).length) styleMeters = map;
          }
        } catch { /* legacy plain text — ignore */ }
      }
      const fabricType = fabricTypeIdx >= 0 ? (row[fabricTypeIdx] ?? "").toString().trim() : "";
      out.push({ name, meters: m, sheetName: sheet.name ?? "", fabricType: fabricType || undefined, kind: isStock ? "stock" : "order", styleMeters });
    }
  }
  return out;
}

type LoaderSheet = { gid: string; kind: string; name: string; headers: string[]; rows: string[][] };

function normalizeSheets(raw: unknown): LoaderSheet[] {
  if (!Array.isArray(raw)) return [];
  return (raw as RawSheet[]).map((s) => ({
    gid: String(s.gid ?? ""),
    kind: String(s.kind ?? "stock"),
    name: String(s.name ?? ""),
    headers: Array.isArray(s.headers) ? s.headers.map((h) => String(h ?? "")) : [],
    rows: Array.isArray(s.rows) ? s.rows.filter((r): r is unknown[] => Array.isArray(r)).map((r) => r.map((c) => String(c ?? ""))) : [],
  }));
}

// MUST match COMBINED_FABRIC_PAD_COLUMNS + isCombinedFabricSource + padCombinedFabricSheet
// in portal._index.tsx. The portal's Fabric-in-Stock view PADS every combined
// source sheet with these columns so a uniform set exists. Crucially the "On
// Order" tab (gid 759049382) stores a fabric's real on-hand meters in cells
// PAST its declared headers; padding exposes them as the "Meters in Stock"
// column. Without this the loader read 0 in stock for fabrics like "Plain 40x40
// Olive" (400 on-hand) while the portal correctly showed 400 — the ChatGPT/MCP
// vs portal mismatch. Order matters: appended columns become stable indices.
// Same loose matching as the portal (Koku 14 Dec 2026 — 'Deep lagon' vs 'Deep Lagoon', 'Tenzin Pant' vs 'Tenzin Pants').
function editDistanceAtMost1(a: string, b: string): boolean {
  if (a === b) return true;
  if (Math.abs(a.length - b.length) > 1) return false;
  let i = 0, j = 0, edits = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) { i++; j++; continue; }
    if (++edits > 1) return false;
    if (a.length > b.length) i++; else if (b.length > a.length) j++; else { i++; j++; }
  }
  return edits + (a.length - i) + (b.length - j) <= 1;
}
function fabricNameExactInTitle(titleLower: string, nameLower: string): boolean {
  const escaped = nameLower.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`\\b${escaped}\\b`, "i").test(titleLower);
}
function fabricNameLooseInTitle(titleLower: string, nameLower: string): boolean {
  const name = nameLower.trim().replace(/\s+/g, " ");
  if (name.replace(/\s/g, "").length < 6) return false;
  const words = titleLower.trim().split(/\s+/);
  const k = name.split(" ").length;
  for (let i = 0; i + k <= words.length; i++) {
    if (editDistanceAtMost1(words.slice(i, i + k).join(" "), name)) return true;
  }
  return false;
}
function styleNameMatchesTitle(titleLower: string, styleLower: string): boolean {
  const t = titleLower.trim(), n = styleLower.trim();
  if (!n) return false;
  const forms = [n, n.endsWith("s") ? n.slice(0, -1) : `${n}s`];
  return forms.some((f) => f && (t === f || t.startsWith(f + " ")));
}


const COMBINED_FABRIC_PAD_COLUMNS: Array<{ header: string; regex: RegExp }> = [
  { header: "Collection", regex: /^collection$/ },
  { header: "Cost per Meter", regex: /cost\s*per\s*meter|price\s*per\s*meter|^price$/ },
  { header: "Cut Pieces", regex: /^cut\s*pieces?$/ },
  { header: "Received / Date", regex: /received|^order\s*date$/ },
  { header: "Products", regex: /^products?$/ },
  { header: "Order Date", regex: /^order\s*date$/ },
  { header: "Meters in Stock", regex: /meters?\s*in\s*stock|meters?\s*available|^meters?$/ },
  { header: "Quantity Ordered", regex: /quantity\s*ordered/ },
];

function isCombinedFabricSource(sheet: LoaderSheet): boolean {
  if (HIDDEN_FABRIC_SHEET_NAMES.has(normName(sheet.name))) return false;
  if (sheet.gid === COMBINED_FABRIC_ON_ORDER_GID) return true;
  return sheet.kind === "stock" || sheet.kind === "simple-stock";
}

function padCombinedFabricSheet(sheet: LoaderSheet): LoaderSheet {
  const existing = sheet.headers.map((h) => h.trim().toLowerCase());
  const missing: string[] = [];
  for (const col of COMBINED_FABRIC_PAD_COLUMNS) {
    if (existing.some((h) => col.regex.test(h))) continue;
    missing.push(col.header);
  }
  if (!missing.length) return sheet;
  const newLength = sheet.headers.length + missing.length;
  const padRow = (row: string[]) => {
    if (row.length >= newLength) return row;
    const result = [...row];
    while (result.length < newLength) result.push("");
    return result;
  };
  return { ...sheet, headers: [...sheet.headers, ...missing], rows: sheet.rows.map(padRow) };
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const url = new URL(request.url);
  const title = (url.searchParams.get("title") ?? "").trim();
  // pending=1 → return per-fabric reserved + the list of on-order products
  // consuming each fabric (for the Fabric-in-Stock page click-through), instead
  // of the per-title candidate picker.
  const pendingMode = url.searchParams.get("pending") === "1";
  if (!title && !pendingMode) return Response.json({ ok: false, candidates: [], all: [] });
  const titleLower = title.toLowerCase();
  const keyFor = (sheetName: string, name: string) => `${sheetName.trim().toLowerCase()}::${name.trim().toLowerCase()}`;

  try {
    // Fabric sheets (small blob). Product-info: pull ONLY style id/name + the two
    // override maps via jsonb, so the 33MB image blob never crosses into JS.
    const [fabricRow, piRows, openOrders, collTitleRows, linkRow] = await Promise.all([
      prisma.portalSetting.findUnique({ where: { key: FABRIC_MANUAL_SHEETS_KEY }, select: { value: true } }),
      prisma.$queryRawUnsafe<Array<{ categories: unknown; tfo: unknown; tso: unknown }>>(
        `SELECT
           (SELECT jsonb_agg(jsonb_build_object('styles',
              COALESCE((SELECT jsonb_agg(jsonb_build_object('id', s->'id', 'name', s->'name', 'averageMeters', s->'averageMeters'))
                        FROM jsonb_array_elements(cat->'styles') s), '[]'::jsonb)))
            FROM jsonb_array_elements(value->'categories') cat) AS categories,
           value->'titleFabricOverrides' AS tfo,
           value->'titleStyleOverrides'  AS tso
         FROM "PortalSetting" WHERE key = $1`,
        PRODUCT_INFO_KEY,
      ).catch(() => []),
      // Open orders NOT yet cut (fabricConsumed=false) reserve fabric. on_order
      // orders reduce Available; once On Production they'll be deducted from
      // physical stock (Phase 4) and drop out of this set.
      prisma.supplierOrder.findMany({
        where: { status: "open", supplierStatus: "on_order", fabricConsumed: false },
        select: { productTitle: true, totalQty: true, lines: { select: { qtyOrdered: true } } },
      }).catch(() => [] as Array<{ productTitle: string; totalQty: number; lines: Array<{ qtyOrdered: number }> }>),
      // Every product name in every Collections sheet, with its collection — the
      // system already knows "Demi Top Indienne" was made in "Indienne 40x40".
      prisma.$queryRawUnsafe<Array<{ cid: number; cname: string; title: string }>>(
        `SELECT c.id AS cid, c.name AS cname, r->>'name' AS title
           FROM "Collection" c
           CROSS JOIN LATERAL jsonb_array_elements(CASE WHEN jsonb_typeof(c.rows::jsonb) = 'array' THEN c.rows::jsonb ELSE '[]'::jsonb END) r
          WHERE c.kind = 'collection' AND COALESCE(r->>'name', '') <> ''`,
      ).catch(() => [] as Array<{ cid: number; cname: string; title: string }>),
      prisma.portalSetting.findUnique({ where: { key: COLLECTION_FABRIC_LINK_KEY }, select: { value: true } }).catch(() => null),
    ]);

    const sheets = normalizeSheets(fabricRow?.value);
    // Pad the combined stock sources the SAME way the portal's Fabric-in-Stock
    // view does, so the On Order tab's on-hand meters (stored past its declared
    // headers) are read as "Meters in Stock" instead of 0.
    const stockSheets = sheets.filter(isCombinedFabricSource).map(padCombinedFabricSheet);
    const stockIndex = buildFabricStockIndex(stockSheets);

    // On-order meters, per fabric name + type. Read the order / wide-order sheets
    // AND the combined "On Order" sheet directly — buildFabricStockIndex forces
    // the combined gid to "stock" and only matches "…ordered" columns, so it
    // misses both the On Order tab's Quantity Ordered and the wide-order "Meters".
    // Keyed by name+type (not name alone) so a generic name like "Black", which
    // exists in many fabric types, doesn't show the same on-order on every one.
    const onOrderRowsByName = new Map<string, Array<{ type: string; meters: number }>>();
    for (const sheet of sheets) {
      const isOrderSheet = sheet.kind === "order" || sheet.kind === "wide-order" || sheet.gid === COMBINED_FABRIC_ON_ORDER_GID;
      if (!isOrderSheet) continue;
      const nameIdx = sheet.headers.findIndex((h) => /^name$/i.test(h));
      const qtyIdx = sheet.headers.findIndex((h) => /quantity\s*ordered|meters?\s*ordered|^meters?$/i.test(h));
      const typeIdx = sheet.headers.findIndex((h) => /^fabric\s*type$/i.test(h) || /^type$/i.test(h));
      if (nameIdx < 0 || qtyIdx < 0) continue;
      for (const row of sheet.rows) {
        const n = (row[nameIdx] ?? "").trim().toLowerCase();
        if (!n || n.length < 2) continue;
        const m = Number((row[qtyIdx] ?? "").toString().split(/[^0-9.]/)[0]) || 0;
        if (m <= 0) continue;
        const type = typeIdx >= 0 ? (row[typeIdx] ?? "").toString().trim() : "";
        const arr = onOrderRowsByName.get(n) ?? [];
        arr.push({ type, meters: m });
        onOrderRowsByName.set(n, arr);
      }
    }
    const normType = (t: string) => t.trim().toLowerCase().replace(/\s+/g, " ");
    const typesMatch = (a: string, b: string) => !a || !b || a === b || a.includes(b) || b.includes(a);
    const onOrderFor = (name: string, fabricType: string) => {
      const rows = onOrderRowsByName.get(name.trim().toLowerCase());
      if (!rows?.length) return 0;
      const ct = normType(fabricType);
      const matched = rows.filter((r) => typesMatch(normType(r.type), ct));
      // If nothing matched on type but there's only ONE distinct fabric type in
      // stock for this name, the on-order is unambiguous — count it all.
      return (matched.length ? matched : []).reduce((s, r) => s + r.meters, 0);
    };

    type Merged = { key: string; name: string; fabricType: string; inStock: number; onOrder: number; reserved: number; styleIds: Set<string>; styleMetersMap: Record<string, number> };
    const merged = new Map<string, Merged>();
    // One print can be stocked in several base fabrics on the same sheet (Verdant
    // in 60x60 AND in Rayon). Those are different fabrics: a style made in Rayon
    // must not reserve, or show against, the 60x60 row. So the fabric TYPE is
    // part of the key. Rows of the same name AND type still add together.
    // Saved fabric picks use the pricing key (sheet::name, then ::1, ::2 for
    // repeats), so remember which typed key each of those points at.
    const pickKeyToKey = new Map<string, string>();
    const pickOccurrences = new Map<string, number>();
    for (const e of stockIndex) {
      if (e.kind !== "stock") continue;
      const nameLower = e.name.trim().toLowerCase();
      if (!nameLower) continue;
      const baseKey = keyFor(e.sheetName, e.name);
      const key = fabricTypedKey(e.sheetName, e.name, e.fabricType ?? "");
      const occ = pickOccurrences.get(baseKey) ?? 0;
      pickOccurrences.set(baseKey, occ + 1);
      pickKeyToKey.set(occ === 0 ? baseKey : `${baseKey}::${occ}`, key);
      let c = merged.get(key);
      if (!c) { c = { key, name: e.name, fabricType: e.fabricType ?? "", inStock: 0, onOrder: 0, reserved: 0, styleIds: new Set(), styleMetersMap: {} }; merged.set(key, c); }
      if (!c.fabricType && e.fabricType) c.fabricType = e.fabricType;
      c.inStock += Number(e.meters) || 0;
      if (e.styleMeters) for (const [sid, m] of Object.entries(e.styleMeters)) { c.styleIds.add(sid); if (c.styleMetersMap[sid] == null) c.styleMetersMap[sid] = Number(m) || 0; }
    }
    // On-order per entry, matched by name + fabric type (now that type is final).
    for (const c of merged.values()) c.onOrder = onOrderFor(c.name, c.fabricType);

    // Resolve the product's style from its title (longest style-name prefix wins).
    const pi = piRows[0] ?? { categories: [], tfo: {}, tso: {} };
    const cats = (Array.isArray(pi.categories) ? pi.categories : []) as Array<{ styles?: Array<{ id?: string; name?: string }> }>;
    const styleList: Array<{ n: string; id: string; name: string }> = [];
    for (const cat of cats) for (const st of cat.styles ?? []) { const n = String(st?.name ?? "").trim().toLowerCase(); if (n) styleList.push({ n, id: String(st?.id ?? ""), name: String(st?.name ?? "").trim() }); }
    styleList.sort((a, b) => b.n.length - a.n.length);
    const tso = (pi.tso ?? {}) as Record<string, string>;
    const tfo = (pi.tfo ?? {}) as Record<string, string>;
    const overrideStyleId = tso[titleLower];
    const style = (overrideStyleId ? styleList.find((s) => s.id === overrideStyleId) : null)
      ?? styleList.find((s) => titleLower === s.n || titleLower.startsWith(s.n + " "))
      ?? styleList.find((s) => styleNameMatchesTitle(titleLower, s.n)) ?? null;
    const styleId = style?.id ?? null;

    // Style → average meters (fallback when a fabric row has no per-style meters).
    const styleAvg = new Map<string, number>();
    for (const cat of cats) for (const st of (cat.styles ?? []) as Array<{ id?: string; averageMeters?: unknown }>) {
      const sid = String(st?.id ?? "");
      const av = Number(st?.averageMeters);
      if (sid && Number.isFinite(av) && av > 0) styleAvg.set(sid, av);
    }
    const mergeKeyOf = (k: string) => k.replace(/::\d+$/, "");
    // Exact print name in the title; if NO fabric name is there exactly, allow a
    // one-letter typo (fabric typed "Deep lagon", product "… Deep Lagoon").
    const allNames = [...new Set([...merged.values()].map((c) => c.name.trim().toLowerCase()).filter((n) => n.length >= 3))];
    const exactCache = new Map<string, boolean>();
    const anyExact = (tl: string) => {
      if (!exactCache.has(tl)) exactCache.set(tl, allNames.some((n) => fabricNameExactInTitle(tl, n)));
      return exactCache.get(tl)!;
    };
    const nameInTitle = (name: string, tl: string) => {
      const n = name.trim().toLowerCase();
      if (n.length < 3) return false;
      return anyExact(tl) ? fabricNameExactInTitle(tl, n) : fabricNameLooseInTitle(tl, n);
    };
    // Auto-pick the fabric for a title. Best = fabric whose NAME is in the title
    // AND whose Products list has this product's style; then name-only; then
    // style-only. Within the best tier: the single match, or the single one
    // that has stock. Otherwise leave it for a manual pick.
    // Collections knowledge (Koku 17 Dec 2026): the collection(s) a product is
    // in, the fabric attached to that collection's print, and the base fabric in
    // the collection's name ("Indienne 40x40" → 40x40).
    const collsByTitle = new Map<string, Array<{ cid: number; cname: string }>>();
    for (const r of collTitleRows ?? []) {
      const k = looseTitle(r.title);
      if (!k) continue;
      const arr = collsByTitle.get(k) ?? [];
      if (!arr.some((x) => x.cid === r.cid)) arr.push({ cid: Number(r.cid), cname: String(r.cname ?? "") });
      collsByTitle.set(k, arr);
    }
    const linkMap = (linkRow?.value && typeof linkRow.value === "object" && !Array.isArray(linkRow.value)) ? linkRow.value as Record<string, Record<string, string>> : {};
    const resolvePickKey = (raw: string): string => {
      const k = String(raw ?? "").trim().toLowerCase();
      if (!k) return "";
      if (merged.has(k)) return k;
      return pickKeyToKey.get(k) ?? pickKeyToKey.get(mergeKeyOf(k)) ?? "";
    };
    const fromCollections = (tl: string, tier: Merged[]): string => {
      const colls = collsByTitle.get(looseTitle(tl)) ?? [];
      if (!colls.length) return "";
      // 1) The fabric attached to the collection for the print in this title.
      for (const c of colls) {
        for (const [fname, fkey] of Object.entries(linkMap[String(c.cid)] ?? {})) {
          if (!nameInTitle(fname, tl)) continue;
          const key = resolvePickKey(fkey);
          if (key) return key;
        }
      }
      // 2) The base fabric in the collection's name, among this print's fabrics.
      const hints = [...new Set(colls.flatMap((c) => collectionTypeHints(c.cname)))];
      if (hints.length && tier.length) {
        const hit = tier.filter((c) => { const t = c.fabricType.toLowerCase().replace(/\s+/g, ""); return hints.some((h) => t.includes(h)); });
        if (hit.length === 1) return hit[0].key;
      }
      return "";
    };
    const autoPick = (sid: string | null, tl: string): string => {
      const all = [...merged.values()];
      const both = all.filter((c) => !!sid && c.styleIds.has(sid) && nameInTitle(c.name, tl));
      const nameOnly = all.filter((c) => nameInTitle(c.name, tl));
      const styleOnly = all.filter((c) => !!sid && c.styleIds.has(sid));
      const tier = both.length ? both : nameOnly.length ? nameOnly : styleOnly;
      const known = fromCollections(tl, nameOnly.length ? nameOnly : tier);
      if (known) return known;
      if (tier.length === 1) return tier[0].key;
      const withStock = tier.filter((c) => c.inStock > 0);
      return withStock.length === 1 ? withStock[0].key : "";
    };
    // Resolve an arbitrary order title → { fabric mergeKey, meters per piece },
    // the same way pricing does: pinned fabric wins, else the sole name/style
    // match. null when ambiguous/unknown (can't attribute the reservation).
    const resolveTitleFabric = (t: string): { key: string; metersPerPiece: number } | null => {
      const tl = t.trim().toLowerCase();
      if (!tl) return null;
      const ovId = tso[tl];
      const st = (ovId ? styleList.find((s) => s.id === ovId) : null) ?? styleList.find((s) => tl === s.n || tl.startsWith(s.n + " ")) ?? styleList.find((s) => styleNameMatchesTitle(tl, s.n)) ?? null;
      const sid = st?.id ?? null;
      let key = "";
      const pinRaw = String(tfo[tl] ?? "").trim().toLowerCase();
      const pin = pickKeyToKey.get(pinRaw) ?? pickKeyToKey.get(mergeKeyOf(pinRaw)) ?? "";
      if (pin && merged.has(pin)) key = pin;
      else key = autoPick(sid, tl);
      if (!key) return null;
      const fab = merged.get(key)!;
      const mpp = (sid && fab.styleMetersMap[sid] > 0) ? fab.styleMetersMap[sid] : (sid ? (styleAvg.get(sid) ?? 0) : 0);
      if (!(mpp > 0)) return null;
      return { key, metersPerPiece: mpp };
    };
    // Reserved meters per fabric = Σ over open on_order products of qty×meters.
    // Also keep the item list per fabric for the pending-items view.
    const itemsByKey = new Map<string, Array<{ title: string; qty: number; meters: number }>>();
    for (const o of openOrders) {
      const r = resolveTitleFabric(o.productTitle ?? "");
      if (!r) continue;
      const qty = (Number(o.totalQty) || 0) > 0 ? Number(o.totalQty) : (o.lines ?? []).reduce((s, l) => s + (Number(l.qtyOrdered) || 0), 0);
      if (qty <= 0) continue;
      const fab = merged.get(r.key);
      if (fab) fab.reserved += qty * r.metersPerPiece;
      const arr = itemsByKey.get(r.key) ?? [];
      arr.push({ title: o.productTitle ?? "", qty, meters: Math.round(qty * r.metersPerPiece) });
      itemsByKey.set(r.key, arr);
    }

    if (pendingMode) {
      // Styles made in each fabric (Koku 17 Dec 2026): every Collections product
      // whose fabric resolves to it, so the Fabric-in-Stock "Products" list fills
      // itself and staff only type the meters.
      const stylesByKey: Record<string, Array<{ styleId: string; styleName: string; avg: number }>> = {};
      const styleOf = (tl: string) => {
        const ovId = tso[tl];
        return (ovId ? styleList.find((s) => s.id === ovId) : null) ?? styleList.find((s) => tl === s.n || tl.startsWith(s.n + " ")) ?? styleList.find((s) => styleNameMatchesTitle(tl, s.n)) ?? null;
      };
      const seenTitle = new Set<string>();
      for (const t of [...(collTitleRows ?? []).map((r) => r.title), ...openOrders.map((o) => o.productTitle ?? "")]) {
        const tl = String(t ?? "").trim().toLowerCase();
        if (!tl || seenTitle.has(tl)) continue;
        seenTitle.add(tl);
        const st = styleOf(tl);
        if (!st?.id) continue;
        const pinRaw = String(tfo[tl] ?? "").trim().toLowerCase();
        const pin = pickKeyToKey.get(pinRaw) ?? pickKeyToKey.get(mergeKeyOf(pinRaw)) ?? "";
        const key = pin && merged.has(pin) ? pin : autoPick(st.id, tl);
        if (!key) continue;
        const arr = stylesByKey[key] ?? (stylesByKey[key] = []);
        if (!arr.some((x) => x.styleId === st.id)) arr.push({ styleId: st.id, styleName: st.name || st.n, avg: styleAvg.get(st.id) ?? 0 });
      }
      // One entry per fabric that has any pending on-order product.
      const byKey: Record<string, { name: string; fabricType: string; inStock: number; reserved: number; available: number; items: Array<{ title: string; qty: number; meters: number }> }> = {};
      for (const [key, items] of itemsByKey) {
        const fab = merged.get(key);
        if (!fab) continue;
        const merged2 = new Map<string, { title: string; qty: number; meters: number }>();
        for (const it of items) {
          const ex = merged2.get(it.title);
          if (ex) { ex.qty += it.qty; ex.meters += it.meters; } else merged2.set(it.title, { ...it });
        }
        const list = [...merged2.values()].sort((a, b) => b.meters - a.meters);
        byKey[key] = { name: fab.name, fabricType: fab.fabricType, inStock: Math.round(fab.inStock), reserved: Math.round(fab.reserved), available: Math.round(fab.inStock - fab.reserved), items: list };
      }
      return Response.json({ ok: true, byKey, stylesByKey });
    }

    const nameMatched = new Set<string>();
    for (const nm of allNames) if (nameInTitle(nm, titleLower)) nameMatched.add(nm);

    // Available to commit = physical in stock − reserved (fabric already spoken
    // for by on-order products). Rounded to whole meters.
    const shape = (c: Merged) => ({ key: c.key, name: c.name, fabricType: c.fabricType, inStock: c.inStock, onOrder: c.onOrder, reserved: Math.round(c.reserved), available: Math.round(c.inStock - c.reserved) });
    const candidates = [...merged.values()]
      .map((c) => ({ ...shape(c), linked: !!(styleId && c.styleIds.has(styleId)) || nameMatched.has(c.name.trim().toLowerCase()) }))
      // Koku 14 Dec 2026: when the print is in the product name, show only that
      // print's fabric(s) — not every fabric linked to the style.
      .filter((c) => (nameMatched.size ? nameMatched.has(c.name.trim().toLowerCase()) : c.linked))
      .sort((a, b) => {
        // Name-in-title + style-linked first, then by how much fabric there is.
        const t = (c: typeof a) => (nameMatched.has(c.name.trim().toLowerCase()) ? 0 : 1) + (styleId && merged.get(c.key)?.styleIds.has(styleId) ? 0 : 1);
        return t(a) - t(b) || (b.inStock + b.onOrder) - (a.inStock + a.onOrder);
      })
      .map(({ linked: _l, ...c }) => c);

    const all = [...merged.values()]
      .map(shape)
      .sort((a, b) => a.name.localeCompare(b.name) || a.fabricType.localeCompare(b.fabricType));

    const pinnedKey = (tfo[titleLower] ?? "").replace(/::\d+$/, "");
    let chosenKey = "";
    if (pinnedKey && merged.has(pinnedKey)) chosenKey = pinnedKey;
    else chosenKey = autoPick(styleId, titleLower);

    // Expose the same consumption used by the reservation calculation.
    // A selected fabric is not proof that every component fabric is recorded.
    const selected = chosenKey ? merged.get(chosenKey) : undefined;
    const explicitMeters = styleId && selected ? selected.styleMetersMap[styleId] : undefined;
    const averageMeters = styleId ? styleAvg.get(styleId) : undefined;
    const metersPerPiece = explicitMeters && explicitMeters > 0 ? explicitMeters : averageMeters ?? null;
    const availableExact = selected ? Math.max(0, selected.inStock - selected.reserved) : null;
    return Response.json({ ok: true, candidates, all, chosenKey, pinned: Boolean(pinnedKey && merged.has(pinnedKey)),
      consumption: { styleId, styleName: style?.n ?? null, fabricKey: chosenKey || null,
        metersPerPiece: selected ? metersPerPiece : null,
        source: selected && metersPerPiece ? (explicitMeters ? "fabric_style" : "style_average") : null,
        availableMeters: availableExact,
        maxPiecesForSelectedFabric: availableExact !== null && metersPerPiece && metersPerPiece > 0 ? Math.floor(availableExact / metersPerPiece) : null,
        componentCoverage: "single selected fabric only; additional fabrics and lining are not verified"
      } });
  } catch (e) {
    console.error("[api.reorder-fabric]", e);
    return Response.json({ ok: false, candidates: [], all: [], error: "failed" });
  }
};
