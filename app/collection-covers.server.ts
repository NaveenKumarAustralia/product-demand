// Automatic covers for print sheets and collections (group folders).
//
// • Print sheet (Collection row): when it has NO cover yet and any product on
//   it has a model photo (modelPicture column), that photo becomes its cover
//   automatically. Covers already set by hand are never replaced. Sheets whose
//   cover was set this way are recorded in AUTO_COVERS_KEY so the Collections
//   page can prefer them as a collection's cover.
// • Collection (group folder): "Pick image for cover" lets the user choose any
//   model photo from the sheets inside it. The chosen image is stored as a small
//   JPEG under GROUP_COVER_PREFIX + groupId (served by /portal/thumbnail/group/<id>),
//   with a light index (GROUP_COVER_INDEX_KEY: { [groupId]: timestamp }) loaded
//   on page load for cache-busting.
//
// Writes the thumbnail with raw SQL so the sheet's updatedAt (used by autosave
// conflict detection) is NOT bumped. Never touches rows.
import prisma from "./db.server";

export const AUTO_COVERS_KEY = "collections-auto-covers-v1"; // { ids: number[] }
export const GROUP_COVER_INDEX_KEY = "collections-group-cover-index-v1"; // { [groupId]: number }
export const GROUP_COVER_PREFIX = "collection-group-cover:"; // + groupId → { dataUrl }

type Entry = { thumb: string; key?: string; kind?: string; filename?: string; src?: string };
type Row = Record<string, unknown>;

function parseEntries(value: unknown): Entry[] {
  if (Array.isArray(value)) return parseEntries(JSON.stringify(value));
  const v = typeof value === "string" ? value.trim() : "";
  if (!v) return [];
  if (v.startsWith("[")) {
    try {
      const arr = JSON.parse(v);
      if (!Array.isArray(arr)) return [];
      return arr.map((x): Entry | null => {
        if (typeof x === "string" && x) return { thumb: x };
        if (x && typeof x === "object") {
          const thumb = typeof x.thumb === "string" ? x.thumb : "";
          const key = typeof x.key === "string" ? x.key : undefined;
          if (thumb || key) return { thumb, key, kind: typeof x.kind === "string" ? x.kind : undefined, filename: typeof x.filename === "string" ? x.filename : undefined, src: typeof x.src === "string" ? x.src : undefined };
        }
        return null;
      }).filter((x): x is Entry => x !== null);
    } catch { return []; }
  }
  return [{ thumb: v }];
}
const isVideo = (e: Entry) => e.kind === "video" || /\.(mp4|mov|m4v|webm)(\?|$)/i.test(`${e.filename ?? ""} ${e.src ?? ""} ${e.thumb.startsWith("data:") ? "" : e.thumb}`);

// Model photos on a sheet, in sheet order (one list, all products).
export function modelPhotos(rows: unknown): Entry[] {
  if (!Array.isArray(rows)) return [];
  const out: Entry[] = [];
  for (const r of rows as Row[]) {
    if (!r || typeof r !== "object") continue;
    for (const e of parseEntries(r.modelPicture)) if (!isVideo(e)) out.push(e);
  }
  return out;
}
// Browser-loadable URL for an entry (stored image, Shopify CDN, or inline thumb).
export function entryUrl(e: Entry): string | null {
  if (e.key) return `/portal/collection-image/${e.key}`;
  if (/^https?:\/\//i.test(e.thumb)) return e.thumb;
  if (/^data:image\//i.test(e.thumb)) return e.thumb;
  return null;
}

async function bytesForSrc(src: string): Promise<Buffer | null> {
  try {
    const m = src.match(/^\/portal\/collection-image\/([^/?#]+)/);
    if (m) {
      const rows = await prisma.$queryRawUnsafe<Array<{ bytes: Buffer }>>(`SELECT "bytes" FROM "CollectionImage" WHERE "key" = $1 LIMIT 1`, decodeURIComponent(m[1]));
      if (!rows.length) return null;
      const b = rows[0].bytes;
      return Buffer.isBuffer(b) ? b : Buffer.from(b as unknown as ArrayBuffer);
    }
    const d = src.match(/^data:[^;]+;base64,(.+)$/s);
    if (d) return Buffer.from(d[1], "base64");
    if (/^https:\/\//i.test(src)) {
      const res = await fetch(src);
      if (!res.ok) return null;
      return Buffer.from(await res.arrayBuffer());
    }
  } catch (e) {
    console.warn("[covers] fetch image failed:", e);
  }
  return null;
}
async function entryBytes(e: Entry): Promise<Buffer | null> {
  return bytesForSrc(e.key ? `/portal/collection-image/${e.key}` : e.thumb);
}
// Small cover JPEG (same scale as the tile grid).
async function toCoverDataUrl(buf: Buffer): Promise<string | null> {
  try {
    const sharp = (await import("sharp")).default;
    const out = await sharp(buf).rotate().resize({ width: 600, height: 600, fit: "inside", withoutEnlargement: true }).jpeg({ quality: 78, mozjpeg: true }).toBuffer();
    return `data:image/jpeg;base64,${out.toString("base64")}`;
  } catch (e) {
    console.warn("[covers] resize failed:", e);
    return null;
  }
}

async function readSetting<T>(key: string, fallback: T): Promise<T> {
  const s = await prisma.portalSetting.findUnique({ where: { key }, select: { value: true } }).catch(() => null);
  return (s?.value as T) ?? fallback;
}
async function writeSetting(key: string, value: unknown) {
  await prisma.portalSetting.upsert({ where: { key }, create: { key, value: value as object }, update: { value: value as object } });
}

export function normalizeAutoCoverIds(value: unknown): number[] {
  const ids = value && typeof value === "object" && Array.isArray((value as { ids?: unknown }).ids) ? (value as { ids: unknown[] }).ids : [];
  return ids.map(Number).filter((n) => Number.isInteger(n));
}
export function normalizeGroupCoverIndex(value: unknown): Record<string, number> {
  if (!value || typeof value !== "object" || Array.isArray(value)) return {};
  const out: Record<string, number> = {};
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) if (typeof v === "number") out[k] = v;
  return out;
}

// Give a sheet its model-photo cover if it has no cover yet. Returns true if set.
export async function ensureAutoCover(collectionId: number, rows?: unknown): Promise<boolean> {
  const c = await prisma.collection.findUnique({ where: { id: collectionId }, select: { kind: true, ...(rows === undefined ? { rows: true } : {}) } }).catch(() => null);
  if (!c || c.kind !== "collection") return false;
  const has = await prisma.$queryRawUnsafe<Array<{ has: boolean }>>(`SELECT (thumbnail IS NOT NULL AND thumbnail <> '') AS has FROM "Collection" WHERE id = $1`, collectionId).catch(() => [{ has: true }]);
  if (has[0]?.has !== false) return false; // already has a cover (hand-picked or earlier auto)
  const photos = modelPhotos(rows === undefined ? (c as { rows?: unknown }).rows : rows);
  for (const e of photos.slice(0, 3)) {
    const buf = await entryBytes(e);
    const dataUrl = buf ? await toCoverDataUrl(buf) : null;
    if (!dataUrl) continue;
    // Only fill if still empty — never overwrite a cover set meanwhile.
    const n = await prisma.$executeRawUnsafe(`UPDATE "Collection" SET thumbnail = $1 WHERE id = $2 AND (thumbnail IS NULL OR thumbnail = '')`, dataUrl, collectionId);
    if (n > 0) {
      const ids = new Set(normalizeAutoCoverIds(await readSetting(AUTO_COVERS_KEY, {})));
      ids.add(collectionId);
      await writeSetting(AUTO_COVERS_KEY, { ids: [...ids] });
      return true;
    }
    return false;
  }
  return false;
}

// Fill covers for every coverless sheet that has model photos. Throttled.
let lastBackfill = 0;
let running = false;
export async function backfillAutoCovers(): Promise<number> {
  const now = Date.now();
  if (running || now - lastBackfill < 5 * 60 * 1000) return 0;
  running = true; lastBackfill = now;
  let done = 0;
  try {
    const ids = await prisma.$queryRawUnsafe<Array<{ id: number }>>(
      `SELECT id FROM "Collection" WHERE kind = 'collection' AND (thumbnail IS NULL OR thumbnail = '') AND rows::text LIKE '%modelPicture%' ORDER BY id LIMIT 40`,
    ).catch(() => []);
    for (const { id } of ids) { if (await ensureAutoCover(id).catch(() => false)) done++; }
  } finally { running = false; }
  return done;
}

// Model photos available to pick from, for the given sheets.
export async function coverCandidates(collectionIds: number[], perSheetIn?: number, total = 120) {
  const perSheet = perSheetIn ?? (collectionIds.length === 1 ? 80 : 12);
  let inlineBytes = 0; // cap inline (data:) thumbs so the response stays small
  const out: Array<{ collectionId: number; sheetName: string; src: string }> = [];
  if (!collectionIds.length) return out;
  const sheets: Array<{ id: number; name: string; rows: unknown }> = await prisma.collection.findMany({ where: { id: { in: collectionIds } }, select: { id: true, name: true, rows: true } });
  const byId = new Map(sheets.map((s) => [s.id, s] as const));
  for (const id of collectionIds) {
    const s = byId.get(id); if (!s) continue;
    const seen = new Set<string>();
    let n = 0;
    for (const e of modelPhotos(s.rows)) {
      const src = entryUrl(e);
      if (!src || seen.has(src)) continue;
      if (src.startsWith("data:")) { if (inlineBytes + src.length > 6_000_000) continue; inlineBytes += src.length; }
      seen.add(src); out.push({ collectionId: s.id, sheetName: s.name, src });
      if (++n >= perSheet || out.length >= total) break;
    }
    if (out.length >= total) break;
  }
  return out;
}

// Set (or clear, with src=null) a collection folder's picked cover image.
export async function setGroupCoverImage(groupId: string, src: string | null): Promise<number | null> {
  const index = normalizeGroupCoverIndex(await readSetting(GROUP_COVER_INDEX_KEY, {}));
  if (!src) {
    delete index[groupId];
    await writeSetting(GROUP_COVER_INDEX_KEY, index);
    await prisma.portalSetting.deleteMany({ where: { key: GROUP_COVER_PREFIX + groupId } }).catch(() => {});
    return null;
  }
  // Only images the portal already holds (or Shopify's CDN) — never arbitrary URLs.
  if (!/^\/portal\/collection-image\//.test(src) && !/^https:\/\/cdn\.shopify\.com\//i.test(src) && !/^data:image\//i.test(src)) throw new Error("unsupported image");
  const buf = await bytesForSrc(src);
  const dataUrl = buf ? await toCoverDataUrl(buf) : null;
  if (!dataUrl) throw new Error("could not load image");
  await writeSetting(GROUP_COVER_PREFIX + groupId, { dataUrl });
  const at = Date.now();
  index[groupId] = at;
  await writeSetting(GROUP_COVER_INDEX_KEY, index);
  return at;
}

export async function groupCoverDataUrl(groupId: string): Promise<string | null> {
  const v = await readSetting<{ dataUrl?: string } | null>(GROUP_COVER_PREFIX + groupId, null);
  return v && typeof v.dataUrl === "string" ? v.dataUrl : null;
}

// ── Prints per sheet, with fabric status ────────────────────────────────────
// Each product's print is found by matching its Name against the fabric names
// on the Fabric pages (in stock + on order); the longest matching fabric name
// wins (so "Indigo Thread" beats "Indigo"). Read-only: names only, no images.
export type PrintStatus = "in_stock" | "on_order" | "out";
// units: garments ordered on the sheet in this print; meters: fabric those garments need.
export type SheetPrint = { name: string; status: PrintStatus; units: number; meters: number };
type FabricLike = { name: string; meters: number; kind: "stock" | "order"; fabricType?: string; sheetName?: string };

// Lower-case words, punctuation and line breaks removed, plurals trimmed, so
// "Indigo Threads" matches the fabric "Indigo Thread".
function normWords(v: string): string {
  return ` ${String(v ?? "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim().split(" ").filter(Boolean).map((w) => (w.length > 3 && w.endsWith("s") ? w.slice(0, -1) : w)).join(" ")} `;
}
// Words that are never a print on their own.
const NOT_PRINTS = new Set(["new", "new sample", "remnant", "rfd", "less for slip"]);
// The fabric base, e.g. "40x40", "60x60", "rayon" — from a fabric type or a sheet name.
export function fabricBase(v: string | null | undefined): string | null {
  const t = String(v ?? "").toLowerCase();
  const m = t.match(/(\d{2})\s*[x/×]\s*(\d{2})/);
  if (m) return `${m[1]}x${m[2]}`;
  for (const w of ["rayon", "corduroy", "velvet", "voil", "seersucker", "twill", "lace"]) if (t.includes(w)) return w;
  return null;
}
const statusOf = (stock: number, order: boolean): PrintStatus => (stock > 0 ? "in_stock" : order ? "on_order" : "out");

// name → display name + per-base stock, plus all bases combined.
type FabricInfo = { name: string; bases: Map<string, { stock: number; order: boolean }>; untyped: { stock: number; order: boolean } | null; stock: number; order: boolean };
function fabricInfoByName(fabrics: FabricLike[]): Map<string, FabricInfo> {
  const out = new Map<string, FabricInfo>();
  for (const f of fabrics) {
    const rawName = String(f.name ?? "").replace(/\s+/g, " ").trim();
    // A thread count written into the name ("Indigo Thread 40/40") is a type, not part of the print name.
    const nameBase = fabricBase(rawName);
    const name = rawName.replace(/\(?\s*\d{2}\s*[x/×]\s*\d{2}\s*\)?/gi, " ").replace(/\s+/g, " ").trim();
    const key = normWords(name).trim();
    if (key.length < 3 || NOT_PRINTS.has(key)) continue;
    const cur = out.get(key) ?? { name, bases: new Map(), untyped: null, stock: 0, order: false };
    const meters = f.kind === "stock" ? Number(f.meters) || 0 : 0;
    const ordered = f.kind !== "stock";
    cur.stock += meters; cur.order = cur.order || ordered;
    // Thread count from the row's Fabric Type, else from its tab name (e.g. "40x40 printed").
    const base = fabricBase(f.fabricType) ?? nameBase ?? fabricBase(f.sheetName);
    if (base) { const b = cur.bases.get(base) ?? { stock: 0, order: false }; b.stock += meters; b.order = b.order || ordered; cur.bases.set(base, b); }
    else { const u = cur.untyped ?? { stock: 0, order: false }; u.stock += meters; u.order = u.order || ordered; cur.untyped = u; }
    out.set(key, cur);
  }
  return out;
}

export async function printsBySheet(
  fabrics: FabricLike[],
  opts: { qtyColumns?: string[]; metersPerPiece?: (title: string) => number | null } = {},
): Promise<Record<number, SheetPrint[]>> {
  const qtyCols = (opts.qtyColumns ?? []).filter((c) => /^[A-Za-z0-9_]+$/.test(c));
  const qtySql = qtyCols.length ? qtyCols.map((c) => `COALESCE(substring(replace(r->>'${c}', ',', '') from '[0-9]+(?:[.][0-9]+)?'), '0')::numeric`).join(" + ") : "0";
  const info = fabricInfoByName(fabrics);
  // Longest names first so the most specific fabric matches ("Blue Depths" before "Blue").
  const names = [...info.keys()].sort((a, b) => b.length - a.length);
  const match = (text: string): string | null => {
    const t = normWords(text);
    return names.find((n) => t.includes(` ${n} `)) ?? null;
  };
  const rows: Array<{ id: number; name: string | null; qty: unknown }> = await prisma.$queryRawUnsafe(
    `SELECT c."id" AS id, r->>'name' AS name, (${qtySql}) AS qty
       FROM "Collection" c, jsonb_array_elements(CASE WHEN jsonb_typeof(c."rows") = 'array' THEN c."rows" ELSE '[]'::jsonb END) AS r
      WHERE c."kind" = 'collection'`,
  ).catch(() => []);
  const sheets: Array<{ id: number; name: string }> = await prisma.$queryRawUnsafe(
    `SELECT id, name FROM "Collection" WHERE kind = 'collection'`,
  ).catch(() => []);
  // The sheet's base (e.g. "Indigo Threads 40x40" → 40x40) decides which
  // fabric's stock counts, and is shown with the print name.
  const baseBySheet = new Map(sheets.map((sh) => [sh.id, fabricBase(sh.name)] as const));
  const out: Record<number, SheetPrint[]> = {};
  const seen = new Map<number, Set<string>>();
  const cache = new Map<string, string | null>();
  const entryFor = new Map<string, SheetPrint>(); // `${sheetId}|${hit}` → print entry
  const add = (id: number, hit: string | null): SheetPrint | null => {
    if (!hit) return null;
    const k = `${id}|${hit}`;
    const existing = entryFor.get(k);
    if (existing) return existing;
    const s = seen.get(id) ?? new Set<string>();
    s.add(hit); seen.set(id, s);
    const f = info.get(hit)!;
    const base = baseBySheet.get(id) ?? null;
    // No row of that thread count: fall back to rows with no thread count recorded.
    const b = base ? (f.bases.get(base) ?? f.untyped) : null;
    const entry: SheetPrint = base
      ? { name: `${f.name} ${base}`, status: b ? statusOf(b.stock, b.order) : "out", units: 0, meters: 0 }
      : { name: f.name, status: statusOf(f.stock, f.order), units: 0, meters: 0 };
    (out[id] ??= []).push(entry);
    entryFor.set(k, entry);
    return entry;
  };
  for (const r of rows) {
    const title = String(r.name ?? "").trim();
    if (!title) continue;
    let hit = cache.get(title);
    if (hit === undefined) { hit = match(title); cache.set(title, hit); }
    const entry = add(r.id, hit);
    const qty = Number(r.qty) || 0;
    if (entry && qty > 0) {
      entry.units += qty;
      const per = opts.metersPerPiece?.(title) ?? null;
      if (per && per > 0) entry.meters += per * qty;
    }
  }
  // The sheet's own name usually names its print too (e.g. "60x60 Blue Depths").
  for (const sh of sheets) add(sh.id, match(String(sh.name ?? "")));
  return out;
}
