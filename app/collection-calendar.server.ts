// Collections → Yearly overview: when each collection release drops.
//
// One line per release: the month it's planned for, the exact release date
// once it's set (picked from a calendar; product activation will be scheduled
// from it), the collection name (or "Unnamed collection" until it has one),
// the release number, the products and notes. Optionally linked to a
// Collections – Current sheet.
//
// Stored as one PortalSetting row (no new table, no migration). The growth
// engine reads it through /api/collection-calendar, so it updates there on its own.

import { randomUUID } from "crypto";
import prisma from "./db.server";

const KEY = "collection-calendar-v1";

export type CollectionRelease = {
  id: string;
  month: string;            // "YYYY-MM": the month it's planned for
  date: string | null;      // "YYYY-MM-DD": the actual release date, once set
  name: string | null;      // null → "Unnamed collection"
  release: string | null;   // release number, e.g. "5"
  collectionId: number | null; // linked Collections – Current sheet, if any
  products: string[];
  notes: string;
  createdAt: string;
  createdBy: string | null;
  updatedAt: string;
  updatedBy: string | null;
  // Set when the release came from a collection tile's / folder's Release
  // month ("sheet:<id>" or "group:<id>"), so the tile and this calendar stay
  // in step without typing it twice (Koku, 11 Dec 2026).
  source?: string | null;
};

export async function readCollectionCalendar(): Promise<CollectionRelease[]> {
  const row = await prisma.portalSetting.findUnique({ where: { key: KEY } });
  const value = row?.value as { releases?: CollectionRelease[] } | null;
  return Array.isArray(value?.releases) ? value!.releases : [];
}

async function write(releases: CollectionRelease[]) {
  await prisma.portalSetting.upsert({
    where: { key: KEY },
    create: { key: KEY, value: { releases } },
    update: { value: { releases } },
  });
}

const text = (v: unknown, max: number) => String(v ?? "").replace(/\s+/g, " ").trim().slice(0, max);

// Add or update one release. `input` is the JSON posted by the page.
export async function saveCollectionRelease(input: unknown, by: string | null): Promise<CollectionRelease> {
  const raw = (input && typeof input === "object" ? input : {}) as Record<string, unknown>;
  const date = /^\d{4}-\d{2}-\d{2}$/.test(String(raw.date ?? "")) ? String(raw.date) : null;
  const month = date ? date.slice(0, 7) : /^\d{4}-(0[1-9]|1[0-2])$/.test(String(raw.month ?? "")) ? String(raw.month) : null;
  if (!month) throw new Error("Pick the month (or the release date).");
  const products = (Array.isArray(raw.products) ? raw.products : String(raw.products ?? "").split("\n"))
    .map((p) => text(p, 150)).filter(Boolean).slice(0, 200);
  const collectionId = Number(raw.collectionId) > 0 ? Number(raw.collectionId) : null;
  const now = new Date().toISOString();

  const releases = await readCollectionCalendar();
  const existing = raw.id ? releases.find((r) => r.id === String(raw.id)) : undefined;
  const next: CollectionRelease = {
    id: existing?.id ?? `rel-${randomUUID().slice(0, 8)}`,
    month,
    date,
    name: text(raw.name, 120) || null,
    release: text(raw.release, 20) || null,
    collectionId,
    products,
    notes: String(raw.notes ?? "").trim().slice(0, 2000),
    createdAt: existing?.createdAt ?? now,
    createdBy: existing?.createdBy ?? by,
    updatedAt: now,
    updatedBy: by,
  };
  await write(existing ? releases.map((r) => (r.id === next.id ? next : r)) : [...releases, next]);
  return next;
}

export async function deleteCollectionRelease(id: string): Promise<void> {
  const releases = await readCollectionCalendar();
  await write(releases.filter((r) => r.id !== id));
}

// "1", "One", "R1", "Release 1" → "1", so a release number matches the sheet's Release column.
const WORDS: Record<string, string> = { one: "1", two: "2", three: "3", four: "4", five: "5", six: "6", seven: "7", eight: "8", nine: "9", ten: "10", eleven: "11", twelve: "12" };
export function releaseKey(v: unknown): string {
  const t = String(v ?? "").trim().toLowerCase();
  if (!t) return "";
  for (const [w, n] of Object.entries(WORDS)) if (new RegExp(`\\b${w}\\b`).test(t)) return n;
  const d = t.match(/\d+/);
  return d ? String(Number(d[0])) : t;
}

// Product names in each sheet, grouped by its Release column. Read straight
// from the rows JSON in the database (names and release only, no images).
async function productsByRelease(): Promise<Record<number, Record<string, string[]>>> {
  const rows: Array<{ id: number; release: string | null; name: string | null }> = await prisma.$queryRawUnsafe(
    `SELECT c."id" AS id, r->>'release' AS release, r->>'name' AS name
       FROM "Collection" c, jsonb_array_elements(CASE WHEN jsonb_typeof(c."rows") = 'array' THEN c."rows" ELSE '[]'::jsonb END) AS r
      WHERE c."kind" = 'collection'`,
  );
  const out: Record<number, Record<string, string[]>> = {};
  for (const r of rows) {
    const key = releaseKey(r.release);
    const name = String(r.name ?? "").trim();
    if (!key || !name) continue;
    ((out[r.id] ??= {})[key] ??= []).push(name);
  }
  return out;
}

// For the page and the growth engine: releases plus linked collection names.
export async function collectionCalendarData() {
  const [releases, collections] = await Promise.all([
    readCollectionCalendar(),
    prisma.collection.findMany({ where: { kind: "collection" }, select: { id: true, name: true }, orderBy: [{ sortOrder: "asc" }, { id: "asc" }] }),
  ]);
  const names = new Map(collections.map((c: { id: number; name: string }) => [c.id, c.name] as const));
  const sorted = [...releases].sort((a, b) =>
    (a.date ?? `${a.month}-99`).localeCompare(b.date ?? `${b.month}-99`) || a.createdAt.localeCompare(b.createdAt));
  return {
    releases: sorted.map((r) => ({ ...r, collectionName: r.collectionId ? names.get(r.collectionId) ?? null : null })),
    collections,
  };
}

// The page also needs each sheet's products by release (for auto-fill).
export async function collectionCalendarPageData() {
  const [base, releaseProducts] = await Promise.all([collectionCalendarData(), productsByRelease().catch(() => ({}))]);
  return { ...base, releaseProducts };
}


// Release month picked on a collection tile (sheet) or folder (group): keep ONE
// matching release line in the yearly overview. Setting a month adds or moves
// it; clearing the month removes the line it added. Lines people typed in the
// overview themselves are never touched.
export async function syncTileRelease(opts: { source: string; month: string | null; name: string | null; collectionId: number | null; by: string | null }): Promise<void> {
  const releases = await readCollectionCalendar();
  const idx = releases.findIndex((r) => r.source === opts.source);
  const month = opts.month && /^\d{4}-(0[1-9]|1[0-2])$/.test(opts.month) ? opts.month : null;
  const now = new Date().toISOString();
  if (!month) {
    if (idx >= 0) await write(releases.filter((_, i) => i !== idx));
    return;
  }
  if (idx >= 0) {
    const cur = releases[idx];
    const keepDate = cur.date && cur.date.slice(0, 7) === month ? cur.date : null;
    const next = { ...cur, month, date: keepDate, name: opts.name ?? cur.name, collectionId: opts.collectionId ?? cur.collectionId, updatedAt: now, updatedBy: opts.by };
    await write(releases.map((r, i) => (i === idx ? next : r)));
    return;
  }
  await write([...releases, {
    id: `rel-${randomUUID().slice(0, 8)}`, month, date: null, name: opts.name, release: null,
    collectionId: opts.collectionId, products: [], notes: "", createdAt: now, createdBy: opts.by, updatedAt: now, updatedBy: opts.by,
    source: opts.source,
  }]);
}
