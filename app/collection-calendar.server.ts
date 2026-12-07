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
