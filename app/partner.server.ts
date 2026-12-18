import prisma from "./db.server";

// Outside factories ("partners", first one: Holy Fashion — Koku 17 Dec 2026).
// A restock order whose Supplier is the partner's name is made by them: our
// factory sees it greyed + locked in FO, the partner sees it on their own
// link (/partner/<token>) and moves it through the stages there.
export const PARTNER_LINKS_KEY = "partner-links-v1"; // { [token]: { name, createdAt } }
export const PARTNER_PROGRESS_KEY = "partner-progress-v1"; // { [orderKey]: { stage, at, by } }
import { PARTNER_STAGES, type PartnerStage } from "./partner-stages";
export { PARTNER_STAGES, type PartnerStage };
export type PartnerProgress = Record<string, { stage: PartnerStage; at: string; by?: string; cutAt?: string }>;

export async function pGet<T>(key: string, fallback: T): Promise<T> {
  const row = await prisma.portalSetting.findUnique({ where: { key }, select: { value: true } }).catch(() => null);
  return (row?.value ?? fallback) as T;
}
export async function pSet(key: string, value: unknown) {
  await prisma.portalSetting.upsert({ where: { key }, create: { key, value: value as never }, update: { value: value as never } });
}
// "Holy Fashion", "holy fashion ", "HOLY FASHION" all match.
export const partnerNameMatches = (supplier: string | null | undefined, name: string) =>
  String(supplier ?? "").trim().toLowerCase().replace(/\s+/g, " ") === name.trim().toLowerCase().replace(/\s+/g, " ");

// Phase 2 (Koku 17 Dec 2026).
// Whole collections (prints) given to a partner: { [collectionId]: { partner, at, by } }.
// Only the super admin gives / takes back. All the collection's orders go there.
export const PARTNER_COLLECTIONS_KEY = "partner-collections-v1";
export type PartnerCollections = Record<string, { partner: string; at: string; by?: string }>;
// Collection-sheet orders of each partner, saved whenever FO builds its list,
// so the partner page can show them (those rows only exist inside FO's build).
export const PARTNER_SNAPSHOT_KEY = "partner-orders-snapshot-v1";
export type PartnerSnapOrder = { key: string; title: string; image: string | null; productId?: string | null; sizes: Array<{ size: string; qty: number }>; total: number; due: string; collection: string };
export type PartnerSnapshot = Record<string, { at: string; orders: PartnerSnapOrder[] }>; // by partner name, lower-case
// Fabric we hand to a partner: { [partnerLower]: [{ id, at, fabric, meters, by, note }] }.
export const PARTNER_FABRIC_KEY = "partner-fabric-v1";
export type PartnerFabricEntry = { id: string; at: string; fabric: string; meters: number; by?: string; note?: string };
export type PartnerFabric = Record<string, PartnerFabricEntry[]>;
export const partnerKey = (name: string) => name.trim().toLowerCase().replace(/\s+/g, " ");
// Boxes a partner packs, on their page. Each entry = one product in one box.
// Box numbers are theirs (1, 2, 3…) until we add them to one of our packing
// lists — then they get the next numbers after our own boxes.
export const PARTNER_BOXES_KEY = "partner-boxes-v1";
export type PartnerBoxLine = { id: string; box: number; orderKey: string; title: string; image: string | null; productId: string | null; qtys: Record<string, number>; at: string; merged?: { packingId: number; boxNumber: string; at: string } };
export type PartnerBoxes = Record<string, PartnerBoxLine[]>; // by partner name, lower-case

// Fabric left with an outside factory, written by THEM on their page after
// each cutting (Koku 18 Dec 2026). Only they can change it; we see it greyed
// on Fabric In Stock. By partner (lower-case) → fabric name → latest figure,
// with the history kept so the record is complete.
export const PARTNER_FABRIC_LEFT_KEY = "partner-fabric-left-v1";
// kind: "left" = they set the stock to this figure (after cutting);
// "received" = a delivery came straight from the supplier (adds);
// "returned" = sent back to the supplier, with a reason (takes off);
// "given" = we handed fabric over (adds). Koku 18 Dec 2026: same as our factory.
export type PartnerFabricLeftEntry = { meters: number; at: string; by?: string; kind?: "left" | "received" | "returned" | "given"; change?: number; reason?: string };
export type PartnerFabricLeft = Record<string, Record<string, { meters: number; at: string; by?: string; history?: PartnerFabricLeftEntry[] }>>;

// One change to an outside factory's fabric stock (shared by their page and FO).
export function partnerFabricApply(all: PartnerFabricLeft, partner: string, fabric: string, kind: "left" | "received" | "returned" | "given", meters: number, by: string, reason?: string): PartnerFabricLeft {
  const k = partnerKey(partner);
  const mine = { ...(all[k] ?? {}) };
  const name = Object.keys(mine).find((n) => n.trim().toLowerCase() === fabric.trim().toLowerCase()) ?? fabric.trim();
  const prev = mine[name];
  const r1 = (n: number) => Math.round(n * 10) / 10;
  const cur = prev?.meters ?? 0;
  const next = kind === "left" ? meters : kind === "returned" ? Math.max(0, cur - meters) : cur + meters;
  const at = new Date().toISOString();
  const entry: PartnerFabricLeftEntry = { meters: r1(next), at, by, kind, change: r1(kind === "left" ? next - cur : kind === "returned" ? -meters : meters), ...(reason ? { reason } : {}) };
  mine[name] = { meters: r1(next), at, by, history: [...(prev?.history ?? []), entry].slice(-500) };
  return { ...all, [k]: mine };
}
