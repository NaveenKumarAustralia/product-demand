import prisma from "./db.server";

// Outside factories ("partners", first one: Holy Fashion — Koku 17 Dec 2026).
// A restock order whose Supplier is the partner's name is made by them: our
// factory sees it greyed + locked in FO, the partner sees it on their own
// link (/partner/<token>) and moves it through the stages there.
export const PARTNER_LINKS_KEY = "partner-links-v1"; // { [token]: { name, createdAt } }
export const PARTNER_PROGRESS_KEY = "partner-progress-v1"; // { [orderKey]: { stage, at, by } }
export const PARTNER_STAGES = ["waiting", "cutting", "stitching", "finishing", "checking", "ironing", "labelling", "packing", "ready"] as const;
export type PartnerStage = typeof PARTNER_STAGES[number];
export type PartnerProgress = Record<string, { stage: PartnerStage; at: string; by?: string }>;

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
