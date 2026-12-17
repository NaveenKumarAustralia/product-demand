import prisma from "./db.server";

// Face attendance (Koku, 17 Dec 2026). An iPad at the factory gate keeps
// /attendance/<token> open; staff press the button, the iPad recognises the
// face (in the browser, nothing leaves but numbers) and logs IN / OUT.
// Only face "fingerprints" (128 numbers per scan) are stored — no photos.
export const ATT_KIOSK_KEY = "attendance-kiosk-v1"; // { token, pin, createdAt }
export const ATT_FACES_KEY = "attendance-faces-v1"; // { [staffId]: { name, d: number[][], at } }
export const attPunchKey = (ym: string) => `attendance-punches-${ym}`; // Punch[]

export type AttPunch = { id: string; staffId: number; name: string; at: string; kind: "in" | "out"; dist?: number; by?: string };
export type AttFaces = Record<string, { name: string; d: number[][]; at: string }>;

export async function attGet<T>(key: string, fallback: T): Promise<T> {
  const row = await prisma.portalSetting.findUnique({ where: { key }, select: { value: true } }).catch(() => null);
  return (row?.value ?? fallback) as T;
}
export async function attSet(key: string, value: unknown) {
  await prisma.portalSetting.upsert({ where: { key }, create: { key, value: value as never }, update: { value: value as never } });
}
// India date/time — the factory's clock.
export const indiaNow = () => new Date(Date.now() + 5.5 * 3600 * 1000);
export const indiaToday = () => indiaNow().toISOString().slice(0, 10);
export const indiaDayOf = (iso: string) => new Date(new Date(iso).getTime() + 5.5 * 3600 * 1000).toISOString().slice(0, 10);

export async function attTodayPunches(): Promise<AttPunch[]> {
  const today = indiaToday();
  const list = await attGet<AttPunch[]>(attPunchKey(today.slice(0, 7)), []);
  return (Array.isArray(list) ? list : []).filter((p) => indiaDayOf(p.at) === today);
}

// Adds a punch: IN if the person's last punch today was OUT (or none), else OUT.
// A second scan within 60 s repeats the first instead of flipping.
export async function attPunch(staffId: number, name: string, dist?: number, by?: string): Promise<{ punch: AttPunch; repeat: boolean }> {
  const today = indiaToday();
  const key = attPunchKey(today.slice(0, 7));
  const list = await attGet<AttPunch[]>(key, []);
  const all = Array.isArray(list) ? [...list] : [];
  const mine = all.filter((p) => p.staffId === staffId && indiaDayOf(p.at) === today);
  const last = mine[mine.length - 1];
  if (last && Date.now() - new Date(last.at).getTime() < 60000) return { punch: last, repeat: true };
  const punch: AttPunch = { id: `att_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`, staffId, name, at: new Date().toISOString(), kind: last?.kind === "in" ? "out" : "in", ...(dist != null ? { dist: Math.round(dist * 1000) / 1000 } : {}), ...(by ? { by } : {}) };
  all.push(punch);
  await attSet(key, all);
  return { punch, repeat: false };
}

export async function attKiosk(): Promise<{ token: string; pin: string; createdAt: string } | null> {
  const k = await attGet<{ token?: string; pin?: string; createdAt?: string } | null>(ATT_KIOSK_KEY, null);
  return k?.token ? { token: k.token, pin: k.pin ?? "", createdAt: k.createdAt ?? "" } : null;
}

const AISLING_BASE_URL = (process.env.AISLING_URL || "https://web-production-b7ad1.up.railway.app").replace(/\/+$/, "");
export async function attStaff(): Promise<Array<{ id: number; full_name: string; department?: string; position?: string; employee_type?: string; status?: string }>> {
  const key = process.env.AISLING_API_KEY || "";
  if (!key) return [];
  try {
    const r = await fetch(`${AISLING_BASE_URL}/api/feed/staff`, { headers: { "x-portal-key": key, accept: "application/json" }, signal: AbortSignal.timeout(8000) });
    const body = (await r.json().catch(() => ({}))) as { staff?: Array<{ id: number; full_name: string; status?: string }> };
    return (Array.isArray(body.staff) ? body.staff : []).filter((m) => (m.status || "Active") === "Active");
  } catch { return []; }
}
