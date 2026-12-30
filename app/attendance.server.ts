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

// ── Shifts + monthly sheet (Koku, 17 Dec 2026) ──
// Each person's shift (start / end, India time). Default 09:00–18:00.
export const ATT_SHIFTS_KEY = "attendance-shifts-v1"; // { [staffId]: { start: "HH:MM", end: "HH:MM" } }
export type AttShift = { start: string; end: string };
// Pushkar factory rules (from 1 Oct 2025): 9:00 – 6:30, tea 11:00–11:10 and
// 4:00–4:10 (paid), lunch 1:00–1:30 (not counted as work).
export const ATT_DEFAULT_SHIFT: AttShift = { start: "09:00", end: "18:30" };
const LUNCH = { start: 13 * 60, end: 13 * 60 + 30 };
const mins = (hhmm: string) => { const [h, m] = hhmm.split(":").map(Number); return (h || 0) * 60 + (m || 0); };
const indiaMinutesOf = (iso: string) => { const d = new Date(new Date(iso).getTime() + 5.5 * 3600 * 1000); return d.getUTCHours() * 60 + d.getUTCMinutes(); };
const hhmm = (iso: string) => { const d = new Date(new Date(iso).getTime() + 5.5 * 3600 * 1000); return `${String(d.getUTCHours()).padStart(2, "0")}:${String(d.getUTCMinutes()).padStart(2, "0")}`; };

// One day for one person, the way the factory already marks it (Manoj's
// sheets): P / H / A, plus minutes late (in after shift start) and left early.
export function attDay(punches: AttPunch[], shift: AttShift) {
  const ins = punches.filter((p) => p.kind === "in"), outs = punches.filter((p) => p.kind === "out");
  if (!ins.length) return { status: "A" as const, inAt: "", outAt: "", hours: 0, late: 0, early: 0 };
  const first = ins[0].at, last = outs.length ? outs[outs.length - 1].at : "";
  // Worked time = sum of each IN → next OUT (breaks taken out by scanning).
  let worked = 0;
  let open: string | null = null;
  for (const p of punches) {
    if (p.kind === "in") open = p.at;
    else if (open) { worked += (new Date(p.at).getTime() - new Date(open).getTime()) / 60000; open = null; }
  }
  const lunchIn = (a: number, b: number) => Math.max(0, Math.min(b, LUNCH.end) - Math.max(a, LUNCH.start));
  const shiftMins = Math.max(60, mins(shift.end) - mins(shift.start) - lunchIn(mins(shift.start), mins(shift.end)));
  if (open && !last) worked = Math.max(worked, mins(shift.end) - indiaMinutesOf(open)); // never scanned out: count to shift end
  worked -= lunchIn(indiaMinutesOf(first), last ? indiaMinutesOf(last) : mins(shift.end)); // lunch isn't work
  const late = Math.max(0, indiaMinutesOf(first) - mins(shift.start));
  const early = last ? Math.max(0, mins(shift.end) - indiaMinutesOf(last)) : 0;
  const short = Math.max(0, shiftMins - worked);
  // Up to 2 h short = P (lateness is cut separately on the Late sheet);
  // at least 3 h worked = H (half day); less = A.
  const status = short <= 120 ? "P" : worked >= 180 ? "H" : "A";
  return { status: status as "P" | "H" | "A", inAt: hhmm(first), outAt: last ? hhmm(last) : "", hours: Math.round((worked / 60) * 10) / 10, late, early };
}

// Factory late rule (1 Oct 2025): up to 10 min late is allowed 4 times a
// month; a 5th small late, or any late of more than 10 min = half a day's pay.
export function attLateCut(lateMinutesByDay: number[]) {
  const small = lateMinutesByDay.filter((m) => m > 0 && m <= 10).length;
  const big = lateMinutesByDay.filter((m) => m > 10).length;
  const halfDays = Math.max(0, small - 4) + big;
  return { small, big, halfDays };
}

// Monthly leave rule: 4 paid leaves (dates set by the company), up to 7 in
// all; the rest is unpaid. Days past 7 are only flagged — Koku dropped the
// double cut (31 Dec 2026). Half days count ½. Attendance only: pay amounts are
// worked out in Aisling Equation, never shown in the portal.
export function attLeave(absentDays: number, halfDays: number) {
  const total = absentDays + halfDays / 2;
  const paid = Math.min(4, total);
  const unpaid = Math.max(0, total - 4);
  const over = Math.max(0, total - 7);
  return { total, paid, unpaid, over };
}

// Personal 4-digit PINs: when the face isn't read, staff type their PIN on
// the iPad. Punches made that way are marked "PIN" in every report.
export const ATT_PINS_KEY = "attendance-pins-v1"; // { [staffId]: "1234" }
export async function attMakePins(staffIds: number[]): Promise<Record<string, string>> {
  const cur = await attGet<Record<string, string>>(ATT_PINS_KEY, {});
  const pins: Record<string, string> = { ...(cur && typeof cur === "object" ? cur : {}) };
  const used = new Set(Object.values(pins));
  for (const id of staffIds) {
    if (pins[String(id)]) continue;
    let pin = "";
    do { pin = String(1000 + Math.floor(Math.random() * 9000)); } while (used.has(pin));
    used.add(pin); pins[String(id)] = pin;
  }
  await attSet(ATT_PINS_KEY, pins);
  return pins;
}
