import prisma from "./db.server";

// Extra work of factory staff ("Cleaning, 2 hrs"), written by the heads inside
// their Daily Report (Koku 1 Jan 2027). Piece work is recorded by Factory
// Operations; this is everything else. Same record as FO → Staff → person →
// Daily work and the staff's own phone page (/daily/<token>).
const LOG_KEY = "factory-worklog-v1";
const TASKS_KEY = "factory-task-list-v1";
const DEFAULT_TASKS = [
  "Fabric shifting / stacking", "Fabric checking", "Alteration / repair", "Sampling",
  "Ordering trims (zips, buttons, labels)", "Production Portal entries", "Stock count", "Loading / unloading",
  "Machine maintenance", "Cleaning", "Supervision", "Other",
];
export type ExtraWork = { id: string; staffId: number; name: string; date: string; task: string; hours: number; note?: string; at: string; by: string; byId?: string };
export type ExtraStaff = { id: number; name: string; type: string; position: string };

async function getJson<T>(key: string, fallback: T): Promise<T> {
  const row = await prisma.portalSetting.findUnique({ where: { key }, select: { value: true } });
  return (row?.value ?? fallback) as T;
}
export async function listExtraWork(): Promise<ExtraWork[]> {
  const v = await getJson<ExtraWork[]>(LOG_KEY, []);
  return Array.isArray(v) ? v : [];
}
export async function extraTasks(): Promise<string[]> {
  const v = await getJson<string[]>(TASKS_KEY, DEFAULT_TASKS);
  return Array.isArray(v) && v.length ? v : DEFAULT_TASKS;
}

// Active staff from Aisling Equation (names and job only).
export async function extraStaff(): Promise<{ staff: ExtraStaff[]; error?: string }> {
  const key = process.env.AISLING_API_KEY || "";
  if (!key) return { staff: [], error: "Not connected to Aisling" };
  const base = (process.env.AISLING_URL || "https://web-production-b7ad1.up.railway.app").replace(/\/+$/, "");
  try {
    const r = await fetch(`${base}/api/feed/staff`, { headers: { "x-portal-key": key, accept: "application/json" }, signal: AbortSignal.timeout(8000) });
    const body = (await r.json().catch(() => ({}))) as { staff?: Array<Record<string, unknown>> };
    if (!r.ok || !Array.isArray(body.staff)) return { staff: [], error: "Aisling did not answer" };
    const staff = body.staff
      .filter((m) => String(m.status || "Active") === "Active" && String(m.full_name ?? "").trim())
      .map((m) => ({ id: Number(m.id), name: String(m.full_name).trim(), type: String(m.employee_type || "Fixed Staff"), position: String(m.position ?? "") }))
      .sort((a, b) => a.name.localeCompare(b.name));
    return { staff };
  } catch { return { staff: [], error: "Aisling did not answer" }; }
}

export async function addExtraWork(x: { people: unknown; task: string; hours: number; date: string; by: string; byId: string }): Promise<{ ok: true; added: ExtraWork[] } | { error: string }> {
  const seen = new Set<number>();
  const people = (Array.isArray(x.people) ? x.people : []).slice(0, 60)
    .map((p) => ({ id: Number(p?.id) || 0, name: String(p?.name ?? "").trim().slice(0, 100) }))
    .filter((p) => p.id > 0 && p.name && !seen.has(p.id) && seen.add(p.id));
  const task = x.task.replace(/\s+/g, " ").trim().slice(0, 120);
  const hours = Math.round(x.hours * 4) / 4;
  if (!people.length || !task || !(hours > 0 && hours <= 24)) return { error: "Pick the person, the work and the hours" };
  const at = new Date().toISOString();
  const added: ExtraWork[] = people.map((p) => ({
    id: `log_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`,
    staffId: p.id, name: p.name, date: x.date, task, hours, at, by: x.by, byId: x.byId,
  }));
  // One database step (append), so heads saving at the same moment can't lose
  // each other's lines.
  await prisma.$executeRaw`
    INSERT INTO "PortalSetting" ("key", "value", "updatedAt") VALUES (${LOG_KEY}, ${JSON.stringify(added)}::jsonb, now())
    ON CONFLICT ("key") DO UPDATE SET "updatedAt" = now(),
      "value" = CASE WHEN jsonb_typeof("PortalSetting"."value") = 'array' THEN "PortalSetting"."value" ELSE '[]'::jsonb END || EXCLUDED."value"`;
  return { ok: true, added };
}

// A head can take back only what they wrote themselves, and only today's.
export async function removeExtraWork(id: string, byId: string, date: string): Promise<void> {
  if (!id) return;
  await prisma.$executeRaw`
    UPDATE "PortalSetting" SET "updatedAt" = now(), "value" = COALESCE((
      SELECT jsonb_agg(e ORDER BY n) FROM jsonb_array_elements("value") WITH ORDINALITY AS t(e, n)
      WHERE NOT (e->>'id' = ${id} AND e->>'byId' = ${byId} AND e->>'date' = ${date})), '[]'::jsonb)
    WHERE "key" = ${LOG_KEY} AND jsonb_typeof("value") = 'array'`;
}
