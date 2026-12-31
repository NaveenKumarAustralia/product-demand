import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { portalUserIdFromRequest } from "../portal-auth.server";
import { PORTAL_USERS_KEY, normalizePortalMessageUsers, taggedUsersFromText } from "../portal-messages.server";
import { addExtraWork, extraStaff, extraTasks, listExtraWork, removeExtraWork } from "../extra-work.server";

// Daily Reports (Koku 21 Dec 2026): factory heads (Manoj, Amit, Pooja, Bablu …)
// write one report a day in the portal. Two ticks on each account in
// Settings → Users decide who does what:
//   canSendDailyReport  → this account is a head and gets the report form
//   canSeeDailyReports  → this account reads everyone's reports (Koku, Girish)
// The Super Admin always sees all reports.
export const DAILY_REPORTS_KEY = "daily-reports-v1";

// Standard points (used when a head's account has no own points set in Settings → Users).
export const DEFAULT_DAILY_REPORT_POINTS = [
  "आज टीम ने क्या पूरा किया (कुल पीस, हर ऑर्डर अलग नहीं)",
  "टीम में किसने क्या किया",
  "मास्टरों और स्टाफ के साथ काम कैसा रहा",
  "आज मैंने हेड के तौर पर क्या किया",
  "क्या अटका और कैसे सुलझाया",
  "पोर्टल में क्या दिक्कत आई",
  "कल का प्लान",
  "सुझाव",
];
// hi / en: the same answer in Hindi and English (Koku 22 Dec 2026) — staff speak or
// write in either language, the portal's AI fills the other, readers pick a language.
export type DailyReportAnswer = { q: string; a: string; own?: boolean; audio?: string[]; hi?: string; en?: string; qHi?: string; qEn?: string };

async function translateBoth(items: Array<{ q: string; a: string; own?: boolean }>): Promise<Array<{ hi: string; en: string; qHi?: string; qEn?: string }> | null> {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key || !items.length) return null;
  const model = process.env.ANTHROPIC_MODEL || "claude-sonnet-5";
  const input = items.map((x, i) => ({ i, text: x.a, ...(x.own && x.q ? { title: x.q } : {}) }));
  const prompt = `These are parts of a daily work report from a garment-factory department head in India (cutting, stitching, kaaj/button, checking, ironing, packing, fabric). Each part may be in Hindi, English or Hinglish, and may come from speech-to-text, so fix obvious speech-to-text mistakes but never add or drop facts. For every part give the same meaning in BOTH simple Hindi (Devanagari; common English work words like cutting, order, portal may stay as they are) and simple English. Keep names, numbers and @tags (like @Koku) exactly. If a part has a "title", translate it too.\n\nReply with JSON only: [{"i":0,"hi":"...","en":"...","titleHi":"...","titleEn":"..."}, ...] (title fields only when a title was given).\n\n${JSON.stringify(input)}`;
  try {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json" },
      body: JSON.stringify({ model, max_tokens: 4000, messages: [{ role: "user", content: prompt }] }),
      signal: AbortSignal.timeout(45_000),
    });
    if (!res.ok) return null;
    const j = (await res.json()) as { content?: Array<{ type?: string; text?: string }> };
    const text = (j.content ?? []).filter((c) => c.type === "text").map((c) => c.text ?? "").join("");
    const m = text.match(/\[[\s\S]*\]/);
    if (!m) return null;
    const arr = JSON.parse(m[0]) as Array<{ i?: number; hi?: string; en?: string; titleHi?: string; titleEn?: string }>;
    return items.map((_, i) => {
      const r = arr.find((x) => Number(x.i) === i) ?? {};
      return { hi: String(r.hi ?? "").trim(), en: String(r.en ?? "").trim(), ...(r.titleHi ? { qHi: String(r.titleHi).trim() } : {}), ...(r.titleEn ? { qEn: String(r.titleEn).trim() } : {}) };
    });
  } catch { return null; }
}
// Voice recordings (Koku 22 Dec 2026): each clip is stored on its own key so the
// reports list stays small; played back via GET /api/daily-reports?audio=<id>.
const AUDIO_KEY = (id: string) => `daily-report-audio:${id}`;
const MAX_CLIP_CHARS = 6_000_000; // ~4.5 MB audio
export type DailyReport = {
  id: string;
  userId: string;
  userName: string;
  date: string; // YYYY-MM-DD, India date
  at: string; // ISO of last save
  createdAt: string;
  answers: DailyReportAnswer[];
};

type RawUser = { id: string; name: string; role: string; active: boolean; canSendDailyReport: boolean; canSeeDailyReports: boolean; points: string[] };

async function currentUser(request: Request): Promise<RawUser | null> {
  const setting = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
  const id = portalUserIdFromRequest(request, setting?.value);
  if (!id) return null;
  const list = Array.isArray(setting?.value) ? (setting!.value as Array<Record<string, unknown>>) : [];
  const u = list.find((x) => x && String(x.id ?? "") === id);
  if (!u || u.active === false) return null;
  return {
    id,
    name: String(u.name ?? "").trim(),
    role: String(u.role ?? "user"),
    active: true,
    canSendDailyReport: Boolean(u.canSendDailyReport),
    canSeeDailyReports: Boolean(u.canSeeDailyReports),
    points: (() => {
      const own = String(u.dailyReportPoints ?? "").split("\n").map((x) => x.trim()).filter(Boolean);
      return own.length ? own : DEFAULT_DAILY_REPORT_POINTS;
    })(),
  };
}

function indiaToday(): string {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
}

async function loadReports(): Promise<DailyReport[]> {
  const s = await prisma.portalSetting.findUnique({ where: { key: DAILY_REPORTS_KEY }, select: { value: true } });
  return Array.isArray(s?.value) ? (s!.value as unknown as DailyReport[]) : [];
}

function canSeeAll(u: RawUser) {
  return u.role === "superadmin" || u.canSeeDailyReports;
}

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const u = await currentUser(request);
  if (!u) return Response.json({ error: "Please log in" }, { status: 401 });
  const audioId = new URL(request.url).searchParams.get("audio");
  if (audioId) {
    if (!/^[A-Za-z0-9_-]{6,80}$/.test(audioId)) return new Response("Not found", { status: 404 });
    const row = await prisma.portalSetting.findUnique({ where: { key: AUDIO_KEY(audioId) }, select: { value: true } });
    const v = (row?.value ?? null) as { userId?: string; data?: string } | null;
    if (!v?.data) return new Response("Not found", { status: 404 });
    if (!canSeeAll(u) && v.userId !== u.id) return new Response("No access", { status: 403 });
    const m = /^data:([^;,]+)[^,]*;base64,(.*)$/s.exec(v.data);
    if (!m) return new Response("Bad audio", { status: 500 });
    const bytes = Buffer.from(m[2], "base64");
    return new Response(bytes, { headers: { "Content-Type": m[1], "Content-Length": String(bytes.length), "Cache-Control": "private, max-age=86400" } });
  }
  if (!canSeeAll(u) && !u.canSendDailyReport) return Response.json({ error: "No access" }, { status: 403 });
  // Names for the "Extra work" picker; asked for on its own because the list
  // comes from Aisling Equation and must not slow the page down.
  if (new URL(request.url).searchParams.get("staff")) return Response.json(await extraStaff());
  const all = await loadReports();
  const visible = canSeeAll(u) ? all : all.filter((r) => r.userId === u.id);
  visible.sort((a, b) => (b.date.localeCompare(a.date)) || a.userName.localeCompare(b.userName));
  // People a head can @tag so they get a notification (Koku 22 Dec 2026):
  // everyone who reads reports (Super Admin + "can see all" accounts).
  const usersRow = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
  const rawUsers = Array.isArray(usersRow?.value) ? (usersRow!.value as Array<Record<string, unknown>>) : [];
  const taggable = rawUsers
    // Only accounts ticked "Can see everyone's Daily Reports" (not every Super Admin).
    .filter((x) => x && x.active !== false && String(x.id ?? "") !== u.id && Boolean(x.canSeeDailyReports))
    .map((x) => ({ id: String(x.id), name: String(x.name ?? "").trim() }))
    .filter((x) => x.name);
  // Extra work (Koku 1 Jan 2027): the same record as FO → Staff → Daily work.
  // Heads get today's list from everyone (so nothing is written twice) and
  // their own older ones; readers get all.
  const today = indiaToday();
  const extraAll = await listExtraWork();
  const extra = canSeeAll(u) ? extraAll : extraAll.filter((l) => l.date === today || l.byId === u.id);
  return Response.json({
    taggable,
    extra,
    tasks: await extraTasks(),
    reports: visible,
    today,
    me: { id: u.id, name: u.name, canSend: u.canSendDailyReport, canSeeAll: canSeeAll(u), points: u.points },
  });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  const u = await currentUser(request);
  if (!u) return Response.json({ error: "Please log in" }, { status: 401 });
  if (!u.canSendDailyReport) return Response.json({ error: "Only heads can send a daily report" }, { status: 403 });
  const form = await request.formData();
  const intent = String(form.get("intent") ?? "");
  if (intent === "extra_add") {
    let people: unknown = [];
    try { people = JSON.parse(String(form.get("people") ?? "[]")); } catch { /* empty */ }
    const res = await addExtraWork({ people, task: String(form.get("task") ?? ""), hours: Number(form.get("hours")), date: indiaToday(), by: u.name, byId: u.id });
    return Response.json(res, { status: "error" in res ? 400 : 200 });
  }
  if (intent === "extra_remove") {
    await removeExtraWork(String(form.get("id") ?? ""), u.id, indiaToday());
    return Response.json({ ok: true });
  }
  let answers: DailyReportAnswer[] = [];
  try {
    const raw = JSON.parse(String(form.get("answers") ?? "[]"));
    if (Array.isArray(raw)) {
      const out: DailyReportAnswer[] = [];
      for (const x of raw.slice(0, 40)) {
        const audio: string[] = Array.isArray(x?.audio) ? x.audio.map(String).filter((id: string) => /^[A-Za-z0-9_-]{6,80}$/.test(id)).slice(0, 10) : [];
        // New clips arrive as data URLs; each is saved on its own key.
        const fresh: unknown[] = Array.isArray(x?.audioNew) ? x.audioNew.slice(0, 10) : [];
        for (const d of fresh) {
          const data = String(d ?? "");
          if (!/^data:audio\//.test(data) || data.length > MAX_CLIP_CHARS) continue;
          const id = `${u.id.replace(/[^A-Za-z0-9]/g, "").slice(0, 12)}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
          await prisma.portalSetting.create({ data: { key: AUDIO_KEY(id), value: { userId: u.id, at: new Date().toISOString(), data } } });
          audio.push(id);
        }
        const a = String(x?.a ?? "").trim().slice(0, 4000);
        if (!a && !audio.length) continue;
        out.push({ q: String(x?.q ?? "").trim().slice(0, 300), a, ...(x?.own ? { own: true } : {}), ...(audio.length ? { audio } : {}) });
      }
      answers = out;
    }
  } catch { /* empty */ }
  const date = indiaToday();
  if (!answers.length && !(await listExtraWork()).some((l) => l.byId === u.id && l.date === date)) return Response.json({ error: "Report is empty" }, { status: 400 });
  const now = new Date().toISOString();
  const before = (await loadReports()).find((r) => r.userId === u.id && r.date === date);
  // Hindi + English of every written answer. Unchanged answers keep their
  // earlier translation; if the AI is down the report still saves (original only).
  {
    const prev = before?.answers ?? [];
    const need: number[] = [];
    answers.forEach((x, k) => {
      if (!x.a) return;
      const old = prev.find((p) => p.q === x.q && p.a === x.a && (p.hi || p.en));
      if (old) { x.hi = old.hi; x.en = old.en; if (old.qHi) x.qHi = old.qHi; if (old.qEn) x.qEn = old.qEn; }
      else need.push(k);
    });
    if (need.length) {
      const tr = await translateBoth(need.map((k) => answers[k]));
      if (tr) need.forEach((k, n) => {
        const t = tr[n];
        if (t.hi) answers[k].hi = t.hi;
        if (t.en) answers[k].en = t.en;
        if (t.qHi) answers[k].qHi = t.qHi;
        if (t.qEn) answers[k].qEn = t.qEn;
      });
    }
  }
  // All heads write in the same last minutes of the shift, and the translation
  // above can take a while: read the list again under a lock and change only
  // this head's report, so two reports sent together can't wipe each other.
  await prisma.portalSetting.createMany({ data: [{ key: DAILY_REPORTS_KEY, value: [] }], skipDuplicates: true });
  const updated = await prisma.$transaction(async (tx) => {
    await tx.$queryRaw`SELECT "key" FROM "PortalSetting" WHERE "key" = ${DAILY_REPORTS_KEY} FOR UPDATE`;
    const row = await tx.portalSetting.findUnique({ where: { key: DAILY_REPORTS_KEY }, select: { value: true } });
    const all = Array.isArray(row?.value) ? (row!.value as unknown as DailyReport[]) : [];
    const i = all.findIndex((r) => r.userId === u.id && r.date === date);
    if (i >= 0) all[i] = { ...all[i], userName: u.name, at: now, answers };
    else all.push({ id: `${u.id}-${date}`, userId: u.id, userName: u.name, date, at: now, createdAt: now, answers });
    await tx.portalSetting.update({ where: { key: DAILY_REPORTS_KEY }, data: { value: all as unknown as object } });
    return i >= 0;
  });
  // @tags → one notification per tagged person (re-sent fresh on each update,
  // unread old ones for this report replaced). Never to the writer.
  try {
    const reportId = `${u.id}-${date}`;
    const usersRow = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
    const users = normalizePortalMessageUsers(usersRow?.value);
    const tagged = new Map<string, { id: string; name: string; lines: string[] }>();
    for (const x of answers) {
      for (const t of taggedUsersFromText(x.a, users)) {
        if (t.id === u.id) continue;
        const e = tagged.get(t.id) ?? { id: t.id, name: t.name, lines: [] };
        e.lines.push(x.q ? `${x.q}: ${x.a}` : x.a);
        tagged.set(t.id, e);
      }
    }
    await prisma.portalMessage.deleteMany({ where: { entityType: "daily_report", entityKey: reportId, readAt: null } });
    if (tagged.size) {
      await prisma.portalMessage.createMany({
        data: Array.from(tagged.values()).map((t) => ({
          userId: t.id,
          userName: t.name,
          entityType: "daily_report",
          entityKey: reportId,
          orderId: 0,
          field: "daily_report",
          fromName: u.name,
          productTitle: `Daily report · ${u.name} · ${date}`,
          body: t.lines.join("\n\n").slice(0, 4000),
        })),
      });
    }
  } catch (e) { console.warn("[daily report tags] skipped:", e); }
  await prisma.activityLog.create({
    data: { action: updated ? "daily_report_updated" : "daily_report_sent", entity: "daily_report", entityId: `${u.id}-${date}`, entityName: `Daily report ${date}`, userName: u.name },
  }).catch(() => {});
  return Response.json({ ok: true, date, updated });
};
