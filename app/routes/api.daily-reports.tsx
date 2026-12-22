import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { PORTAL_USERS_KEY, normalizePortalMessageUsers, taggedUsersFromText } from "../portal-messages.server";

// Daily Reports (Koku 21 Dec 2026): factory heads (Manoj, Amit, Pooja, Bablu …)
// write one report a day in the portal. Two ticks on each account in
// Settings → Users decide who does what:
//   canSendDailyReport  → this account is a head and gets the report form
//   canSeeDailyReports  → this account reads everyone's reports (Koku, Girish)
// The Super Admin always sees all reports.
export const DAILY_REPORTS_KEY = "daily-reports-v1";
const PORTAL_USER_COOKIE = "supplier_portal_user";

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
export type DailyReportAnswer = { q: string; a: string; own?: boolean };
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

function cookieValue(request: Request, name: string): string | null {
  const cookie = request.headers.get("cookie") ?? "";
  for (const part of cookie.split(";")) {
    const [k, ...rest] = part.trim().split("=");
    if (k === name) return rest.join("=");
  }
  return null;
}

async function currentUser(request: Request): Promise<RawUser | null> {
  const id = decodeURIComponent(cookieValue(request, PORTAL_USER_COOKIE) ?? "");
  if (!id) return null;
  const setting = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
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
  if (!canSeeAll(u) && !u.canSendDailyReport) return Response.json({ error: "No access" }, { status: 403 });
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
  return Response.json({
    taggable,
    reports: visible,
    today: indiaToday(),
    me: { id: u.id, name: u.name, canSend: u.canSendDailyReport, canSeeAll: canSeeAll(u), points: u.points },
  });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  const u = await currentUser(request);
  if (!u) return Response.json({ error: "Please log in" }, { status: 401 });
  if (!u.canSendDailyReport) return Response.json({ error: "Only heads can send a daily report" }, { status: 403 });
  const form = await request.formData();
  let answers: DailyReportAnswer[] = [];
  try {
    const raw = JSON.parse(String(form.get("answers") ?? "[]"));
    if (Array.isArray(raw)) {
      answers = raw.slice(0, 40).map((x) => ({
        q: String(x?.q ?? "").trim().slice(0, 300),
        a: String(x?.a ?? "").trim().slice(0, 4000),
        ...(x?.own ? { own: true } : {}),
      })).filter((x) => x.a);
    }
  } catch { /* empty */ }
  if (!answers.length) return Response.json({ error: "Report is empty" }, { status: 400 });
  const date = indiaToday();
  const now = new Date().toISOString();
  const all = await loadReports();
  const i = all.findIndex((r) => r.userId === u.id && r.date === date);
  if (i >= 0) {
    all[i] = { ...all[i], userName: u.name, at: now, answers };
  } else {
    all.push({ id: `${u.id}-${date}`, userId: u.id, userName: u.name, date, at: now, createdAt: now, answers });
  }
  await prisma.portalSetting.upsert({
    where: { key: DAILY_REPORTS_KEY },
    create: { key: DAILY_REPORTS_KEY, value: all as unknown as object },
    update: { value: all as unknown as object },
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
    data: { action: i >= 0 ? "daily_report_updated" : "daily_report_sent", entity: "daily_report", entityId: `${u.id}-${date}`, entityName: `Daily report ${date}`, userName: u.name },
  }).catch(() => {});
  return Response.json({ ok: true, date, updated: i >= 0 });
};
