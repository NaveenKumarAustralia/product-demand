import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { PORTAL_USERS_KEY } from "../portal-messages.server";

// Daily Reports (Koku 21 Dec 2026): factory heads (Manoj, Amit, Pooja, Bablu …)
// write one report a day in the portal. Two ticks on each account in
// Settings → Users decide who does what:
//   canSendDailyReport  → this account is a head and gets the report form
//   canSeeDailyReports  → this account reads everyone's reports (Koku, Girish)
// The Super Admin always sees all reports.
export const DAILY_REPORTS_KEY = "daily-reports-v1";
const PORTAL_USER_COOKIE = "supplier_portal_user";

export const DAILY_REPORT_FIELDS = [
  "done", "team", "masters", "myWork", "stuck", "portal", "fabric", "tomorrow", "ideas",
] as const;
export type DailyReportField = typeof DAILY_REPORT_FIELDS[number];
export type DailyReport = {
  id: string;
  userId: string;
  userName: string;
  date: string; // YYYY-MM-DD, India date
  at: string; // ISO of last save
  createdAt: string;
  fields: Partial<Record<DailyReportField, string>>;
};

type RawUser = { id: string; name: string; role: string; active: boolean; canSendDailyReport: boolean; canSeeDailyReports: boolean };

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
  return Response.json({
    reports: visible,
    today: indiaToday(),
    me: { id: u.id, name: u.name, canSend: u.canSendDailyReport, canSeeAll: canSeeAll(u) },
  });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  const u = await currentUser(request);
  if (!u) return Response.json({ error: "Please log in" }, { status: 401 });
  if (!u.canSendDailyReport) return Response.json({ error: "Only heads can send a daily report" }, { status: 403 });
  const form = await request.formData();
  const fields: Partial<Record<DailyReportField, string>> = {};
  for (const f of DAILY_REPORT_FIELDS) {
    const v = String(form.get(f) ?? "").trim().slice(0, 4000);
    if (v) fields[f] = v;
  }
  if (!Object.keys(fields).length) return Response.json({ error: "Report is empty" }, { status: 400 });
  const date = indiaToday();
  const now = new Date().toISOString();
  const all = await loadReports();
  const i = all.findIndex((r) => r.userId === u.id && r.date === date);
  if (i >= 0) {
    all[i] = { ...all[i], userName: u.name, at: now, fields };
  } else {
    all.push({ id: `${u.id}-${date}`, userId: u.id, userName: u.name, date, at: now, createdAt: now, fields });
  }
  await prisma.portalSetting.upsert({
    where: { key: DAILY_REPORTS_KEY },
    create: { key: DAILY_REPORTS_KEY, value: all as unknown as object },
    update: { value: all as unknown as object },
  });
  await prisma.activityLog.create({
    data: { action: i >= 0 ? "daily_report_updated" : "daily_report_sent", entity: "daily_report", entityId: `${u.id}-${date}`, entityName: `Daily report ${date}`, userName: u.name },
  }).catch(() => {});
  return Response.json({ ok: true, date, updated: i >= 0 });
};
