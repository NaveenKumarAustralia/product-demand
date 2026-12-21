// Monthly attendance workbook (Koku, 17 Dec 2026) — the same sheets the
// factory already keeps by hand, filled in from the iPad scans:
//  1. Attendance: staff × day, P / H / A, totals P A H (like Manoj's sheet)
//  2. Times: each day's IN – OUT and hours
//  3. Late: minutes late each day, COUNT, first 4 free, TIME cut, remark
//  4. Work: pieces each person finished each day in Factory Operations
// Download: /attendance/<token>/sheet?month=YYYY-MM (link in FO → Staff).
import type { LoaderFunctionArgs } from "react-router";
import ExcelJS from "exceljs";
import prisma from "../db.server";
import { ATT_DEFAULT_SHIFT, ATT_SHIFTS_KEY, attDay, attGet, attKiosk, attLateCut, attLeave, attPunchKey, attStaff, indiaDayOf, indiaToday, type AttPunch, type AttShift } from "../attendance.server";

const STAGE_KEYS = ["factory-cutting-v1", "factory-stitching-v1", "factory-kaaj-v1", "factory-kaajsew-v1", "factory-btnmark-v1", "factory-button-v1", "factory-finishing-v1", "factory-checking-v1", "factory-ironing-v1", "factory-folding-v1", "factory-labelling-v1", "factory-packing-v1"];

export const loader = async ({ params, request }: LoaderFunctionArgs) => {
  const k = await attKiosk();
  if (!k || params.token !== k.token) throw new Response("Link not valid", { status: 404 });
  const url = new URL(request.url);
  const month = /^\d{4}-\d{2}$/.test(url.searchParams.get("month") ?? "") ? String(url.searchParams.get("month")) : indiaToday().slice(0, 7);
  const [y, m] = month.split("-").map(Number);
  const days = new Date(y, m, 0).getDate();
  const today = indiaToday();
  const [punchesRaw, shiftsRaw, staffAll, stageRows] = await Promise.all([
    attGet<AttPunch[]>(attPunchKey(month), []),
    attGet<Record<string, AttShift>>(ATT_SHIFTS_KEY, {}),
    attStaff(),
    prisma.portalSetting.findMany({ where: { key: { in: STAGE_KEYS } }, select: { value: true } }).catch(() => []),
  ]);
  const punches = Array.isArray(punchesRaw) ? punchesRaw : [];
  const staff = (staffAll as Array<{ id: number; full_name: string; employee_type?: string }>).filter((s) => s.employee_type !== "Fabricator" && s.employee_type !== "Tailor") // rules are for fixed staff only.sort((a: { full_name: string }, b: { full_name: string }) => a.full_name.localeCompare(b.full_name));
  // Pieces done per person per day (FO "Done" date, India time).
  const work = new Map<string, number>();
  for (const r of stageRows) {
    for (const bySize of Object.values((r.value ?? {}) as Record<string, Record<string, Array<{ staffId?: number; qty?: number; returnedAt?: string }>>>)) {
      for (const list of Object.values(bySize ?? {})) for (const e of Array.isArray(list) ? list : []) {
        if (!e?.returnedAt || !e.staffId) continue;
        const d = indiaDayOf(e.returnedAt);
        if (d.slice(0, 7) !== month) continue;
        work.set(`${e.staffId}|${d}`, (work.get(`${e.staffId}|${d}`) ?? 0) + (Number(e.qty) || 0));
      }
    }
  }
  const dayStr = (d: number) => `${month}-${String(d).padStart(2, "0")}`;
  const wb = new ExcelJS.Workbook();
  const head = (ws: ExcelJS.Worksheet, extra: string[]) => {
    ws.addRow(["STAFF NAME", "SHIFT", ...Array.from({ length: days }, (_, i) => String(i + 1)), ...extra]);
    ws.getRow(1).font = { bold: true };
    ws.getColumn(1).width = 26; ws.getColumn(2).width = 12;
    for (let i = 3; i <= days + 2; i++) ws.getColumn(i).width = 6;
    ws.views = [{ state: "frozen", xSplit: 2, ySplit: 1 }];
  };
  const sAtt = wb.addWorksheet("Attendance"); head(sAtt, ["P", "A", "H", "Leave days", "Paid (4)", "Unpaid (up to 3)", "Over 7 (cut ×2)"]);
  const sTime = wb.addWorksheet("Times"); head(sTime, ["Hours"]);
  for (let i = 3; i <= days + 2; i++) sTime.getColumn(i).width = 22;
  const sLate = wb.addWorksheet("Late"); head(sLate, ["Late ≤10 min", "Late >10 min", "Half-day cuts"]);
  const sWork = wb.addWorksheet("Work"); head(sWork, ["Total pcs"]);
  const fill = (c: string) => ({ type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: c } });
  for (const s of staff) {
    const shift = { ...ATT_DEFAULT_SHIFT, ...(shiftsRaw?.[String(s.id)] ?? {}) };
    const mine = punches.filter((p) => p.staffId === s.id).sort((a, b) => a.at.localeCompare(b.at));
    let P = 0, A = 0, H = 0, hours = 0, pcs = 0;
    const lateMins: number[] = [];
    const att: string[] = [], times: string[] = [], late: Array<number | string> = [], wk: Array<number | string> = [];
    const pinDays = new Set<number>(); // days a PIN was used instead of the face
    for (let d = 1; d <= days; d++) {
      const ds = dayStr(d);
      if (ds > today) { att.push(""); times.push(""); late.push(""); wk.push(""); continue; }
      const dayP = mine.filter((p) => indiaDayOf(p.at) === ds);
      if (dayP.some((p) => p.by === "PIN")) pinDays.add(d);
      const r = attDay(dayP, shift);
      att.push(r.status);
      if (r.status === "P") P++; else if (r.status === "H") H++; else A++;
      hours += r.hours;
      // Every IN → OUT of the day, so time out in the middle shows (e.g. 09:02–13:00, 15:05–18:30).
      const segs: string[] = [];
      let openAt = "";
      const hm = (iso: string) => new Date(new Date(iso).getTime() + 5.5 * 3600 * 1000).toISOString().slice(11, 16);
      for (const p of dayP) { if (p.kind === "in") openAt = hm(p.at); else if (openAt) { segs.push(`${openAt}–${hm(p.at)}`); openAt = ""; } }
      if (openAt) segs.push(`${openAt}–?`);
      times.push(segs.length ? `${segs.join(", ")}${pinDays.has(d) ? " PIN" : ""}` : "");
      if (r.status !== "A") lateMins.push(r.late);
      late.push(r.late > 0 ? r.late : "");
      const w = work.get(`${s.id}|${ds}`) ?? 0;
      pcs += w;
      wk.push(w || "");
    }
    const cut = attLateCut(lateMins);
    const lv = attLeave(A, H);
    const shiftTxt = `${shift.start}-${shift.end}`;
    const ra = sAtt.addRow([s.full_name, shiftTxt, ...att, P, A, H, lv.total, lv.paid, lv.unpaid, lv.over || ""]);
    att.forEach((v, i) => { const c = ra.getCell(i + 3); c.alignment = { horizontal: "center" }; if (v === "A") c.fill = fill("FFFECACA"); else if (v === "H") c.fill = fill("FFFEF3C7"); if (pinDays.has(i + 1)) { c.fill = fill("FFBFDBFE"); c.value = `${v}*`; } });
    sTime.addRow([s.full_name, shiftTxt, ...times, Math.round(hours * 10) / 10]);
    sLate.addRow([s.full_name, shiftTxt, ...late, cut.small, cut.big, cut.halfDays || ""]);
    sWork.addRow([s.full_name, shiftTxt, ...wk, pcs]);
  }
  sLate.addRow([]);
  sLate.addRow(["Rule (from 1 Oct 2025): up to 10 min late is free 4 times a month; a 5th small late or any late over 10 min = half a day's pay."]);
  sAtt.addRow([]);
  sAtt.addRow(["* + blue = that day the PIN was used instead of the face (check it)"]);
  sAtt.addRow(["Leave: 4 paid a month (dates set by the company), up to 7 in all (3 unpaid); each day past 7 is cut double. Half days count ½. Annual leave (12 days after 12 months) is not counted here."]);
  sAtt.addRow(["P = present (up to 2 h short) · H = half day (3 h or more worked) · A = absent / no scan"]);
  const buf = Buffer.from(await wb.xlsx.writeBuffer());
  return new Response(buf as unknown as BodyInit, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="attendance-${month}.xlsx"`,
    },
  });
};
