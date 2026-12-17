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
import { ATT_DEFAULT_SHIFT, ATT_SHIFTS_KEY, attDay, attGet, attKiosk, attLateCut, attPunchKey, attStaff, indiaDayOf, indiaToday, type AttPunch, type AttShift } from "../attendance.server";

const STAGE_KEYS = ["factory-cutting-v1", "factory-stitching-v1", "factory-finishing-v1", "factory-checking-v1", "factory-ironing-v1", "factory-labelling-v1", "factory-packing-v1"];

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
  const staff = (staffAll as Array<{ id: number; full_name: string; employee_type?: string }>).filter((s) => s.employee_type !== "Fabricator").sort((a: { full_name: string }, b: { full_name: string }) => a.full_name.localeCompare(b.full_name));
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
  const sAtt = wb.addWorksheet("Attendance"); head(sAtt, ["P", "A", "H"]);
  const sTime = wb.addWorksheet("Times"); head(sTime, ["Hours"]);
  for (let i = 3; i <= days + 2; i++) sTime.getColumn(i).width = 13;
  const sLate = wb.addWorksheet("Late"); head(sLate, ["COUNT", "REMOVE 4", "TIME (h)", "REMARK"]);
  const sWork = wb.addWorksheet("Work"); head(sWork, ["Total pcs"]);
  const fill = (c: string) => ({ type: "pattern" as const, pattern: "solid" as const, fgColor: { argb: c } });
  for (const s of staff) {
    const shift = { ...ATT_DEFAULT_SHIFT, ...(shiftsRaw?.[String(s.id)] ?? {}) };
    const mine = punches.filter((p) => p.staffId === s.id).sort((a, b) => a.at.localeCompare(b.at));
    let P = 0, A = 0, H = 0, hours = 0, lateDays = 0, pcs = 0;
    const att: string[] = [], times: string[] = [], late: Array<number | string> = [], wk: Array<number | string> = [];
    for (let d = 1; d <= days; d++) {
      const ds = dayStr(d);
      if (ds > today) { att.push(""); times.push(""); late.push(""); wk.push(""); continue; }
      const r = attDay(mine.filter((p) => indiaDayOf(p.at) === ds), shift);
      att.push(r.status);
      if (r.status === "P") P++; else if (r.status === "H") H++; else A++;
      hours += r.hours;
      times.push(r.inAt ? `${r.inAt}–${r.outAt || "?"}` : "");
      if (r.late > 0) lateDays++;
      late.push(r.late > 0 ? r.late : "");
      const w = work.get(`${s.id}|${ds}`) ?? 0;
      pcs += w;
      wk.push(w || "");
    }
    const cut = attLateCut(lateDays);
    const shiftTxt = `${shift.start}-${shift.end}`;
    const ra = sAtt.addRow([s.full_name, shiftTxt, ...att, P, A, H]);
    att.forEach((v, i) => { const c = ra.getCell(i + 3); c.alignment = { horizontal: "center" }; if (v === "A") c.fill = fill("FFFECACA"); else if (v === "H") c.fill = fill("FFFEF3C7"); });
    sTime.addRow([s.full_name, shiftTxt, ...times, Math.round(hours * 10) / 10]);
    sLate.addRow([s.full_name, shiftTxt, ...late, lateDays, cut.extra, cut.hours, cut.remark]);
    sWork.addRow([s.full_name, shiftTxt, ...wk, pcs]);
  }
  sLate.addRow([]);
  sLate.addRow(["Rule: first 4 late days free, then ½ hour each.", "", "0–2 h = QUARTER DAY · 2–4.5 h = HALF DAY · more = FULL DAY"]);
  sAtt.addRow([]);
  sAtt.addRow(["P = present (up to 2 h short) · H = half day (3 h or more worked) · A = absent / no scan"]);
  const buf = Buffer.from(await wb.xlsx.writeBuffer());
  return new Response(buf as unknown as BodyInit, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="attendance-${month}.xlsx"`,
    },
  });
};
