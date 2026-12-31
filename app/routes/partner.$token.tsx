// A partner factory's own page (Holy Fashion first — Koku 17 Dec 2026).
// Open /partner/<token> on a phone or computer: their orders (restock orders
// whose Supplier is their name), sizes, quantities and dates, the fabric those
// orders use, and one-tap stage buttons. Our FO sees the stage live.
import type { ActionFunctionArgs, LoaderFunctionArgs, MetaFunction } from "react-router";
import { useFetcher, useLoaderData } from "react-router";
import { useState } from "react";
import prisma from "../db.server";
import { PARTNER_LINKS_KEY, PARTNER_PROGRESS_KEY, PARTNER_SNAPSHOT_KEY, PARTNER_FABRIC_KEY, PARTNER_FABRIC_LEFT_KEY, PARTNER_BOXES_KEY, partnerFabricApply, partnerKey, partnerNameMatches, pGet, pSet, type PartnerProgress, type PartnerSnapshot, type PartnerSnapOrder, type PartnerFabric, type PartnerFabricLeft, type PartnerBoxes, type PartnerBoxLine } from "../partner.server";
import { internalRead } from "../portal-auth.server";
import { loader as reorderFabricLoader } from "./api.reorder-fabric";
import { PARTNER_STAGES, type PartnerStage } from "../partner-stages";
import { PrintBarcodesModal } from "../barcode-print";

export const meta: MetaFunction = () => [{ title: "Orders" }, { name: "viewport", content: "width=device-width, initial-scale=1" }];

const STAGE_LABEL: Record<PartnerStage, string> = { waiting: "Not started", cutting: "Cutting", stitching: "Stitching", finishing: "Finishing", checking: "Checking", ironing: "Ironing", labelling: "Tagging", packing: "Packing", ready: "Ready ✓" };

async function partnerFor(token: string | undefined) {
  if (!token || token.length < 16) return null;
  const links = await pGet<Record<string, { name: string }>>(PARTNER_LINKS_KEY, {});
  return links?.[token] ?? null;
}
async function ordersFor(name: string) {
  const rows = await prisma.supplierOrder.findMany({
    where: { status: "open" },
    select: { id: true, supplier: true, productId: true, productTitle: true, productImageUrl: true, fabricName: true, departureDate: true, eta: true, supplierStatus: true, lines: { select: { variantTitle: true, qtyOrdered: true, sku: true, barcode: true } } },
    orderBy: { departureDate: "asc" },
  });
  return rows.filter((r: { supplier: string | null }) => partnerNameMatches(r.supplier, name));
}

// Fabric + meters per piece for each product title (same planner as FO).
async function metersByTitle(): Promise<Map<string, { fabric: string; mpp: number }>> {
  const out = new Map<string, { fabric: string; mpp: number }>();
  try {
    const res = await reorderFabricLoader({ request: internalRead("http://portal.internal/api/reorder-fabric?pending=1"), params: {}, context: {} } as Parameters<typeof reorderFabricLoader>[0]);
    const body = (res instanceof Response ? await res.json() : res) as { byKey?: Record<string, { name?: string; items?: Array<{ title?: string; qty?: number; meters?: number }> }> };
    for (const [k, f] of Object.entries(body?.byKey ?? {})) for (const it of f.items ?? []) {
      const t = String(it.title ?? "").trim().toLowerCase();
      const q = Number(it.qty) || 0, m = Number(it.meters) || 0;
      if (t && q > 0 && m > 0 && !out.has(t)) out.set(t, { fabric: String(f.name ?? "").trim() || k, mpp: m / q });
    }
  } catch { /* fabric meters are a nice-to-have */ }
  return out;
}

export async function loader({ params }: LoaderFunctionArgs) {
  const p = await partnerFor(params.token);
  if (!p) throw new Response("This link is not valid any more.", { status: 404 });
  const [orders, progress, snap, fabricLog, mpp, boxesAll, leftAll] = await Promise.all([ordersFor(p.name), pGet<PartnerProgress>(PARTNER_PROGRESS_KEY, {}), pGet<PartnerSnapshot>(PARTNER_SNAPSHOT_KEY, {}), pGet<PartnerFabric>(PARTNER_FABRIC_KEY, {}), metersByTitle(), pGet<PartnerBoxes>(PARTNER_BOXES_KEY, {}), pGet<PartnerFabricLeft>(PARTNER_FABRIC_LEFT_KEY, {})]);
  const restockList = orders.map((o: { id: number; productTitle: string; productImageUrl: string | null; fabricName: string | null; departureDate: Date | null; eta: Date | null; lines: Array<{ variantTitle: string; qtyOrdered: number; sku?: string | null; barcode?: string | null }> }) => {
    const sizes = o.lines.filter((l) => l.qtyOrdered > 0).map((l) => ({ size: l.variantTitle, qty: l.qtyOrdered, sku: l.sku ?? "", barcode: l.barcode ?? "" }));
    return {
      key: `r:${o.id}`, title: o.productTitle, image: o.productImageUrl, fabric: o.fabricName ?? "",
      due: (o.departureDate ?? o.eta)?.toISOString().slice(0, 10) ?? "",
      sizes, total: sizes.reduce((a, s) => a + s.qty, 0),
      stage: (progress?.[`r:${o.id}`]?.stage ?? "waiting") as PartnerStage,
      collection: "",
    };
  });
  // Collection-sheet orders of collections given to them (saved by FO).
  const snapOrders = (snap?.[partnerKey(p.name)]?.orders ?? []).map((o: PartnerSnapOrder) => ({ ...o, fabric: "", stage: (progress?.[o.key]?.stage ?? "waiting") as PartnerStage }));
  const list = [...restockList, ...snapOrders].map((o) => {
    const m = mpp.get(o.title.trim().toLowerCase());
    return { ...o, fabric: o.fabric || m?.fabric || "", meters: m ? Math.round(o.total * m.mpp * 10) / 10 : null };
  });
  // Per fabric: given (our entries), used (orders past cutting), still to cut.
  const PAST_CUT = new Set<PartnerStage>(PARTNER_STAGES.slice(PARTNER_STAGES.indexOf("stitching")));
  const fab = new Map<string, { name: string; pcs: number; given: number; used: number; toCut: number; unknown: number }>();
  const row = (name: string) => { const k = name.trim().toLowerCase(); let r = fab.get(k); if (!r) { r = { name: name.trim(), pcs: 0, given: 0, used: 0, toCut: 0, unknown: 0 }; fab.set(k, r); } return r; };
  for (const o of list) {
    if (!o.fabric) continue;
    const r = row(o.fabric);
    if (o.stage === "ready") continue;
    r.pcs += o.total;
    if (o.meters == null) { r.unknown += o.total; continue; }
    if (PAST_CUT.has(o.stage)) r.used += o.meters; else r.toCut += o.meters;
  }
  for (const e of fabricLog?.[partnerKey(p.name)] ?? []) row(e.fabric).given += e.meters;
  const r1 = (n: number) => Math.round(n * 10) / 10;
  // "Left" is what THEY write after each cutting (Koku 18 Dec 2026); until
  // they write one, the estimate (given − used) shows in grey.
  const mineLeft = leftAll?.[partnerKey(p.name)] ?? {};
  for (const f of Object.keys(mineLeft)) row(f);
  const fabric = [...fab.values()].map((f) => {
    const w = mineLeft[f.name] ?? Object.entries(mineLeft).find(([n]) => n.trim().toLowerCase() === f.name.toLowerCase())?.[1];
    const hist = w?.history ?? [];
    const received = hist.filter((h) => h.kind === "received").reduce((a, h) => a + (h.change ?? 0), 0);
    const returned = hist.filter((h) => h.kind === "returned").reduce((a, h) => a - (h.change ?? 0), 0);
    return { ...f, given: r1(f.given), used: r1(f.used), toCut: r1(f.toCut), left: w ? r1(w.meters) : 0, leftWritten: w ? w.at : "", received: r1(received), returned: r1(returned), history: hist.slice(-30).reverse() };
  });
  const boxes = (boxesAll?.[partnerKey(p.name)] ?? []) as PartnerBoxLine[];
  const nextBox = boxes.filter((b) => !b.merged).reduce((a, b) => Math.max(a, b.box), 0) + 1;
  return { name: p.name, orders: list, fabric, boxes: boxes.filter((b) => !b.merged || Date.parse(b.merged.at) > Date.now() - 30 * 86400000), nextBox };
}

export async function action({ request, params }: ActionFunctionArgs) {
  const p = await partnerFor(params.token);
  if (!p) return Response.json({ ok: false, error: "Link not valid" }, { status: 404 });
  const form = await request.formData();
  const intent = String(form.get("intent") ?? "");
  if (intent === "fabric_left" || intent === "fabric_receive") {
    // Their fabric stock, kept like our factory's (Koku 18 Dec 2026):
    // "Received" from the supplier adds, "Returned" (with a reason) takes off,
    // and after cutting they set what's left.
    const fabric = String(form.get("fabric") ?? "").trim().replace(/\s+/g, " ").slice(0, 80);
    const meters = Number(form.get("meters"));
    const kind = intent === "fabric_left" ? "left" : String(form.get("kind") ?? "received") === "returned" ? "returned" : "received";
    const reason = String(form.get("reason") ?? "").trim().slice(0, 60);
    if (!fabric || !Number.isFinite(meters) || meters < 0 || (kind !== "left" && !(meters > 0))) return Response.json({ ok: false, error: "Write the fabric and meters" }, { status: 400 });
    if (kind === "returned" && !["Fabric quality", "Print defect", "Colour fastness", "Shrinkage"].includes(reason)) return Response.json({ ok: false, error: "Pick a reason" }, { status: 400 });
    const all = (await pGet<PartnerFabricLeft>(PARTNER_FABRIC_LEFT_KEY, {})) ?? {};
    await pSet(PARTNER_FABRIC_LEFT_KEY, partnerFabricApply(all, p.name, fabric, kind, meters, p.name, kind === "returned" ? reason : undefined));
    return Response.json({ ok: true });
  }
  if (intent === "box_add" || intent === "box_remove") {
    const all = { ...((await pGet<PartnerBoxes>(PARTNER_BOXES_KEY, {})) ?? {}) };
    const k = partnerKey(p.name);
    const lines = Array.isArray(all[k]) ? [...all[k]] : [];
    if (intent === "box_remove") {
      const id = String(form.get("id") ?? "");
      const line = lines.find((l) => l.id === id);
      if (!line) return Response.json({ ok: false, error: "Not found" }, { status: 404 });
      if (line.merged) return Response.json({ ok: false, error: "Already on the packing list — ask Aisling to change it" }, { status: 400 });
      all[k] = lines.filter((l) => l.id !== id);
    } else {
      const orderKey = String(form.get("orderKey") ?? "");
      const box = Math.floor(Number(form.get("box")));
      let qtys: Record<string, number> = {};
      try { qtys = JSON.parse(String(form.get("qtys") ?? "{}")); } catch { /* bad */ }
      const clean: Record<string, number> = {};
      for (const [sz, n] of Object.entries(qtys ?? {})) { const v = Math.floor(Number(n)); if (sz && v > 0) clean[String(sz).slice(0, 20)] = v; }
      if (!(box > 0) || !Object.keys(clean).length) return Response.json({ ok: false, error: "Write the box number and at least one quantity" }, { status: 400 });
      let order: { title: string; image: string | null; productId: string | null } | null = null;
      if (/^r:\d+$/.test(orderKey)) {
        const o = (await ordersFor(p.name)).find((x: { id: number }) => `r:${x.id}` === orderKey) as { productTitle: string; productImageUrl: string | null; productId: string | null } | undefined;
        if (o) order = { title: o.productTitle, image: o.productImageUrl, productId: o.productId };
      } else {
        const snap = await pGet<PartnerSnapshot>(PARTNER_SNAPSHOT_KEY, {});
        const o = (snap?.[k]?.orders ?? []).find((x) => x.key === orderKey);
        if (o) order = { title: o.title, image: o.image, productId: o.productId ?? null };
      }
      if (!order) return Response.json({ ok: false, error: "Not your order" }, { status: 403 });
      const { randomBytes } = await import("node:crypto");
      lines.push({ id: randomBytes(6).toString("hex"), box, orderKey, ...order, qtys: clean, at: new Date().toISOString() });
      all[k] = lines;
    }
    await pSet(PARTNER_BOXES_KEY, all);
    return Response.json({ ok: true });
  }
  const key = String(form.get("key") ?? "");
  const stage = String(form.get("stage") ?? "") as PartnerStage;
  if (!PARTNER_STAGES.includes(stage) || !/^(r:\d+|c:\d+:[\w-]+)$/.test(key)) return Response.json({ ok: false, error: "Bad request" }, { status: 400 });
  if (key.startsWith("r:")) {
    const mine = await ordersFor(p.name);
    if (!mine.some((o: { id: number }) => `r:${o.id}` === key)) return Response.json({ ok: false, error: "Not your order" }, { status: 403 });
  } else {
    const snap = await pGet<PartnerSnapshot>(PARTNER_SNAPSHOT_KEY, {});
    if (!(snap?.[partnerKey(p.name)]?.orders ?? []).some((o) => o.key === key)) return Response.json({ ok: false, error: "Not your order" }, { status: 403 });
  }
  const progress = await pGet<PartnerProgress>(PARTNER_PROGRESS_KEY, {});
  const before = (progress ?? {})[key];
  // Koku 18 Dec 2026: what they cut goes into Production Cuts under their own
  // tab — recorded once, the first time an order moves past Cutting.
  const pastCut = PARTNER_STAGES.indexOf(stage) > PARTNER_STAGES.indexOf("cutting");
  let cutAt = (before as { cutAt?: string } | undefined)?.cutAt;
  if (pastCut && !cutAt) {
    cutAt = new Date().toISOString();
    try {
      if (key.startsWith("r:")) {
        const id = Number(key.slice(2));
        const o = await prisma.supplierOrder.findUnique({ where: { id }, select: { shop: true, productId: true, productTitle: true, productType: true, lines: { select: { qtyOrdered: true } } } });
        const exists = await prisma.productionCutRecord.findUnique({ where: { supplierOrderId: id } }).catch(() => null);
        if (o && !exists) {
          const qty = o.lines.reduce((a: number, l: { qtyOrdered: number }) => a + (l.qtyOrdered || 0), 0);
          await prisma.productionCutRecord.create({ data: { shop: o.shop, supplierOrderId: id, productId: o.productId ?? null, productTitle: o.productTitle ?? "(untitled)", supplier: p.name, productType: o.productType ?? null, qty, productionDate: new Date(), createdByName: p.name } });
        }
      } else {
        const snap = await pGet<PartnerSnapshot>(PARTNER_SNAPSHOT_KEY, {});
        const so = (snap?.[partnerKey(p.name)]?.orders ?? []).find((o) => o.key === key);
        const any = await prisma.supplierOrder.findFirst({ select: { shop: true } });
        if (so && any) await prisma.productionCutRecord.create({ data: { shop: any.shop, supplierOrderId: null, productId: so.productId ?? null, productTitle: so.title || "(untitled)", supplier: p.name, productType: null, qty: so.total, productionDate: new Date(), createdByName: p.name } });
      }
    } catch (e) { console.warn("[partner cut record] skipped:", e); }
  }
  await pSet(PARTNER_PROGRESS_KEY, { ...(progress ?? {}), [key]: { stage, at: new Date().toISOString(), by: p.name, ...(cutAt ? { cutAt } : {}) } });
  // Koku 18 Dec 2026: the restock page status follows their stage
  // (Cutting → On Cutting, Stitching → On Stitching … Ready → Ready).
  if (key.startsWith("r:")) {
    const id = Number(key.slice(2));
    const status = stage === "waiting" ? "on_order" : stage === "ready" ? "ready" : `on_${stage}`;
    try {
      const o = await prisma.supplierOrder.findUnique({ where: { id }, select: { supplierStatus: true, productTitle: true } });
      if (o && o.supplierStatus !== status && o.supplierStatus !== "in_shipment") {
        await prisma.supplierOrder.update({ where: { id }, data: { supplierStatus: status } });
        await prisma.activityLog.create({ data: { userName: p.name, action: "Updated", entity: "Restock Order", entityId: String(id), entityName: o.productTitle ?? "", field: `Status (${p.name} page)`, fromValue: o.supplierStatus ?? "", toValue: status } }).catch(() => {});
      }
    } catch (e) { console.warn("[partner status sync] skipped:", e); }
  }
  return Response.json({ ok: true });
}

function OrderCard({ o }: { o: { key: string; title: string; image: string | null; fabric: string; meters: number | null; collection: string; due: string; sizes: Array<{ size: string; qty: number; sku?: string; barcode?: string }>; total: number; stage: PartnerStage } }) {
  const f = useFetcher<{ ok: boolean; error?: string }>();
  // Barcode labels, same printing as our restock page (Koku 18 Dec 2026).
  const [printOpen, setPrintOpen] = useState(false);
  const hasCodes = o.sizes.some((s) => s.barcode);
  const stage = (f.formData?.get("stage") as PartnerStage | null) ?? o.stage;
  const idx = PARTNER_STAGES.indexOf(stage);
  const next = PARTNER_STAGES[idx + 1];
  return (
    <div style={{ background: "#fff", borderRadius: 14, padding: 14, boxShadow: "0 2px 8px rgba(0,0,0,0.06)", display: "flex", gap: 12, flexWrap: "wrap" }}>
      {o.image ? <img src={o.image} alt="" style={{ width: 90, height: 120, objectFit: "cover", borderRadius: 10 }} /> : null}
      <div style={{ flex: 1, minWidth: 220 }}>
        <div style={{ fontSize: 18, fontWeight: 800 }}>{o.title}</div>
        <div style={{ fontSize: 13, color: "#6b7280", margin: "2px 0 8px" }}>{o.collection ? `${o.collection} · ` : ""}{o.fabric ? `Fabric: ${o.fabric}${o.meters != null ? ` (~${o.meters} m)` : ""} · ` : ""}{o.due ? `Send by ${new Date(o.due + "T00:00:00").toLocaleDateString("en-IN", { day: "numeric", month: "short" })}` : "No date yet"}</div>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 10 }}>
          {o.sizes.map((s) => <span key={s.size} style={{ border: "1px solid #e5e7eb", borderRadius: 8, padding: "4px 8px", fontSize: 14 }}><strong>{s.size}</strong> {s.qty}</span>)}
          <span style={{ background: "#0f766e", color: "#fff", borderRadius: 8, padding: "4px 10px", fontSize: 14, fontWeight: 800 }}>Total {o.total}</span>
        </div>
        <div style={{ display: "flex", gap: 4, flexWrap: "wrap", alignItems: "center" }}>
          {PARTNER_STAGES.map((st, i) => (
            <button key={st} type="button" onClick={() => f.submit({ key: o.key, stage: st }, { method: "post" })}
              style={{ border: "none", borderRadius: 999, padding: "6px 10px", fontSize: 12.5, fontWeight: 700, cursor: "pointer", background: i < idx ? "#dcfce7" : i === idx ? "#0f766e" : "#f3f4f6", color: i < idx ? "#166534" : i === idx ? "#fff" : "#6b7280" }}>{STAGE_LABEL[st]}</button>
          ))}
        </div>
        {next && <button type="button" onClick={() => f.submit({ key: o.key, stage: next }, { method: "post" })} style={{ marginTop: 10, border: "none", background: "#14b8a6", color: "#fff", borderRadius: 10, padding: "10px 16px", fontSize: 15, fontWeight: 800, cursor: "pointer" }}>→ Move to {STAGE_LABEL[next]}</button>}
        <div style={{ marginTop: 10 }}>
          <button type="button" disabled={!hasCodes} onClick={() => setPrintOpen(true)} title={hasCodes ? "Print barcode labels" : "No barcodes for this item yet — ask Aisling"}
            style={{ border: "1px solid #0f766e", background: hasCodes ? "#0f766e" : "#e5e7eb", color: hasCodes ? "#fff" : "#6b7280", borderRadius: 10, padding: "8px 14px", fontSize: 14, fontWeight: 800, cursor: hasCodes ? "pointer" : "default" }}>
            🏷 Print barcodes
          </button>
        </div>
        {printOpen && (
          <PrintBarcodesModal
            title={o.title}
            items={o.sizes.map((s) => ({ label: s.size, sku: s.sku ?? "", barcode: s.barcode ?? "", qty: s.qty }))}
            onClose={() => setPrintOpen(false)}
          />
        )}
        {f.data?.error ? <div style={{ color: "#b91c1c", fontSize: 13 }}>{f.data.error}</div> : null}
      </div>
    </div>
  );
}

type FabricRowView = { name: string; left: number; leftWritten?: string; received?: number; returned?: number; history?: Array<{ kind?: string; change?: number; meters: number; at: string; reason?: string }> };
const RETURN_REASONS = ["Fabric quality", "Print defect", "Colour fastness", "Shrinkage"];
// Their stock of one fabric: click → popup to add a delivery, return some
// (with a reason) or set what's left after cutting. Same as our factory's.
function FabricStockCell({ f, newFabric = false }: { f: FabricRowView; newFabric?: boolean }) {
  const fetcher = useFetcher<{ ok?: boolean; error?: string }>();
  const [open, setOpen] = useState(false);
  const [mode, setMode] = useState<"received" | "returned">("received");
  const [name, setName] = useState(f.name);
  const [val, setVal] = useState("");
  const [reason, setReason] = useState("");
  const day = (iso: string) => new Date(iso).toLocaleDateString("en-IN", { day: "numeric", month: "short" });
  const can = name.trim() && Number(val) > 0 && (mode !== "returned" || reason);
  const save = () => {
    if (!can) return;
    fetcher.submit({ intent: "fabric_receive", fabric: name.trim(), meters: val, kind: mode, reason }, { method: "post" });
    setVal(""); setReason(""); setOpen(false);
  };
  const label = (k?: string) => (k === "received" ? "Received" : k === "returned" ? "Returned" : k === "given" ? "Given by Aisling" : "Left (counted)");
  return (
    <>
      {newFabric ? (
        <button type="button" onClick={() => setOpen(true)} style={{ border: "1px dashed #0d9488", background: "#fff", color: "#0f766e", borderRadius: 10, padding: "8px 14px", fontWeight: 800, cursor: "pointer", fontSize: 14 }}>＋ New fabric received</button>
      ) : (
        <button type="button" onClick={() => setOpen(true)} title="Fabric received / returned"
          style={{ border: "1px solid #0d9488", background: "#f0fdfa", color: "#0f172a", borderRadius: 8, padding: "3px 8px", fontWeight: 800, cursor: "pointer", fontSize: 13.5 }}>
          {f.received || f.returned ? `${Math.round(((f.received ?? 0) - (f.returned ?? 0)) * 10) / 10} m` : "+ Add"}
        </button>
      )}
      {open && (
        <div onClick={() => setOpen(false)} style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.45)", zIndex: 50, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div onClick={(e) => e.stopPropagation()} style={{ background: "#fff", borderRadius: 14, width: 420, maxWidth: "100%", maxHeight: "85vh", overflow: "auto", padding: 16, textAlign: "left" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 10 }}>
              <div style={{ fontSize: 17, fontWeight: 900 }}>{newFabric ? "New fabric received" : f.name}</div>
              <button type="button" onClick={() => setOpen(false)} style={{ border: "1px solid #d1d5db", background: "#fff", borderRadius: 8, padding: "4px 10px", fontWeight: 700, cursor: "pointer" }}>Close</button>
            </div>
            <div style={{ fontSize: 11.5, color: "#0f766e", marginBottom: 8 }}>Received is added to Meters in Stock automatically; Returned is taken off.</div>
            {newFabric && <input placeholder="Fabric / print name" value={name} onChange={(e) => setName(e.currentTarget.value)} style={{ width: "100%", boxSizing: "border-box", border: "1px solid #cbd5e1", borderRadius: 8, padding: "9px 12px", fontSize: 15, marginBottom: 8 }} />}
            <div style={{ display: "flex", gap: 6, marginBottom: 8 }}>
              {(newFabric ? (["received"] as const) : (["received", "returned"] as const)).map((k) => (
                <button key={k} type="button" onClick={() => { setMode(k); setReason(""); }}
                  style={{ flex: 1, borderRadius: 8, padding: "8px 0", fontWeight: 800, fontSize: 13, cursor: "pointer", border: `2px solid ${mode === k ? (k === "returned" ? "#dc2626" : "#0d9488") : "#e5e7eb"}`, background: mode === k ? (k === "returned" ? "#fef2f2" : "#f0fdfa") : "#fff" }}>
                  {k === "received" ? "＋ Received" : "↩ Returned"}
                </button>
              ))}
            </div>
            {mode === "returned" && (
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 8 }}>
                {RETURN_REASONS.map((r) => (
                  <button key={r} type="button" onClick={() => setReason(r)} style={{ borderRadius: 999, padding: "6px 12px", fontSize: 13, fontWeight: 700, cursor: "pointer", border: `1.5px solid ${reason === r ? "#dc2626" : "#e5e7eb"}`, background: reason === r ? "#fef2f2" : "#fff" }}>{r}</button>
                ))}
              </div>
            )}
            <div style={{ display: "flex", gap: 8 }}>
              <input type="text" inputMode="decimal" autoFocus value={val} onChange={(e) => setVal(e.currentTarget.value.replace(/[^0-9.]/g, ""))} onKeyDown={(e) => { if (e.key === "Enter") save(); }}
                placeholder="Meters" style={{ flex: 1, border: "1px solid #cbd5e1", borderRadius: 8, padding: "10px 12px", fontSize: 16, fontWeight: 700 }} />
              <button type="button" disabled={!can} onClick={save} style={{ border: "none", borderRadius: 8, padding: "0 16px", fontWeight: 800, color: "#fff", background: can ? (mode === "returned" ? "#dc2626" : "#0d9488") : "#cbd5e1", cursor: can ? "pointer" : "default" }}>Save</button>
            </div>
            <div style={{ fontSize: 12, color: "#64748b", marginTop: 6 }}>Today's date is added by itself.</div>
            {(f.history ?? []).length > 0 && (
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13, marginTop: 12 }}>
                <tbody>
                  {[...(f.history ?? [])].filter((h) => h.kind === "received" || h.kind === "returned").reverse().map((h, i) => (
                    <tr key={i} style={{ borderTop: "1px solid #f1f5f9" }}>
                      <td style={{ padding: 5 }}>{day(h.at)}</td>
                      <td style={{ padding: 5, fontWeight: 700 }}>{label(h.kind)}{h.reason ? <div style={{ fontWeight: 500, fontSize: 12, color: "#6b7280" }}>{h.reason}</div> : null}</td>
                      <td style={{ padding: 5, textAlign: "right", fontWeight: 800 }}>{h.change != null ? `${h.change > 0 ? "" : "−"}${Math.abs(h.change)}` : ""}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr style={{ borderTop: "2px solid #111827", background: "#f0fdf4" }}>
                    <td style={{ padding: 6, fontWeight: 800 }} colSpan={2}>Total</td>
                    <td style={{ padding: 6, textAlign: "right", fontWeight: 900 }}>{Math.round(((f.received ?? 0) - (f.returned ?? 0)) * 10) / 10} m</td>
                  </tr>
                </tfoot>
              </table>
            )}
          </div>
        </div>
      )}
    </>
  );
}

// Meters in Stock: a plain number they keep right by hand (e.g. 4,000 came,
// 3,000 used → they write 1,000). No date — same as our factory's sheet.
function StockEditCell({ fabric, left }: { fabric: string; left: number }) {
  const fetcher = useFetcher<{ ok?: boolean; error?: string }>();
  const [edit, setEdit] = useState(false);
  const [val, setVal] = useState("");
  const shown = fetcher.formData ? Number(fetcher.formData.get("meters")) : left;
  if (!edit) return <button type="button" onClick={() => { setVal(String(shown)); setEdit(true); }} title="Change meters in stock" style={{ border: "1px solid #cbd5e1", background: "#fff", borderRadius: 8, padding: "3px 10px", fontWeight: 800, cursor: "pointer", fontSize: 14 }}>{shown} m</button>;
  const save = () => { if (val === "") return; fetcher.submit({ intent: "fabric_left", fabric, meters: val }, { method: "post" }); setEdit(false); };
  return (
    <span style={{ display: "inline-flex", gap: 4, alignItems: "center" }}>
      <input type="text" inputMode="decimal" autoFocus value={val} onChange={(e) => setVal(e.currentTarget.value.replace(/[^0-9.]/g, ""))} onKeyDown={(e) => { if (e.key === "Enter") save(); if (e.key === "Escape") setEdit(false); }}
        style={{ width: 80, border: "1px solid #94a3b8", borderRadius: 6, padding: "4px 6px", fontSize: 14, fontWeight: 700, textAlign: "right" }} />
      <button type="button" onClick={save} style={{ border: "none", background: "#0d9488", color: "#fff", borderRadius: 6, padding: "5px 8px", fontWeight: 800, cursor: "pointer" }}>Save</button>
    </span>
  );
}

// After cutting, they write how much of this fabric is left with them.
function LeftCell({ fabric, left, written }: { fabric: string; left: number; written: string }) {
  const fetcher = useFetcher<{ ok?: boolean; error?: string }>();
  const [edit, setEdit] = useState(false);
  const [val, setVal] = useState("");
  if (!edit) {
    return (
      <button type="button" onClick={() => { setVal(String(left)); setEdit(true); }} title="Write how many meters are left"
        style={{ border: "1px solid #0d9488", background: "#f0fdfa", color: written ? "#0f172a" : "#64748b", borderRadius: 8, padding: "3px 8px", fontWeight: 800, cursor: "pointer", fontSize: 13.5 }}>
        {left} m ✎
        {written ? <div style={{ fontSize: 10.5, fontWeight: 600, color: "#64748b" }}>{new Date(written).toLocaleDateString("en-IN", { day: "numeric", month: "short" })}</div> : <div style={{ fontSize: 10.5, fontWeight: 600 }}>estimate</div>}
      </button>
    );
  }
  return (
    <span style={{ display: "inline-flex", gap: 4, alignItems: "center" }}>
      <input type="text" inputMode="decimal" autoFocus value={val} onChange={(e) => setVal(e.currentTarget.value.replace(/[^0-9.]/g, ""))}
        style={{ width: 70, border: "1px solid #94a3b8", borderRadius: 6, padding: "4px 6px", fontSize: 14, fontWeight: 700, textAlign: "right" }} />
      <button type="button" disabled={val === "" || fetcher.state !== "idle"} onClick={() => { fetcher.submit({ intent: "fabric_left", fabric, meters: val }, { method: "post" }); setEdit(false); }}
        style={{ border: "none", background: "#0d9488", color: "#fff", borderRadius: 6, padding: "5px 8px", fontWeight: 800, cursor: "pointer" }}>Save</button>
      <button type="button" onClick={() => setEdit(false)} style={{ border: "none", background: "none", color: "#64748b", cursor: "pointer" }}>✕</button>
    </span>
  );
}

export default function PartnerPage() {
  const d = useLoaderData<typeof loader>();
  const [tab, setTab] = useState<"open" | "ready" | "boxes">("open");
  const shown = d.orders.filter((o: { stage: PartnerStage }) => (tab === "ready") === (o.stage === "ready"));
  const pcs = d.orders.filter((o: { stage: PartnerStage }) => o.stage !== "ready").reduce((a: number, o: { total: number }) => a + o.total, 0);
  return (
    <div style={{ minHeight: "100vh", background: "#f1f5f9", fontFamily: "system-ui, -apple-system, sans-serif", padding: 16, maxWidth: 900, margin: "0 auto" }}>
      <div style={{ fontSize: 24, fontWeight: 900, color: "#0f172a" }}>{d.name}</div>
      <div style={{ fontSize: 14, color: "#475569", marginBottom: 12 }}>Orders from Aisling / Karma East · {pcs.toLocaleString()} pieces to make</div>
      {(
        <div style={{ background: "#fff", borderRadius: 12, padding: 12, marginBottom: 12, overflowX: "auto" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, marginBottom: 6, flexWrap: "wrap" }}>
            <div style={{ fontSize: 13, fontWeight: 800, color: "#0f766e" }}>🧵 Fabric (meters)</div>
            <FabricStockCell f={{ name: "", left: 0 }} newFabric />
          </div>
          <table style={{ borderCollapse: "collapse", fontSize: 13.5, width: "100%" }}>
            <thead><tr style={{ color: "#64748b", textAlign: "right" }}><th style={{ textAlign: "left", padding: "4px 6px" }}>Fabric</th><th style={{ padding: "4px 6px" }}>Pieces</th><th style={{ padding: "4px 6px" }}>Received</th><th style={{ padding: "4px 6px" }}>Meters in stock</th><th style={{ padding: "4px 6px" }}>Still to cut</th><th style={{ padding: "4px 6px" }}></th></tr></thead>
            <tbody>
              {d.fabric.map((f: { name: string; pcs: number; given: number; used: number; left: number; toCut: number; unknown: number }) => {
                const short = Math.round((f.toCut - f.left) * 10) / 10;
                return (
                  <tr key={f.name} style={{ borderTop: "1px solid #f1f5f9", textAlign: "right" }}>
                    <td style={{ textAlign: "left", padding: "5px 6px", fontWeight: 700 }}>{f.name}</td>
                    <td style={{ padding: "5px 6px" }}>{f.pcs}</td>
                    <td style={{ padding: "5px 6px" }}><FabricStockCell f={f as FabricRowView} /></td>
                    <td style={{ padding: "5px 6px", fontWeight: 800 }}><StockEditCell fabric={f.name} left={f.left} /></td>
                    <td style={{ padding: "5px 6px" }}>{f.toCut}{f.unknown ? ` + ${f.unknown} pcs` : ""}</td>
                    <td style={{ padding: "5px 6px", textAlign: "left" }}>{f.toCut > 0 ? (short > 0 ? <span style={{ color: "#b91c1c", fontWeight: 800 }}>Short ~{short} m</span> : <span style={{ color: "#166534", fontWeight: 700 }}>Enough ✓</span>) : null}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
        {(["open", "ready", "boxes"] as const).map((t) => <button key={t} type="button" onClick={() => setTab(t)} style={{ border: "none", borderRadius: 999, padding: "8px 16px", fontWeight: 800, background: tab === t ? "#0f172a" : "#e2e8f0", color: tab === t ? "#fff" : "#334155", cursor: "pointer" }}>{t === "open" ? "To make" : t === "ready" ? "Ready" : "📦 Boxes"}</button>)}
      </div>
      {tab === "boxes" ? <BoxesTab orders={d.orders} boxes={d.boxes} nextBox={d.nextBox} /> : <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
        {shown.length === 0 ? <div style={{ color: "#64748b", padding: 20, textAlign: "center" }}>{tab === "open" ? "No orders right now." : "Nothing marked ready yet."}</div> : shown.map((o: Parameters<typeof OrderCard>[0]["o"]) => <OrderCard key={o.key} o={o} />)}
      </div>}
    </div>
  );
}

// Pack boxes: pick the order, write the box number and how many of each size.
// Aisling adds the boxes to its packing list; the numbers then continue after
// Aisling's own boxes (Koku 17 Dec 2026).
function BoxesTab({ orders, boxes, nextBox }: { orders: Array<{ key: string; title: string; sizes: Array<{ size: string; qty: number }>; stage: PartnerStage }>; boxes: PartnerBoxLine[]; nextBox: number }) {
  const f = useFetcher<{ ok: boolean; error?: string }>();
  const [orderKey, setOrderKey] = useState("");
  const [box, setBox] = useState(String(nextBox));
  const [qtys, setQtys] = useState<Record<string, string>>({});
  const order = orders.find((o) => o.key === orderKey);
  const inp: React.CSSProperties = { border: "1px solid #cbd5e1", borderRadius: 8, padding: "8px 10px", fontSize: 15 };
  const byBox = new Map<string, PartnerBoxLine[]>();
  for (const b of boxes) { const k = b.merged ? `sent:${b.merged.packingId}:${b.box}` : `new:${b.box}`; byBox.set(k, [...(byBox.get(k) ?? []), b]); }
  const add = () => {
    const clean: Record<string, number> = {};
    for (const [sz, v] of Object.entries(qtys)) if (Number(v) > 0) clean[sz] = Math.floor(Number(v));
    f.submit({ intent: "box_add", orderKey, box, qtys: JSON.stringify(clean) }, { method: "post" });
    setQtys({});
  };
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
      <div style={{ background: "#fff", borderRadius: 14, padding: 14 }}>
        <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 8 }}>Add to a box</div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <label style={{ fontSize: 14 }}>Box no. <input type="number" min={1} value={box} onChange={(e) => setBox(e.currentTarget.value)} style={{ ...inp, width: 80 }} /></label>
          <select value={orderKey} onChange={(e) => { setOrderKey(e.currentTarget.value); setQtys({}); }} style={{ ...inp, minWidth: 220 }}>
            <option value="">Pick the product…</option>
            {orders.map((o) => <option key={o.key} value={o.key}>{o.title}</option>)}
          </select>
        </div>
        {order ? (
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 10, alignItems: "flex-end" }}>
            {order.sizes.map((s) => (
              <label key={s.size} style={{ fontSize: 13, display: "flex", flexDirection: "column", gap: 2 }}>
                <span><strong>{s.size}</strong> <span style={{ color: "#94a3b8" }}>/ {s.qty}</span></span>
                <input type="number" min={0} inputMode="numeric" value={qtys[s.size] ?? ""} onChange={(e) => { const v = e.currentTarget.value; setQtys((q) => ({ ...q, [s.size]: v })); }} style={{ ...inp, width: 70 }} />
              </label>
            ))}
            <button type="button" disabled={f.state !== "idle" || !Object.values(qtys).some((v) => Number(v) > 0)} onClick={add} style={{ border: "none", background: "#14b8a6", color: "#fff", borderRadius: 10, padding: "10px 16px", fontSize: 15, fontWeight: 800, cursor: "pointer" }}>+ Add to box {box}</button>
          </div>
        ) : null}
        {f.data?.error ? <div style={{ color: "#b91c1c", fontSize: 13, marginTop: 6 }}>{f.data.error}</div> : null}
      </div>
      {byBox.size === 0 ? <div style={{ color: "#64748b", padding: 20, textAlign: "center" }}>No boxes yet.</div> : [...byBox.entries()].map(([k, lines]) => {
        const sent = lines[0].merged;
        const pcs = lines.reduce((a, l) => a + Object.values(l.qtys).reduce((b, n) => b + n, 0), 0);
        return (
          <div key={k} style={{ background: "#fff", borderRadius: 14, padding: 12, border: sent ? "1px solid #bbf7d0" : "1px solid #e2e8f0" }}>
            <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 6 }}>
              <span style={{ fontSize: 17, fontWeight: 900 }}>Box {lines[0].box}</span>
              <span style={{ fontSize: 13, color: "#475569" }}>{pcs} pcs</span>
              {sent ? <span style={{ marginLeft: "auto", fontSize: 12.5, color: "#166534", fontWeight: 700 }}>✓ On packing list as box {sent.boxNumber}</span> : null}
            </div>
            {lines.map((l) => (
              <div key={l.id} style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 14, padding: "3px 0", flexWrap: "wrap" }}>
                <span style={{ fontWeight: 700, minWidth: 160 }}>{l.title}</span>
                <span>{Object.entries(l.qtys).map(([sz, n]) => `${sz} ${n}`).join(" · ")}</span>
                {!sent ? <button type="button" onClick={() => { if (window.confirm("Remove this from the box?")) f.submit({ intent: "box_remove", id: l.id }, { method: "post" }); }} style={{ marginLeft: "auto", border: "none", background: "none", color: "#b91c1c", cursor: "pointer", fontSize: 13 }}>✕ Remove</button> : null}
              </div>
            ))}
          </div>
        );
      })}
    </div>
  );
}
