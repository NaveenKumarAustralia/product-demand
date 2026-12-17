// A partner factory's own page (Holy Fashion first — Koku 17 Dec 2026).
// Open /partner/<token> on a phone or computer: their orders (restock orders
// whose Supplier is their name), sizes, quantities and dates, the fabric those
// orders use, and one-tap stage buttons. Our FO sees the stage live.
import type { ActionFunctionArgs, LoaderFunctionArgs, MetaFunction } from "react-router";
import { useFetcher, useLoaderData } from "react-router";
import { useState } from "react";
import prisma from "../db.server";
import { PARTNER_LINKS_KEY, PARTNER_PROGRESS_KEY, PARTNER_SNAPSHOT_KEY, PARTNER_FABRIC_KEY, PARTNER_BOXES_KEY, partnerKey, partnerNameMatches, pGet, pSet, type PartnerProgress, type PartnerSnapshot, type PartnerSnapOrder, type PartnerFabric, type PartnerBoxes, type PartnerBoxLine } from "../partner.server";
import { loader as reorderFabricLoader } from "./api.reorder-fabric";
import { PARTNER_STAGES, type PartnerStage } from "../partner-stages";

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
    select: { id: true, supplier: true, productId: true, productTitle: true, productImageUrl: true, fabricName: true, departureDate: true, eta: true, supplierStatus: true, lines: { select: { variantTitle: true, qtyOrdered: true } } },
    orderBy: { departureDate: "asc" },
  });
  return rows.filter((r: { supplier: string | null }) => partnerNameMatches(r.supplier, name));
}

// Fabric + meters per piece for each product title (same planner as FO).
async function metersByTitle(): Promise<Map<string, { fabric: string; mpp: number }>> {
  const out = new Map<string, { fabric: string; mpp: number }>();
  try {
    const res = await reorderFabricLoader({ request: new Request("http://portal.internal/api/reorder-fabric?pending=1"), params: {}, context: {} } as Parameters<typeof reorderFabricLoader>[0]);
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
  const [orders, progress, snap, fabricLog, mpp, boxesAll] = await Promise.all([ordersFor(p.name), pGet<PartnerProgress>(PARTNER_PROGRESS_KEY, {}), pGet<PartnerSnapshot>(PARTNER_SNAPSHOT_KEY, {}), pGet<PartnerFabric>(PARTNER_FABRIC_KEY, {}), metersByTitle(), pGet<PartnerBoxes>(PARTNER_BOXES_KEY, {})]);
  const restockList = orders.map((o: { id: number; productTitle: string; productImageUrl: string | null; fabricName: string | null; departureDate: Date | null; eta: Date | null; lines: Array<{ variantTitle: string; qtyOrdered: number }> }) => {
    const sizes = o.lines.filter((l) => l.qtyOrdered > 0).map((l) => ({ size: l.variantTitle, qty: l.qtyOrdered }));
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
  const fabric = [...fab.values()].map((f) => ({ ...f, given: r1(f.given), used: r1(f.used), toCut: r1(f.toCut), left: r1(f.given - f.used) }));
  const boxes = (boxesAll?.[partnerKey(p.name)] ?? []) as PartnerBoxLine[];
  const nextBox = boxes.filter((b) => !b.merged).reduce((a, b) => Math.max(a, b.box), 0) + 1;
  return { name: p.name, orders: list, fabric, boxes: boxes.filter((b) => !b.merged || Date.parse(b.merged.at) > Date.now() - 30 * 86400000), nextBox };
}

export async function action({ request, params }: ActionFunctionArgs) {
  const p = await partnerFor(params.token);
  if (!p) return Response.json({ ok: false, error: "Link not valid" }, { status: 404 });
  const form = await request.formData();
  const intent = String(form.get("intent") ?? "");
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
  await pSet(PARTNER_PROGRESS_KEY, { ...(progress ?? {}), [key]: { stage, at: new Date().toISOString(), by: p.name } });
  return Response.json({ ok: true });
}

function OrderCard({ o }: { o: { key: string; title: string; image: string | null; fabric: string; meters: number | null; collection: string; due: string; sizes: Array<{ size: string; qty: number }>; total: number; stage: PartnerStage } }) {
  const f = useFetcher<{ ok: boolean; error?: string }>();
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
        {f.data?.error ? <div style={{ color: "#b91c1c", fontSize: 13 }}>{f.data.error}</div> : null}
      </div>
    </div>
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
      {d.fabric.length > 0 && (
        <div style={{ background: "#fff", borderRadius: 12, padding: 12, marginBottom: 12, overflowX: "auto" }}>
          <div style={{ fontSize: 13, fontWeight: 800, color: "#0f766e", marginBottom: 6 }}>🧵 Fabric (meters)</div>
          <table style={{ borderCollapse: "collapse", fontSize: 13.5, width: "100%" }}>
            <thead><tr style={{ color: "#64748b", textAlign: "right" }}><th style={{ textAlign: "left", padding: "4px 6px" }}>Fabric</th><th style={{ padding: "4px 6px" }}>Pieces</th><th style={{ padding: "4px 6px" }}>Given</th><th style={{ padding: "4px 6px" }}>Used</th><th style={{ padding: "4px 6px" }}>Left</th><th style={{ padding: "4px 6px" }}>Still to cut</th><th style={{ padding: "4px 6px" }}></th></tr></thead>
            <tbody>
              {d.fabric.map((f: { name: string; pcs: number; given: number; used: number; left: number; toCut: number; unknown: number }) => {
                const short = Math.round((f.toCut - f.left) * 10) / 10;
                return (
                  <tr key={f.name} style={{ borderTop: "1px solid #f1f5f9", textAlign: "right" }}>
                    <td style={{ textAlign: "left", padding: "5px 6px", fontWeight: 700 }}>{f.name}</td>
                    <td style={{ padding: "5px 6px" }}>{f.pcs}</td>
                    <td style={{ padding: "5px 6px" }}>{f.given}</td>
                    <td style={{ padding: "5px 6px" }}>{f.used}</td>
                    <td style={{ padding: "5px 6px", fontWeight: 800 }}>{f.left}</td>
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
