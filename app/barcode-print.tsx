// Barcode label printing, shared by the portal and the outside-factory page
// (Koku 18 Dec 2026: Holy Fashion prints labels exactly like the restock page).
// Copied from portal._index.tsx — keep the two in step.
import { useEffect, useState } from "react";
import { createPortal } from "react-dom";
import { useFetcher } from "react-router";

function normalizeVariantSizeLabel(value: string) {
  return value.trim().toLowerCase().replace(/\s+/g, "").replace(/-/g, "/");
}

// ── Barcode printing ──────────────────────────────────────────────────────
// Pure Code128-B encoder → SVG (no external library; the app's bundle/CSP
// stays clean). Handles any printable ASCII (digits + letters), which covers
// the SKU-style barcodes used here (e.g. "2596XS").
const CODE128_PATTERNS = [
  "212222","222122","222221","121223","121322","131222","122213","122312","132212","221213",
  "221312","231212","112232","122132","122231","113222","123122","123221","223211","221132",
  "221231","213212","223112","312131","311222","321122","321221","312212","322112","322211",
  "212123","212321","232121","111323","131123","131321","112313","132113","132311","211313",
  "231113","231311","112133","112331","132131","113123","113321","133121","313121","211331",
  "231131","213113","213311","213131","311123","311321","331121","312113","312311","332111",
  "314111","221411","431111","111224","111422","121124","121421","141122","141221","112214",
  "112412","122114","122411","142112","142211","241211","221114","413111","241112","134111",
  "111242","121142","121241","114212","124112","124211","411212","421112","421211","212141",
  "214121","412121","111143","111341","131141","114113","114311","411113","411311","113141",
  "114131","311141","411131","211412","211214","211232","2331112",
];
function code128BCodes(text: string): number[] {
  const codes = [104]; // Start B
  for (const ch of text) {
    const v = ch.charCodeAt(0) - 32;
    if (v < 0 || v > 94) continue; // only encodable Code-B chars (ASCII 32–126)
    codes.push(v);
  }
  let sum = 104;
  for (let i = 1; i < codes.length; i++) sum += codes[i] * i;
  codes.push(sum % 103); // checksum
  codes.push(106); // Stop
  return codes;
}
// Returns an <svg> string sized in millimetres so it prints at a predictable
// physical width regardless of screen DPI.
function code128Svg(text: string, opts: { widthMm?: number; heightMm?: number } = {}): string {
  const widthMm = opts.widthMm ?? 40;
  const heightMm = opts.heightMm ?? 12;
  const patterns = code128BCodes(text).map((c) => CODE128_PATTERNS[c]);
  let totalModules = 0;
  for (const p of patterns) for (const d of p) totalModules += Number(d);
  if (!totalModules) return "";
  const mw = widthMm / totalModules;
  let x = 0;
  const rects: string[] = [];
  for (const p of patterns) {
    for (let i = 0; i < p.length; i++) {
      const w = Number(p[i]) * mw;
      if (i % 2 === 0) rects.push(`<rect x="${x.toFixed(3)}" y="0" width="${w.toFixed(3)}" height="${heightMm}" fill="#000"/>`);
      x += w;
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${widthMm}mm" height="${heightMm}mm" viewBox="0 0 ${widthMm} ${heightMm}" shape-rendering="crispEdges">${rects.join("")}</svg>`;
}
function escapeHtmlText(s: string): string {
  return (s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c] as string));
}
export type BarcodeItem = { label: string; sku: string; barcode: string; qty: number };
// Label media setup — persisted so it matches the user's physical stock.
// `across` = how many labels sit side-by-side across the roll (2 for the
// current 2-up 50×25 media). `gapMm` = the die-cut gap between columns.
type LabelSetup = { across: number; wMm: number; hMm: number; gapMm: number };
const LABEL_SETUP_KEY = "portal-label-setup-v1";
const DEFAULT_LABEL_SETUP: LabelSetup = { across: 2, wMm: 50, hMm: 25, gapMm: 2 };
function loadLabelSetup(): LabelSetup {
  if (typeof window === "undefined") return DEFAULT_LABEL_SETUP;
  try {
    const v = JSON.parse(window.localStorage.getItem(LABEL_SETUP_KEY) ?? "null");
    if (v && typeof v === "object") return {
      across: Math.min(4, Math.max(1, Number(v.across) || DEFAULT_LABEL_SETUP.across)),
      wMm: Math.max(10, Number(v.wMm) || DEFAULT_LABEL_SETUP.wMm),
      hMm: Math.max(8, Number(v.hMm) || DEFAULT_LABEL_SETUP.hMm),
      gapMm: Math.max(0, Number(v.gapMm) || 0),
    };
  } catch { /* ignore */ }
  return DEFAULT_LABEL_SETUP;
}
// Build the print sheet in a hidden iframe and trigger the browser's print
// dialog. Labels are laid out `across` per row so the page width matches the
// full physical media (e.g. two 50×25 labels side by side) — that's what stops
// the printer rotating/skipping labels.
function printBarcodeLabels(productName: string, items: Array<BarcodeItem & { count: number }>, setup: LabelSetup) {
  const across = Math.min(4, Math.max(1, Math.floor(setup.across) || 1));
  const wMm = setup.wMm, hMm = setup.hMm, gapMm = setup.gapMm;
  const pageW = across * wMm + (across - 1) * gapMm;
  const bcW = Math.max(10, wMm - 10);                // narrower → clearly centered with an even margin each side
  const bcH = Math.max(5, Math.min(hMm * 0.24, 6));  // shorter bars → more room so the name never clips
  const labels: string[] = [];
  for (const it of items) {
    const n = Math.max(0, Math.floor(it.count) || 0);
    const code = (it.barcode ?? "").trim();
    if (!n || !code) continue;
    const svg = code128Svg(code, { widthMm: bcW, heightMm: bcH });
    const name = escapeHtmlText(productName);
    const sku = escapeHtmlText((it.sku ?? "").trim());
    const one = `<div class="lbl"><div class="pname">${name}</div>${sku ? `<div class="sku">${sku}</div>` : ""}<div class="bc">${svg}</div><div class="code">${escapeHtmlText(code)}</div></div>`;
    for (let i = 0; i < n; i++) labels.push(one);
  }
  if (!labels.length) return;
  // Chunk into rows of `across` labels; each row is one printed page.
  const rows: string[] = [];
  for (let i = 0; i < labels.length; i += across) {
    const cells: string[] = [];
    for (let j = 0; j < across; j++) {
      if (j > 0) cells.push(`<div class="gap"></div>`);
      cells.push(labels[i + j] ?? `<div class="lbl"></div>`);
    }
    rows.push(`<div class="row">${cells.join("")}</div>`);
  }
  const html = `<!doctype html><html><head><meta charset="utf-8"><title>Barcodes</title><style>
    *{box-sizing:border-box;-webkit-print-color-adjust:exact;print-color-adjust:exact;} body{margin:0;font-family:Arial,Helvetica,sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
    @page{ size:${pageW}mm ${hMm}mm; margin:0; }
    .row{display:flex;width:${pageW}mm;height:${hMm}mm;page-break-after:always;}
    .row:last-child{page-break-after:auto;}
    .gap{width:${gapMm}mm;flex:0 0 ${gapMm}mm;}
    .lbl{width:${wMm}mm;height:${hMm}mm;flex:0 0 ${wMm}mm;padding:0.8mm 1.6mm;display:flex;flex-direction:column;align-items:center;justify-content:center;overflow:hidden;}
    .pname{width:100%;font-size:10pt;font-weight:700;text-align:center;line-height:1.08;word-break:break-word;overflow-wrap:break-word;}
    .sku{width:100%;font-size:9.5pt;font-weight:700;text-align:center;line-height:1.1;margin-top:0.4mm;}
    .bc{line-height:0;margin-top:0.5mm;width:${bcW}mm;} .bc svg{display:block;width:100%;shape-rendering:crispEdges;}
    .bc svg rect{fill:#000;}
    .code{width:100%;font-size:10pt;font-weight:700;letter-spacing:0.5px;font-family:'Courier New',monospace;line-height:1.1;color:#000;margin-top:0.2mm;text-align:center;}
  </style></head><body>${rows.join("")}<script>
    (function(){
      // Size each product name to be as LARGE as possible while fitting on at
      // most two lines in the space left after the SKU, barcode and code — and
      // then a hard clamp guarantees it is NEVER clipped (shrinks until it fits).
      var MAXPX = 13 * 96 / 72, MINPX = 5, LH = 1.08;  // cap the name at 13pt
      function H(el){ return el ? el.getBoundingClientRect().height : 0; }
      function MT(el){ return el ? (parseFloat(getComputedStyle(el).marginTop) || 0) : 0; }
      var lbls = document.getElementsByClassName('lbl');
      for (var i = 0; i < lbls.length; i++) {
        var lbl = lbls[i];
        var name = lbl.querySelector('.pname');
        if (!name) continue;
        var sku = lbl.querySelector('.sku');
        var bc = lbl.querySelector('.bc');
        var code = lbl.querySelector('.code');
        var cs = getComputedStyle(lbl);
        var padV = parseFloat(cs.paddingTop || '0') + parseFloat(cs.paddingBottom || '0');
        // Measured height taken by everything other than the name (incl. margins).
        var used = H(sku) + H(bc) + H(code) + MT(sku) + MT(bc) + MT(code) + MT(name);
        var avail = lbl.clientHeight - padV - used - 2;
        if (avail < 8) avail = 8;
        var maxW = name.clientWidth;
        // Binary-search the largest font that fits the height, the width, and 2 lines.
        var lo = MINPX, hi = MAXPX;
        for (var k = 0; k < 24; k++) {
          var mid = (lo + hi) / 2;
          name.style.fontSize = mid + 'px';
          var lines = Math.round(name.scrollHeight / (mid * LH));
          var fits = (name.scrollHeight <= avail) && (name.scrollWidth <= maxW + 0.5) && (lines <= 2);
          if (fits) lo = mid; else hi = mid;
        }
        name.style.fontSize = lo + 'px';
        // Hard safety: never let the name exceed its space — shrink until it fits.
        var guard = 0;
        while (name.scrollHeight > avail && lo > MINPX && guard < 60) {
          lo -= 0.5; name.style.fontSize = lo + 'px'; guard++;
        }
      }
    })();
  </script></body></html>`;
  const iframe = document.createElement("iframe");
  iframe.setAttribute("aria-hidden", "true");
  Object.assign(iframe.style, { position: "fixed", right: "0", bottom: "0", width: "0", height: "0", border: "0" });
  document.body.appendChild(iframe);
  const doc = iframe.contentWindow?.document;
  if (!doc) { document.body.removeChild(iframe); return; }
  doc.open(); doc.write(html); doc.close();
  const win = iframe.contentWindow;
  window.setTimeout(() => {
    try { win?.focus(); win?.print(); } catch { /* ignore */ }
    window.setTimeout(() => { try { document.body.removeChild(iframe); } catch { /* ignore */ } }, 1500);
  }, 300);
}
// Per-size barcode items for a Collections row: prefers the row's stored
// per-size SKU/barcode lines, else regenerates from the SKU base.
// Shared popup: lists each variant ACROSS with an editable copy count
// (pre-filled from the ordered qty), fetches any missing barcodes from Shopify
// on the fly, then prints the labels.
export function PrintBarcodesModal({ title, items, productId, onClose }: { title: string; items: BarcodeItem[]; productId?: string; onClose: () => void }) {
  const [rows, setRows] = useState<BarcodeItem[]>(items);
  const [counts, setCounts] = useState<number[]>(() => items.map((it) => Math.max(0, Math.floor(it.qty) || 0)));
  const [setup, setSetup] = useState<LabelSetup>(() => loadLabelSetup());
  const [showSetup, setShowSetup] = useState(false);
  const updateSetup = (patch: Partial<LabelSetup>) => setSetup((cur) => {
    const next = { ...cur, ...patch };
    try { window.localStorage.setItem(LABEL_SETUP_KEY, JSON.stringify(next)); } catch { /* ignore */ }
    return next;
  });
  const codesFetcher = useFetcher<{ variants?: Array<{ title: string; sku: string; barcode: string }> }>();
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === "Escape") onClose(); };
    document.addEventListener("keydown", onKey);
    return () => document.removeEventListener("keydown", onKey);
  }, [onClose]);
  // Fill any missing barcodes straight from Shopify (one product at a time).
  useEffect(() => {
    if (!productId) return;
    if (!rows.some((r) => !r.barcode)) return;
    codesFetcher.load(`/api/product-variant-codes?productId=${encodeURIComponent(productId)}`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [productId]);
  useEffect(() => {
    const variants = codesFetcher.data?.variants;
    if (!variants?.length) return;
    const byLabel = new Map<string, { sku: string; barcode: string }>();
    for (const v of variants) byLabel.set(normalizeVariantSizeLabel(v.title), { sku: v.sku, barcode: v.barcode });
    setRows((prev) => prev.map((r) => {
      if (r.barcode) return r;
      const m = byLabel.get(normalizeVariantSizeLabel(r.label));
      return m && m.barcode ? { ...r, barcode: m.barcode, sku: r.sku || m.sku } : r;
    }));
  }, [codesFetcher.data]);
  const fetching = codesFetcher.state !== "idle";
  const total = counts.reduce((s, n, i) => s + (rows[i]?.barcode ? (Number(n) || 0) : 0), 0);
  const anyMissing = rows.some((it) => !it.barcode);
  if (typeof document === "undefined") return null;
  return createPortal(
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.55)", zIndex: 1600, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }} onClick={onClose}>
      <div style={{ background: "#fff", borderRadius: 12, width: 620, maxWidth: "100%", maxHeight: "82vh", display: "flex", flexDirection: "column", boxShadow: "0 24px 60px rgba(0,0,0,0.3)", overflow: "hidden" }} onClick={(e) => e.stopPropagation()}>
        <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 12, padding: "16px 18px 10px" }}>
          <div>
            <div style={{ fontWeight: 700, fontSize: 15, color: "#111827" }}>Print barcodes</div>
            <div style={{ fontSize: 12, color: "#6b7280", marginTop: 2 }}>{title}{fetching ? " · fetching barcodes from Shopify…" : ""}</div>
          </div>
          <button type="button" onClick={onClose} title="Close" style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 20, lineHeight: 1, color: "#9ca3af", padding: 0 }}>×</button>
        </div>
        {/* Variants laid out ACROSS (wrap to new lines as needed). */}
        <div style={{ flex: 1, overflowY: "auto", padding: "4px 18px 12px", display: "flex", flexWrap: "wrap", gap: 10 }}>
          {rows.map((it, i) => (
            <div key={i} style={{ border: "1px solid #e5e7eb", borderRadius: 10, padding: "10px 12px", width: 128, textAlign: "center", background: it.barcode ? "#fff" : "#fef2f2" }}>
              <div style={{ fontWeight: 700, fontSize: 15, color: "#111827" }}>{it.label || "—"}</div>
              <div style={{ fontFamily: "monospace", fontSize: 10.5, color: it.barcode ? "#6b7280" : "#dc2626", margin: "3px 0 9px", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }} title={it.barcode || "no barcode"}>{it.barcode || (fetching ? "…" : "no barcode")}</div>
              <input
                type="number"
                min={0}
                value={counts[i]}
                disabled={!it.barcode}
                onChange={(e) => setCounts((cur) => cur.map((c, j) => j === i ? Math.max(0, Math.floor(Number(e.target.value) || 0)) : c))}
                style={{ width: 72, textAlign: "center", border: "1px solid #d1d5db", borderRadius: 6, padding: "6px 8px", fontSize: 14, opacity: it.barcode ? 1 : 0.5 }}
              />
              <div style={{ fontSize: 10, color: "#9ca3af", marginTop: 3 }}>copies</div>
            </div>
          ))}
          {rows.length === 0 && <div style={{ fontSize: 13, color: "#9ca3af", padding: "12px 0" }}>No variants to print.</div>}
        </div>
        {anyMissing && !fetching && <div style={{ fontSize: 12, color: "#b45309", padding: "0 18px 8px" }}>Some sizes still have no barcode in Shopify — those are skipped.</div>}
        {/* Label media setup — match the physical roll (2-up 50×25 by default). */}
        <div style={{ borderTop: "1px solid #f1f5f9", padding: "8px 18px" }}>
          <button type="button" onClick={() => setShowSetup((v) => !v)} style={{ background: "transparent", border: "none", color: "#6b7280", fontSize: 12, fontWeight: 700, cursor: "pointer", padding: 0 }}>
            ⚙ Label size: {setup.across} across · {setup.wMm}×{setup.hMm}mm {showSetup ? "▲" : "▼"}
          </button>
          {showSetup && (
            <div style={{ display: "flex", flexWrap: "wrap", gap: 12, marginTop: 8, alignItems: "flex-end" }}>
              {([
                { k: "across", label: "Labels across", min: 1, max: 4 },
                { k: "wMm", label: "Label width (mm)", min: 10, max: 200 },
                { k: "hMm", label: "Label height (mm)", min: 8, max: 200 },
                { k: "gapMm", label: "Gap between (mm)", min: 0, max: 20 },
              ] as const).map((f) => (
                <label key={f.k} style={{ display: "flex", flexDirection: "column", gap: 3, fontSize: 11, color: "#6b7280", fontWeight: 600 }}>
                  {f.label}
                  <input
                    type="number"
                    min={f.min}
                    max={f.max}
                    value={setup[f.k]}
                    onChange={(e) => updateSetup({ [f.k]: Math.max(f.min, Math.min(f.max, Number(e.target.value) || 0)) } as Partial<LabelSetup>)}
                    style={{ width: 84, border: "1px solid #d1d5db", borderRadius: 6, padding: "5px 8px", fontSize: 13 }}
                  />
                </label>
              ))}
            </div>
          )}
        </div>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, padding: "12px 18px", borderTop: "1px solid #f1f5f9" }}>
          <span style={{ fontSize: 12, color: "#6b7280" }}>{total} label{total === 1 ? "" : "s"}</span>
          <div style={{ display: "flex", gap: 8 }}>
            <button type="button" onClick={onClose} style={{ background: "#f3f4f6", color: "#374151", border: "none", borderRadius: 8, padding: "8px 16px", fontSize: 13.5, fontWeight: 600, cursor: "pointer" }}>Cancel</button>
            <button type="button" disabled={total <= 0} onClick={() => printBarcodeLabels(title, rows.map((it, i) => ({ ...it, count: counts[i] })), setup)} style={{ background: total > 0 ? "#0d9488" : "#9ca3af", color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontSize: 13.5, fontWeight: 700, cursor: total > 0 ? "pointer" : "default" }}>🖨 Print</button>
          </div>
        </div>
      </div>
    </div>,
    document.body,
  );
}
