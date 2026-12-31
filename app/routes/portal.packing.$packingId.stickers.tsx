import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import PDFDocument from "pdfkit";
import prisma from "../db.server";
import bwipjs from "bwip-js/node";
import { realProductGid, rowVariantNodes } from "../variant-group";

// Landscape A4 PDF, one sub-table per box. Each sub-table mirrors the
// packing list columns: Box | Name | Free Size | XS | S | M | L | XL |
// 2XL | 3XL | (any extras) | Total. The Box cell is drawn as a tall
// "merged" cell down the left of the sub-table. If a box has more
// lines than fit on one page, the sub-table splits across pages — the
// table header and the merged box cell are redrawn at the top of each
// new page so rows remain aligned. Row heights auto-grow to fit
// wrapped names so text never escapes its cell.

const BASELINE_SIZES = ["Free Size", "XS", "S", "M", "L", "XL", "2XL", "3XL", "S/M", "M/L", "L/XL"];

function canonicalSizeKey(value: string): string {
  return value.trim().toLowerCase().replace(/\s+/g, "").replace(/-/g, "/");
}

function normalizeQtys(value: unknown): Record<string, number> {
  if (!value || typeof value !== "object") return {};
  const out: Record<string, number> = {};
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
    const num = Number(v);
    if (Number.isFinite(num) && num > 0) out[k] = num;
  }
  return out;
}

export const loader = async ({ params, request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const packingId = Number(params.packingId);
  if (!Number.isFinite(packingId) || packingId <= 0) {
    throw new Response("Invalid packing list id", { status: 400 });
  }

  const list = await prisma.packingList.findUnique({
    where: { id: packingId },
    include: { lines: { orderBy: [{ sortOrder: "asc" }, { id: "asc" }] } },
  });
  if (!list) throw new Response("Packing list not found", { status: 404 });

  // Master size-column list for the whole packing list.
  const baselineCanon = new Set(BASELINE_SIZES.map(canonicalSizeKey));
  const extraLabelByCanon = new Map<string, string>();
  for (const line of list.lines) {
    const qtys = normalizeQtys(line.qtys);
    for (const key of Object.keys(qtys)) {
      const trimmed = key.trim();
      if (!trimmed) continue;
      const canon = canonicalSizeKey(trimmed);
      if (baselineCanon.has(canon)) continue;
      if (!extraLabelByCanon.has(canon)) extraLabelByCanon.set(canon, trimmed);
    }
  }
  const sizeColumns = [...BASELINE_SIZES, ...extraLabelByCanon.values()];

  const qtyForSize = (qtys: Record<string, number>, label: string): number => {
    if (qtys[label]) return qtys[label];
    const canon = canonicalSizeKey(label);
    for (const [key, qty] of Object.entries(qtys)) {
      if (canonicalSizeKey(key) === canon) return qty;
    }
    return 0;
  };

  // Shopify SKU + barcode for every size of every product on the list
  // (Koku 17 Dec 2026: stickers show SKU and a scannable barcode per size).
  const variantInfo = new Map<string, Map<string, { sku: string; barcode: string }>>();
  const productIds: string[] = Array.from(new Set(list.lines.map((l: { productId: string | null }) => String(l.productId ?? "").trim()).filter(Boolean)));
  const session = productIds.length
    ? await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null)
    : null;
  if (session?.shop && session.accessToken) {
    const gids = Array.from(new Set(productIds.map((id) => realProductGid(id)).filter(Boolean)));
    for (let i = 0; i < gids.length; i += 40) {
      const ids = gids.slice(i, i + 40);
      try {
        const res = await fetch(`https://${session.shop}/admin/api/2025-10/graphql.json`, {
          method: "POST",
          headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": session.accessToken },
          body: JSON.stringify({ query: `query($ids:[ID!]!){ nodes(ids:$ids){ ... on Product { id options { name values } variants(first:100){ nodes { title sku barcode selectedOptions { name value } } } } } }`, variables: { ids } }),
        });
        const json = (await res.json().catch(() => null)) as { data?: { nodes?: Array<{ id?: string; options?: Array<{ name?: string; values?: string[] }>; variants?: { nodes?: Array<{ title?: string; sku?: string | null; barcode?: string | null; selectedOptions?: Array<{ name?: string; value?: string }> }> } } | null> } } | null;
        for (const n of json?.data?.nodes ?? []) {
          if (!n?.id) continue;
          // Regular and Tall are separate rows of one Shopify product: each row
          // id gets only its own length's SKUs and barcodes (Koku 1 Jan 2027).
          for (const rowId of productIds.filter((id) => realProductGid(id) === n.id)) {
            const bySize = new Map<string, { sku: string; barcode: string }>();
            for (const v of rowVariantNodes(rowId, n.options, n.variants?.nodes ?? [])) {
              const size = (v.selectedOptions ?? []).find((o) => (o.name ?? "").toLowerCase() === "size")?.value ?? (v.title === "Default Title" ? "Free Size" : v.title ?? "");
              const info = { sku: (v.sku ?? "").trim(), barcode: (v.barcode ?? "").trim() };
              const k = canonicalSizeKey(size);
              const cur = bySize.get(k);
              if (!cur || (!cur.barcode && info.barcode)) bySize.set(k, info);
            }
            variantInfo.set(rowId, bySize);
          }
        }
      } catch { /* stickers still print without barcodes */ }
    }
  }
  const infoFor = (productId: string | null, size: string) => {
    const bySize = variantInfo.get(String(productId ?? "").trim());
    return bySize?.get(canonicalSizeKey(size)) ?? (canonicalSizeKey(size) === canonicalSizeKey("Free Size") && bySize?.size === 1 ? [...bySize.values()][0] : undefined);
  };

  // Group lines by box; one row per size inside each box.
  type LineRow = { name: string; size: string; sku: string; barcode: string; qty: number };
  type Box = { boxNo: string; lines: LineRow[] };
  const boxes: Box[] = [];
  let currentBox = "";
  for (const line of list.lines) {
    const explicit = (line.boxNumber ?? "").trim();
    if (explicit) currentBox = explicit;
    const qtys = normalizeQtys(line.qtys);
    const boxKey = currentBox || "—";
    const rows: LineRow[] = [];
    for (const size of sizeColumns) {
      const qty = qtyForSize(qtys, size);
      if (!(qty > 0)) continue;
      const info = infoFor(line.productId, size);
      rows.push({ name: line.productTitle || "Untitled", size, sku: info?.sku || (line.sku ?? "").trim(), barcode: info?.barcode ?? "", qty });
    }
    if (!rows.length) continue;
    const last = boxes[boxes.length - 1];
    if (last && last.boxNo === boxKey) last.lines.push(...rows);
    else boxes.push({ boxNo: boxKey, lines: rows });
  }

  if (boxes.length === 0) {
    throw new Response("Packing list has no boxed items to print", { status: 400 });
  }

  // Barcode pictures (Code 128), made once per barcode.
  const barcodePng = new Map<string, Buffer | null>();
  for (const b of new Set(boxes.flatMap((x) => x.lines.map((l) => l.barcode)).filter(Boolean))) {
    try { barcodePng.set(b, await bwipjs.toBuffer({ bcid: "code128", text: b, scale: 3, height: 9, includetext: false })); }
    catch { barcodePng.set(b, null); }
  }

  // ── PDF setup ────────────────────────────────────────────────────
  const doc = new PDFDocument({ size: "A4", layout: "landscape", margin: 24 });
  const chunks: Buffer[] = [];
  doc.on("data", (chunk) => chunks.push(Buffer.from(chunk)));
  const finished = new Promise<Buffer>((resolve, reject) => {
    doc.on("end", () => resolve(Buffer.concat(chunks)));
    doc.on("error", reject);
  });

  const listLabel = (list.invoiceNumber || list.title || `Packing list #${list.id}`).trim();
  const pageWidth = doc.page.width - doc.page.margins.left - doc.page.margins.right;

  // Box | Name | Size | SKU | Barcode | Qty. No box number printed (Koku):
  // the box column is left blank to write the number when the box is placed.
  const cols = { box: 70, size: 70, sku: 150, barcode: 210, qty: 60 };
  const nameColWidth = pageWidth - cols.box - cols.size - cols.sku - cols.barcode - cols.qty;
  const baseRowHeight = 44;
  const rowPadY = 6;
  const boxGap = 14;
  const headerRowHeight = 24;
  const HEADER_FILL = "#f0c8b8";
  const BORDER = "#94a3b8";

  const measureRowHeight = (line: LineRow): number => {
    doc.fontSize(11);
    const nameHeight = doc.heightOfString(line.name, { width: nameColWidth - 12 });
    return Math.max(baseRowHeight, Math.ceil(nameHeight) + rowPadY * 2);
  };

  const drawPageHeader = () => {
    doc.y = doc.page.margins.top;
    doc.fontSize(13).fillColor("#111827")
      .text(listLabel, doc.page.margins.left, doc.y, { width: pageWidth, align: "left" });
    doc.moveDown(0.4);
  };

  const drawBoxChunk = (_boxNo: string, chunkLines: LineRow[], chunkHeights: number[]) => {
    const x0 = doc.page.margins.left;
    const y = doc.y;
    const dataHeight = chunkHeights.reduce((sum, h) => sum + h, 0);
    doc.save().rect(x0, y, pageWidth, headerRowHeight).fill(HEADER_FILL).restore();
    doc.lineWidth(0.6).strokeColor(BORDER);
    let hx = x0;
    const head: Array<[string, number]> = [["Box no.", cols.box], ["Name", nameColWidth], ["Size", cols.size], ["SKU", cols.sku], ["Barcode", cols.barcode], ["Qty", cols.qty]];
    for (const [label, w] of head) {
      doc.rect(hx, y, w, headerRowHeight).stroke();
      doc.fillColor("#111827").fontSize(10).text(label, hx + 2, y + 7, { width: w - 4, align: "center" });
      hx += w;
    }
    // Box cell: merged and left blank (number written on the box later).
    const dataY = y + headerRowHeight;
    doc.rect(x0, dataY, cols.box, dataHeight).stroke();
    let ry = dataY;
    chunkLines.forEach((line, idx) => {
      const rowH = chunkHeights[idx];
      let cx = x0 + cols.box;
      const cell = (w: number) => { doc.rect(cx, ry, w, rowH).stroke(); };
      cell(nameColWidth);
      doc.fillColor("#111827").fontSize(11).text(line.name, cx + 6, ry + rowPadY, { width: nameColWidth - 12, align: "left" });
      cx += nameColWidth;
      cell(cols.size);
      doc.fontSize(12).text(line.size, cx, ry + rowH / 2 - 6, { width: cols.size, align: "center" });
      cx += cols.size;
      cell(cols.sku);
      doc.fontSize(10).text(line.sku || "—", cx + 4, ry + rowH / 2 - 5, { width: cols.sku - 8, align: "center" });
      cx += cols.sku;
      cell(cols.barcode);
      const png = line.barcode ? barcodePng.get(line.barcode) : null;
      if (png) {
        doc.image(png, cx + 10, ry + 4, { fit: [cols.barcode - 20, rowH - 18], align: "center" });
        doc.fontSize(8).text(line.barcode, cx, ry + rowH - 12, { width: cols.barcode, align: "center" });
      } else {
        doc.fontSize(10).fillColor("#9ca3af").text(line.barcode || "no barcode", cx, ry + rowH / 2 - 5, { width: cols.barcode, align: "center" }).fillColor("#111827");
      }
      cx += cols.barcode;
      cell(cols.qty);
      doc.fontSize(14).text(String(line.qty), cx, ry + rowH / 2 - 7, { width: cols.qty, align: "center" });
      ry += rowH;
    });
    doc.y = dataY + dataHeight;
  };

  drawPageHeader();

  for (const box of boxes) {
    const allHeights = box.lines.map(measureRowHeight);
    let cursor = 0;
    while (cursor < box.lines.length) {
      const bottomLimit = doc.page.height - doc.page.margins.bottom;
      const minNeeded = headerRowHeight + allHeights[cursor];
      if (doc.y + minNeeded > bottomLimit) {
        doc.addPage();
        drawPageHeader();
      }
      let used = doc.y + headerRowHeight;
      let endIdx = cursor;
      while (endIdx < box.lines.length) {
        const h = allHeights[endIdx];
        if (used + h > bottomLimit) break;
        used += h;
        endIdx++;
      }
      if (endIdx === cursor) endIdx = cursor + 1;
      drawBoxChunk(box.boxNo, box.lines.slice(cursor, endIdx), allHeights.slice(cursor, endIdx));
      cursor = endIdx;
      if (cursor < box.lines.length) {
        doc.addPage();
        drawPageHeader();
      }
    }
    doc.y += boxGap;
  }

  doc.end();
  const pdfBuffer = await finished;
  const safeName = (list.invoiceNumber || list.title || `packing-${list.id}`)
    .replace(/[^a-z0-9-]+/gi, "-")
    .replace(/^-+|-+$/g, "")
    .toLowerCase() || `packing-${list.id}`;
  return new Response(pdfBuffer, {
    headers: {
      "Content-Type": "application/pdf",
      "Content-Disposition": `attachment; filename="stickers-${safeName}.pdf"`,
      "Content-Length": String(pdfBuffer.length),
    },
  });
};
