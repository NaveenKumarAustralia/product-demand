import type { Workbook } from "exceljs";

// ExcelJS 4.4 declares xlsx.load's input as an ArrayBuffer.
// File.arrayBuffer() supplies the exact uploaded bytes without a pooled Buffer view.
export function loadCollectionWorkbook(workbook: Workbook, bytes: ArrayBuffer) {
  return workbook.xlsx.load(bytes);
}

// ExcelJS resolves drawing relationships to a zero-based media array ID.
// Loaded media records have no index property; use the public getImage API.
export function getCollectionWorkbookImage(workbook: Workbook, rawId: unknown) {
  if (typeof rawId !== "number" && !(typeof rawId === "string" && /^\d+$/.test(rawId))) return undefined;
  const id = Number(rawId);
  if (!Number.isSafeInteger(id) || id < 0) return undefined;
  return workbook.getImage(id);
}
