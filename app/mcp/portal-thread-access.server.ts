import { readPortalRequestIdentity, canReadPortalPage, canReadPortalCollectionKind, canReadPortalSupplierOrderParent, canReadPortalSampleNoteParent } from "./portal-session.server.mjs";
import { validFabricMessageSheets } from "./fabric-message-rows.js";

// Gate actual cell access before legacy note/receipt behavior.
// Transactional authorization and legacy-note materialization migration still required before deployment.
export async function authorizeThread(prisma: import('@prisma/client').Prisma.TransactionClient, identity: NonNullable<Awaited<ReturnType<typeof readPortalRequestIdentity>>>, where: {entityType:string;orderId:number;entityKey:string|null;field:string}) {
  const {entityType, orderId, entityKey, field} = where;
  if (entityType === "supplier_order") {
    if (entityKey !== null) return false;
    return field === "sample_notes"
      ? canReadPortalSampleNoteParent(prisma, identity, orderId, entityType, field, entityKey)
      : canReadPortalSupplierOrderParent(prisma, identity, orderId, field);
  }
  if (entityType === "collection_row") {
    if (orderId <= 0 || !entityKey || !["factoryNotes","notes","loadingNotes"].includes(field) ||
        (!canReadPortalPage(identity, "collections") && !canReadPortalPage(identity, "jj-new-products"))) return false;
    const parent = await prisma.collection.findUnique({where:{id:orderId},select:{kind:true,rows:true}});
    return !!parent && canReadPortalCollectionKind(identity,parent.kind) &&
      Array.isArray(parent.rows) && parent.rows.filter(row => row && typeof row === "object" && !Array.isArray(row) && row.__rowKey === entityKey).length === 1;
  }
  if (entityType === "fabric_row") {
    if (orderId !== 0 || !entityKey || field !== "notes" || !canReadPortalPage(identity, "fabric")) return false;
    const setting = await prisma.portalSetting.findUnique({where:{key:"production-portal-fabric-manual-sheets-v1"},select:{value:true}});
    if (!validFabricMessageSheets(setting?.value)) return false;
    let count = 0, visible = false;
    for (const sheet of setting!.value as unknown as {name:string;headers:string[];rows:unknown[][]}[]) {
      const i = sheet.headers.findIndex(h => typeof h === "string" && h.trim() === "__rowKey");
      if (i < 0) continue;
      const hidden = ["new fabric on order","fabric on order"].includes(sheet.name.trim().toLowerCase().replace(/\s+/g," "));
      for (const row of sheet.rows) {
        if (typeof row[i] === "string" && (row[i] as string).trim() === entityKey) {
          count++;
          if (!hidden) visible = true;
        }
      }
    }
    return count === 1 && visible;
  }
  return false;
}

