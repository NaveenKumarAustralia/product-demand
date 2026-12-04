import { readPortalRequestIdentity, canReadPortalPage, canReadPortalCollectionKind, canReadPortalCollectionParent, canReadPortalSupplierOrderParent, canReadPortalSampleNoteParent } from "./portal-session.server.mjs";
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


/** The hub uses the same reply action as the cell drawer. Group metadata
 * has no collection kind and is shared by both collection pages. Until a
 * group-specific access policy is agreed, require both grants for group
 * replies rather than infer a department from a caller-supplied page. */
export async function authorizeReplyParent(prisma: import('@prisma/client').Prisma.TransactionClient, identity: NonNullable<Awaited<ReturnType<typeof readPortalRequestIdentity>>>, parent: {entityType:string;orderId:number;entityKey:string|null;field:string;parentMessageId:number|null}) {
  if (parent.parentMessageId !== null) return false;
  if (parent.entityType === "collection_sheet") {
    return parent.field === "hub_note" && parent.entityKey === null &&
      await canReadPortalCollectionParent(prisma, identity, parent.orderId);
  }
  if (parent.entityType === "collection_group") {
    if (parent.orderId !== 0 || !parent.entityKey || parent.field !== "hub_note" ||
        !canReadPortalPage(identity,"collections") || !canReadPortalPage(identity,"jj-new-products")) return false;
    const setting = await prisma.portalSetting.findUnique({where:{key:"collections-groups-v1"},select:{value:true}});
    const value = setting?.value;
    const groups = Array.isArray(value) ? value : value && typeof value === "object" && !Array.isArray(value) ? value.groups : null;
    return Array.isArray(groups) && groups.filter(g => g && typeof g === "object" && !Array.isArray(g) && g.id === parent.entityKey).length === 1;
  }
  return authorizeThread(prisma, identity, parent);
}
