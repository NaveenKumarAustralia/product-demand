// Review-only status/cut transaction; not called by the portal or MCP yet.
// Fabric stock is manual in the current portal. Do not add stock deductions here.
const productionStages = new Set(["on_production", "ready", "in_shipment"]);

export async function transitionManualRestockStatus(db, {orderId, expectedShop, newStatus, actorName}) {
  if (typeof expectedShop !== "string" || !expectedShop || typeof newStatus !== "string" || !newStatus.trim())
    throw new Error("Shop and status are required");
  return db.$transaction(async tx => {
    const locked = await tx.$queryRaw`SELECT "id" FROM "SupplierOrder" WHERE "id"=${orderId} FOR UPDATE`;
    if (locked.length !== 1) throw new Error("Restock order not found");
    const order = await tx.supplierOrder.findUniqueOrThrow({
      where: {id: orderId}, include: {lines: {select: {qtyOrdered: true}}}
    });
    if (order.shop !== expectedShop) throw new Error("Restock order shop mismatch");
    const previousStatus = order.supplierStatus;
    const cut = await tx.productionCutRecord.findUnique({where: {supplierOrderId: orderId}});
    if (cut && cut.shop !== expectedShop) throw new Error("Production cut shop mismatch");
    const enteringProduction = productionStages.has(newStatus) && !productionStages.has(previousStatus);
    const qty = order.totalQty > 0 ? order.totalQty : order.lines.reduce((sum, line) => sum + (line.qtyOrdered || 0), 0);
    if (productionStages.has(newStatus)) {
      const fields = {qty, productTitle: order.productTitle ?? "(untitled)", supplier: order.supplier ?? null,
        productType: order.productType ?? null, productId: order.productId ?? null};
      if (cut) {
        await tx.supplierOrder.update({where: {id: orderId}, data: {supplierStatus: newStatus}});
        await tx.productionCutRecord.update({where: {supplierOrderId: orderId}, data: fields});
      } else if (enteringProduction) {
        const productionDate = order.productionDate ?? new Date();
        await tx.supplierOrder.update({where: {id: orderId}, data: {supplierStatus: newStatus, productionDate}});
        await tx.productionCutRecord.create({data: {...fields, shop: order.shop, supplierOrderId: orderId,
          productionDate, createdByName: actorName ?? null}});
      } else {
        // Do not manufacture historical cut records for orders already in production.
        await tx.supplierOrder.update({where: {id: orderId}, data: {supplierStatus: newStatus}});
      }
    } else {
      // Preserve current portal reversal semantics. Only the linked cut is removed;
      // no historical cut whose order no longer exists is touched.
      await tx.supplierOrder.update({where: {id: orderId}, data: {supplierStatus: newStatus, productionDate: null}});
      if (cut) await tx.productionCutRecord.delete({where: {supplierOrderId: orderId}});
    }
    return {previousStatus, newStatus, productTitle: order.productTitle};
  }, {isolationLevel: "ReadCommitted", maxWait: 10000, timeout: 20000});
}
