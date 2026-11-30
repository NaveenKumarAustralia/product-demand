// Parent-first manual restock quantity transaction. Shopify lookup stays outside the lock.
export async function updateManualRestockQuantity(db, {orderId, expectedOrder, size, equivalents, qtyOrdered, matchingVariant}) {
  if (!expectedOrder) throw new Error("Restock order not found");
  return db.$transaction(async tx => {
    const locked = await tx.$queryRaw`SELECT "id" FROM "SupplierOrder" WHERE "id"=${orderId} FOR UPDATE`;
    if (locked.length !== 1) throw new Error("Restock order not found");
    const current = await tx.supplierOrder.findUniqueOrThrow({
      where: {id: orderId}, select: {shop:true, productId:true}
    });
    if (current.shop !== expectedOrder.shop || current.productId !== expectedOrder.productId)
      throw new Error("Restock product changed while loading variant; reload and retry");
    const lines = await tx.orderLine.findMany({
      where: {orderId, variantTitle:{in:equivalents}},
      orderBy:{id:"asc"}, select:{id:true,variantId:true,qtyOrdered:true}
    });
    const previousQty = lines.length ? lines[0].qtyOrdered : 0;
      if (!lines.length) {
        await tx.orderLine.create({
          data: {
            orderId,
            variantId: matchingVariant?.id ?? `${orderId}:${size}`,
            variantTitle: size,
            sku: matchingVariant?.sku ?? null,
            qtyOrdered,
          },
        });
      } else {
        await tx.orderLine.update({
          where: { id: lines[0].id },
          data: {
            qtyOrdered,
            variantTitle: size,
            ...(matchingVariant ? {
              variantId: matchingVariant.id,
              sku: matchingVariant.sku,
            } : {}),
          },
        });

        if (lines.length > 1) {
          await tx.orderLine.updateMany({
            where: { id: { in: lines.slice(1).map((line) => line.id) } },
            data: { qtyOrdered: 0 },
          });
        }
      }

      const allLines = await tx.orderLine.findMany({
        where: { orderId },
        select: { qtyOrdered: true },
      });
      await tx.supplierOrder.update({
        where: { id: orderId },
        data: { totalQty: allLines.reduce((sum, line) => sum + line.qtyOrdered, 0) },
      });
    return previousQty;
  }, {isolationLevel:"ReadCommitted",maxWait:10000,timeout:20000});
}
