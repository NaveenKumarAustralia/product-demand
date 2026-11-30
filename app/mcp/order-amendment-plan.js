// Review-only pure planner. Not wired into runtime preview or confirmation.
export function planOrderAmendment(order,cut,changes) {
  // Deliberately limited to uncut, unreceived, existing-line Karma East orders.
  // Do not infer new Shopify variants, delete lines, or alter fabric/cut history.
  const fail = message => { throw new Error(message); };
  const int = n => Number.isInteger(n) && n >= 0 && n <= 2147483647;
  const positive = n => int(n) && n > 0;
  const visible = s => typeof s === "string" && s.trim().length > 0;
  const key = s => s.trim().toUpperCase().replace(/\s*[-/]\s*/g,"/");
  if (!order || !positive(order.id) || !visible(order.shop) || !visible(order.productId) || !visible(order.productTitle))
    fail("Invalid order identity");
  if (order.supplier !== "Karma East" || order.status !== "open" || order.supplierStatus !== "on_order" ||
      order.packingListId !== null || order.productionDate !== null || order.fabricConsumed !== false ||
      !(order.fabricConsumedMeters === null || order.fabricConsumedMeters === 0) || cut !== null)
    fail("Order requires manual amendment: unsupported supplier, status, shipment, cut or fabric consumption");
  if (!Array.isArray(order.lines) || order.lines.length === 0 || !int(order.totalQty))
    fail("Invalid order lines or total");
  const bySize = new Map(), ids = new Set(), variants = new Set();
  let sum = 0;
  for (const l of order.lines) {
    if (!l || !positive(l.id) || l.orderId !== order.id || !visible(l.variantId) || !visible(l.variantTitle) ||
        !int(l.qtyOrdered) || l.qtyReceived !== 0 || ids.has(l.id) || variants.has(l.variantId))
      fail("Invalid, duplicated or received order line; manual amendment required");
    const size = key(l.variantTitle);
    if (bySize.has(size)) fail("Ambiguous size aliases; manual amendment required");
    ids.add(l.id); variants.add(l.variantId); bySize.set(size,l);
    sum += l.qtyOrdered;
  }
  if (!int(sum) || sum !== order.totalQty) fail("Order total does not match line quantities");
  if (!Array.isArray(changes) || changes.length === 0 || changes.length > order.lines.length)
    fail("Invalid size changes");
  const used = new Set(), updates = [];
  let totalAfter = sum;
  for (const c of changes) {
    if (!c || !visible(c.size) || Object.keys(c).some(k=>!["size","add","setTo"].includes(k)))
      fail("Invalid size change");
    const size = key(c.size), l = bySize.get(size);
    if (!l) fail("New or unknown size requires manual amendment");
    if (used.has(size)) fail("Repeated size or alias");
    used.add(size);
    const hasAdd = c.add !== undefined, hasSet = c.setTo !== undefined;
    if (hasAdd === hasSet || (hasAdd && !Number.isSafeInteger(c.add)) || (hasSet && !int(c.setTo)))
      fail("Specify exactly one valid add or setTo");
    const after = hasAdd ? l.qtyOrdered + c.add : c.setTo;
    if (!positive(after)) fail("Zero, negative or overflowing quantities require manual amendment");
    if (after === l.qtyOrdered) continue;
    updates.push({lineId:l.id,variantId:l.variantId,size:l.variantTitle,before:l.qtyOrdered,after});
    totalAfter += after - l.qtyOrdered;
  }
  if (!updates.length) fail("No effective change");
  if (!positive(totalAfter)) fail("Invalid resulting total");
  // Keep all order and line fields (including cost, SKU, barcode and timestamps)
  // in an immutable-by-copy JSON snapshot for future exact stale checks.
  const before = JSON.parse(JSON.stringify({...order,lines:[...order.lines].sort((a,b)=>a.id-b.id)}));
  return {before,cut:null,updates:updates.sort((a,b)=>a.lineId-b.lineId),totalAfter};
}
