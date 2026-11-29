// Read-only, explicitly projected detail pages. No images, raw JSON fields or writes.
function validateDetailPage(id, offset, limit) {
  if (!Number.isSafeInteger(id) || id < 1 || id > 2147483647) throw new Error("Invalid record ID");
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > 10000) throw new Error("Invalid offset");
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 50) throw new Error("Invalid limit");
}
function boundedNotes(notes) {
  return typeof notes === "string" ? notes.length > 2000 ? notes.slice(0, 2000) + " [truncated]" : notes : null;
}
async function getSampleDetail(db, id, offset, limit) {
  validateDetailPage(id, offset, limit);
  const row = await db.sample.findUnique({
    where: { id },
    select: { id: true, name: true, updatedAt: true, iterations: {
      orderBy: [{ version: "desc" }, { id: "desc" }], skip: offset, take: limit + 1,
      select: { id: true, version: true, name: true, fabricType: true, sampleSize: true, buttonType: true, factoryCost: true, status: true, notes: true, updatedAt: true }
    }}
  });
  if (!row) return null;
  const { iterations, ...sample } = row;
  return { sample, iterations: iterations.slice(0, limit).map(r => ({ ...r, notes: boundedNotes(r.notes) })), next_offset: iterations.length > limit ? offset + limit : null };
}
async function getVisionBoardDetail(db, id, version, offset, limit) {
  validateDetailPage(id, offset, limit);
  if (version !== 1 && version !== 2) throw new Error("Invalid vision board version");
  const common = { id: true, name: true, sortOrder: true, notes: true, updatedAt: true };
  const row = version === 1
    ? await db.visionBoard.findUnique({ where: { id }, select: { id: true, name: true, updatedAt: true, items: {
        orderBy: [{ sortOrder: "asc" }, { id: "asc" }], skip: offset, take: limit + 1, select: common
      }}})
    : await db.visionBoardV2.findUnique({ where: { id }, select: { id: true, name: true, updatedAt: true, items: {
        orderBy: [{ sortOrder: "asc" }, { id: "asc" }], skip: offset, take: limit + 1, select: { ...common, status: true }
      }}});
  if (!row) return null;
  const { items, ...board } = row;
  return { version, board, items: items.slice(0, limit).map(r => ({ ...r, notes: boundedNotes(r.notes) })), next_offset: items.length > limit ? offset + limit : null };
}
export { getSampleDetail, getVisionBoardDetail };
