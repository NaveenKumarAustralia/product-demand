import { test } from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { loadCollectionWorkbook, getCollectionWorkbookImage } from "./collection-xlsx-media.ts";

test("XLSX upload round trip resolves different embedded images and repeated anchors by media ID", async () => {
  const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=", "base64");
  const gif = Buffer.from("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7", "base64");
  const original = new ExcelJS.Workbook();
  const sheet = original.addWorksheet("Synthetic images");
  sheet.addRow(["Name", "Model picture", "Fabric"]);
  sheet.addRow(["Synthetic A"]);
  sheet.addRow(["Synthetic B"]);
  const first = original.addImage({ buffer: Uint8Array.from(png).buffer, extension: "png" });
  const second = original.addImage({ buffer: Uint8Array.from(gif).buffer, extension: "gif" });
  sheet.addImage(first, { tl: { col: 1, row: 1 }, ext: { width: 10, height: 10 } });
  sheet.addImage(second, { tl: { col: 2, row: 1 }, ext: { width: 10, height: 10 } });
  sheet.addImage(first, { tl: { col: 1, row: 2 }, ext: { width: 10, height: 10 } });
  const serialized = await original.xlsx.writeBuffer();
  // Mimic the real file upload's ArrayBuffer; writeBuffer returns a Node Buffer at runtime.
  const upload = Uint8Array.from(Buffer.from(serialized)).buffer;
  const loaded = new ExcelJS.Workbook();
  await loadCollectionWorkbook(loaded, upload);
  const images = loaded.worksheets[0].getImages();
  assert.equal(images.length, 3);
  const expected = new Map([["1:1", { bytes: png, extension: "png" }], ["1:2", { bytes: gif, extension: "gif" }], ["2:1", { bytes: png, extension: "png" }]]);
  for (const image of images) {
    const key = image.range.tl.nativeRow + ":" + image.range.tl.nativeCol;
    const fixture = expected.get(key);
    assert.ok(fixture, "unexpected image anchor " + key);
    const media = getCollectionWorkbookImage(loaded, image.imageId);
    assert.ok(media?.buffer, "image bytes missing at " + key);
    assert.equal(media.extension, fixture.extension);
    assert.deepEqual(Buffer.from(media.buffer), fixture.bytes);
    assert.equal(getCollectionWorkbookImage(loaded, String(image.imageId)), media);
    expected.delete(key);
  }
  assert.equal(expected.size, 0);
  for (const invalid of [null, "", " ", -1, 0.5, Infinity, 99999, "not-an-id"]) {
    assert.equal(getCollectionWorkbookImage(loaded, invalid), undefined);
  }
});
