import { test } from "node:test";
import assert from "node:assert/strict";
import {
  splitProductIntoRows,
  parseVirtualProductId,
  variantInGroup,
  virtualProductId,
  sizeFromOptions,
} from "./variant-group.ts";

const P = "gid://shopify/Product/123";
const opts = [{ name: "Size", values: ["XS", "S", "M"] }, { name: "Length", values: ["Regular", "Tall"] }];
const v = (size: string, length?: string) => ({
  title: length ? `${size} / ${length}` : size,
  selectedOptions: length ? [{ name: "Size", value: size }, { name: "Length", value: length }] : [{ name: "Size", value: size }],
});

test("product without Length stays one row with the real id", () => {
  const rows = splitProductIntoRows({ id: P, title: "Remi Pants Black" }, [v("S"), v("M")]);
  assert.equal(rows.length, 1);
  assert.equal(rows[0].id, P);
  assert.equal(rows[0].variants.length, 2);
});

test("Regular keeps real id, Tall gets its own row", () => {
  const rows = splitProductIntoRows({ id: P, title: "Remi Pants Black", options: opts }, [v("S", "Regular"), v("S", "Tall"), v("M", "Regular"), v("M", "Tall")]);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].id, P);
  assert.equal(rows[0].title, "Remi Pants Black");
  assert.deepEqual(rows[0].variants.map((x) => sizeFromOptions(x.selectedOptions)), ["S", "M"]);
  assert.equal(rows[1].id, `${P}#length=Tall`);
  assert.equal(rows[1].title, "Remi Pants Black - Tall");
  assert.equal(rows[1].variants.length, 2);
});

test("parse round-trips and filters variants", () => {
  const id = virtualProductId(P, "Tall", "Regular");
  assert.deepEqual(parseVirtualProductId(id), { realId: P, group: "Tall" });
  assert.deepEqual(parseVirtualProductId(P), { realId: P, group: null });
  assert.equal(variantInGroup(v("M", "Tall").selectedOptions, "Tall", "Regular"), true);
  assert.equal(variantInGroup(v("M", "Regular").selectedOptions, "Tall", "Regular"), false);
  assert.equal(variantInGroup(v("M", "Regular").selectedOptions, null, "Regular"), true);
  assert.equal(variantInGroup(v("M").selectedOptions, null, null), true);
});
