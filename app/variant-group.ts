/**
 * Length option support ("Regular" / "Tall" etc.) — pure helpers, no DB import.
 *
 * The portal was built on "one Shopify product = one restock row, one column per
 * size". When a product gets a second option such as Length, every variant title
 * becomes "M / Tall", so size matching by title breaks and Regular and Tall stock
 * get mixed up.
 *
 * The approach: split such a product into VIRTUAL PRODUCTS at the Shopify
 * boundary.
 *   - The default length (the option's FIRST value, normally "Regular") keeps the
 *     real Shopify product id, so every existing order/row keeps working as is.
 *   - Every other length gets its own row id: `<real product gid>#length=Tall`,
 *     title "<product title> - Tall", and only that length's variants.
 * Size columns stay exactly the same (XS..3XL) for every row.
 *
 * Every place that looks up a Shopify product by a row's productId must first
 * call parseVirtualProductId() and then filter variants with variantInGroup().
 */

export type SelectedOption = { name?: string | null; value?: string | null };

/** Option names treated as the size axis. */
const SIZE_OPTION_NAMES = new Set(["size"]);
/** Option names treated as a row-splitting group axis. */
const GROUP_OPTION_NAMES = new Set(["length", "leg length", "fit length", "inseam"]);

const VIRTUAL_MARK = "#length=";

export function isGroupOptionName(name: string | null | undefined): boolean {
  return GROUP_OPTION_NAMES.has(String(name ?? "").trim().toLowerCase());
}

/** The size value of a variant, or null if it has no Size option. */
export function sizeFromOptions(options: SelectedOption[] | null | undefined): string | null {
  const opt = (options ?? []).find((o) => SIZE_OPTION_NAMES.has(String(o?.name ?? "").trim().toLowerCase()));
  const v = String(opt?.value ?? "").trim();
  return v || null;
}

/** The length value of a variant ("Tall"), or null if the product has no Length option. */
export function groupFromOptions(options: SelectedOption[] | null | undefined): string | null {
  const opt = (options ?? []).find((o) => isGroupOptionName(o?.name));
  const v = String(opt?.value ?? "").trim();
  return v || null;
}

/**
 * The default length of a product = the first length value in Shopify's option
 * order (pass product.options). Null when the product has no Length option.
 */
export function defaultGroup(productOptions: Array<{ name?: string | null; values?: string[] | null; optionValues?: Array<{ name?: string | null }> | null }> | null | undefined): string | null {
  const opt = (productOptions ?? []).find((o) => isGroupOptionName(o?.name));
  if (!opt) return null;
  const first = opt.values?.[0] ?? opt.optionValues?.[0]?.name ?? null;
  const v = String(first ?? "").trim();
  return v || null;
}

/** Row id for a product + length. The default length uses the real product id. */
export function virtualProductId(realProductId: string, group: string | null, defaultGroupValue: string | null): string {
  if (!group || (defaultGroupValue && sameGroup(group, defaultGroupValue))) return realProductId;
  return `${realProductId}${VIRTUAL_MARK}${encodeURIComponent(group)}`;
}

/** Row title for a product + length ("Remi Pants Black - Tall"). */
export function virtualProductTitle(realTitle: string, group: string | null, defaultGroupValue: string | null): string {
  if (!group || (defaultGroupValue && sameGroup(group, defaultGroupValue))) return realTitle;
  return `${realTitle} - ${group}`;
}

/**
 * Split a row id back into the real Shopify product id and the length.
 * group === null means "the default length" (or a product with no Length option).
 */
export function parseVirtualProductId(id: string): { realId: string; group: string | null } {
  const s = String(id ?? "");
  const i = s.indexOf(VIRTUAL_MARK);
  if (i < 0) return { realId: s, group: null };
  return { realId: s.slice(0, i), group: decodeURIComponent(s.slice(i + VIRTUAL_MARK.length)) || null };
}

export function isVirtualProductId(id: string): boolean {
  return String(id ?? "").includes(VIRTUAL_MARK);
}

/** The real Shopify product id behind a row id (unchanged for normal ids). */
export function realProductId(id: string): string {
  return parseVirtualProductId(id).realId;
}

/** Real Shopify product gid for any row id / numeric id; "" if none. */
export function realProductGid(id: string): string {
  const real = realProductId(String(id ?? "").trim());
  if (real.startsWith("gid://shopify/Product/")) return real;
  const n = real.replace(/\D/g, "");
  return n ? `gid://shopify/Product/${n}` : "";
}

/**
 * Key used for maps that are keyed by NUMERIC product id (sales, stock, ship
 * detail). Normal rows: "123". Length rows: "123#length=tall". Never collides
 * with the Regular row.
 */
export function rowNumericKey(id: string): string {
  const { realId, group } = parseVirtualProductId(String(id ?? ""));
  const n = realId.replace(/\D/g, "");
  if (!n) return "";
  return group ? `${n}${VIRTUAL_MARK}${group.trim().toLowerCase()}` : n;
}

/**
 * Filter a product's variant nodes to one row and relabel them to the plain
 * size ("M") so the rest of the portal keeps working on size-only titles.
 *
 * - Product with no Length option: nodes returned unchanged (today's behaviour).
 * - Product with a Length option: only the row's length, title = Size value.
 * - Length row id but the product no longer has that length: [] (never push
 *   stock into the wrong length).
 */
export function rowVariantNodes<V extends { title?: string | null; selectedOptions?: SelectedOption[] | null }>(
  rowId: string,
  productOptions: Parameters<typeof defaultGroup>[0],
  nodes: V[],
): V[] {
  const { group } = parseVirtualProductId(String(rowId ?? ""));
  const hasGroup = nodes.some((n) => groupFromOptions(n.selectedOptions) != null);
  if (!hasGroup) return group ? [] : nodes;
  const def = defaultGroup(productOptions) ?? groupFromOptions(nodes[0]?.selectedOptions);
  return nodes
    .filter((n) => variantInGroup(n.selectedOptions, group, def))
    .map((n) => ({ ...n, title: sizeFromOptions(n.selectedOptions) ?? n.title }));
}

/**
 * Sales rows come back as (product_id, product_variant_title). For a product
 * with a Length option the variant title is "M / Tall". Return the row key
 * (rowNumericKey form) and plain size for one sales row.
 * `groups` maps numeric product id → { def, values } for products that have a
 * Length option; others pass through unchanged.
 */
export function salesRowKey(
  numericProductId: string,
  variantTitle: string,
  groups: Map<string, { def: string | null; values: string[] }>,
): { key: string; size: string } {
  const g = groups.get(numericProductId);
  const title = String(variantTitle ?? "").trim();
  if (!g) return { key: numericProductId, size: title };
  const parts = title.split(" / ").map((p) => p.trim());
  const lengthPart = parts.find((p) => g.values.some((v) => v.toLowerCase() === p.toLowerCase())) ?? null;
  const size = parts.filter((p) => p !== lengthPart).join(" / ") || title;
  const isDefault = !lengthPart || (g.def != null && lengthPart.toLowerCase() === g.def.toLowerCase());
  return { key: isDefault ? numericProductId : `${numericProductId}${VIRTUAL_MARK}${lengthPart!.toLowerCase()}`, size };
}

/** Length option info for a product (null when it has none). */
export function productGroupInfo(productOptions: Array<{ name?: string | null; values?: string[] | null; optionValues?: Array<{ name?: string | null }> | null }> | null | undefined): { def: string | null; values: string[] } | null {
  const opt = (productOptions ?? []).find((o) => isGroupOptionName(o?.name));
  if (!opt) return null;
  const values = (opt.values ?? (opt.optionValues ?? []).map((v) => String(v?.name ?? ""))).map((v) => String(v).trim()).filter(Boolean);
  return { def: values[0] ?? null, values };
}

function sameGroup(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase();
}

/**
 * Does this variant belong to the row? `group` comes from parseVirtualProductId
 * (null = default length). Products without a Length option always match.
 */
export function variantInGroup(
  variantOptions: SelectedOption[] | null | undefined,
  group: string | null,
  defaultGroupValue: string | null,
): boolean {
  const g = groupFromOptions(variantOptions);
  if (!g) return true; // product has no Length option
  const want = group ?? defaultGroupValue;
  if (!want) return true;
  return sameGroup(g, want);
}

/**
 * Split one Shopify product's variants into rows. Returns one entry per length
 * (just one entry for products with no Length option), each with only its own
 * variants. Size labels are taken from the Size option.
 */
export function splitProductIntoRows<V extends { selectedOptions?: SelectedOption[] | null }>(
  product: { id: string; title: string; options?: Parameters<typeof defaultGroup>[0] },
  variants: V[],
): Array<{ id: string; title: string; group: string | null; variants: V[] }> {
  const def = defaultGroup(product.options);
  const hasGroup = variants.some((v) => groupFromOptions(v.selectedOptions) != null);
  if (!hasGroup) return [{ id: product.id, title: product.title, group: null, variants }];
  const order: string[] = [];
  const byGroup = new Map<string, V[]>();
  for (const v of variants) {
    const g = groupFromOptions(v.selectedOptions) ?? def ?? "";
    const key = g.toLowerCase();
    if (!byGroup.has(key)) { byGroup.set(key, []); order.push(g); }
    byGroup.get(key)!.push(v);
  }
  return order.map((g) => {
    const isDefault = !g || (def != null && sameGroup(g, def));
    return {
      id: virtualProductId(product.id, isDefault ? null : g, def),
      title: virtualProductTitle(product.title, isDefault ? null : g, def),
      group: isDefault ? null : g,
      variants: byGroup.get(g.toLowerCase()) ?? [],
    };
  });
}
