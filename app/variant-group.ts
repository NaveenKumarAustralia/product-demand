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
