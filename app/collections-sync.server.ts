import prisma from "./db.server";
import { parseVirtualProductId, rowVariantNodes } from "./variant-group";
import { withCollectionLock } from "./collection-lock.server";
import { withRowRrp } from "./collection-rrp";
import { createKeyedQueue } from "./keyed-queue";

// Shopify → Collections one-way sync. When a product is saved in Shopify
// (products/update webhook), its linked collection rows pull the latest from
// Shopify:
//  • LOCKED rows ("Shopify is the source of truth") get the FULL pull (incl.
//    price + images), as before.
//  • UNLOCKED rows mirror the same fields too (name, price, SKU/barcode,
//    description, SEO, tags, colour, category, images, status…) so a save in
//    Shopify always shows up in the portal — except a field the user has edited
//    in the portal but not yet pushed (tracked in __shopifyEditedFields).
//    Size quantities are never touched (portal-only).
// The RRP follows Shopify's price except while the product is on sale there —
// see collection-rrp.ts.

const API_VERSION = "2025-10";
const numeric = (s: unknown) => String(s ?? "").replace(/\D/g, "");
const rowProductNumber = (row: Record<string, unknown> | null | undefined) => numeric(parseVirtualProductId(String(row?.[K_PRODUCT_ID] ?? "")).realId);

// Reserved row keys (kept in sync with portal._index.tsx COL_ROW_* constants).
const K_PRODUCT_ID = "__shopifyProductId";
const K_LOCKED = "__shopifyLocked";
const K_CATEGORY = "__categoryMetafields";
const K_EDITED = "__shopifyEditedFields";
const K_STATUS = "__shopifyStatus";
// Shopify Search & Discovery "complementary products" metafield.
const COMPL_NS = "shopify--discovery--product_recommendation";
const COMPL_KEY = "complementary_products";


async function gql(shop: string, token: string, query: string, variables: Record<string, unknown>) {
  const res = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
    body: JSON.stringify({ query, variables }),
    signal: AbortSignal.timeout(10_000),
  });
  if (!res.ok) throw new Error(`Shopify HTTP ${res.status}`);
  return res.json() as Promise<any>;
}

// Same shape as portal's buildCategoryMetafieldBlob: category metafields live in
// the reserved `shopify` namespace (filtering the query by it returns nothing, so
// we fetch unfiltered and filter here).
function buildCategoryBlob(product: any): { categoryId: string; categoryName: string; metafields: any[] } | null {
  const categoryId = String(product?.category?.id ?? "");
  const nodes: any[] = product?.metafields?.nodes ?? [];
  const metafields = nodes
    .filter((m) => String(m?.namespace ?? "") === "shopify" && String(m?.value ?? "").trim())
    .map((m) => {
      const refs = [...(m.references?.nodes ?? []), ...(m.reference ? [m.reference] : [])].filter(Boolean);
      return {
        key: String(m.key ?? ""),
        type: String(m.type ?? ""),
        value: String(m.value ?? ""),
        names: refs.map((r: any) => String(r?.displayName ?? "")).filter(Boolean),
        refType: (refs.find((r: any) => r?.type)?.type as string | undefined) ?? null,
        label: String(m?.definition?.name ?? "") || undefined,
      };
    })
    .filter((m) => m.key && m.type && m.value);
  if (!categoryId && !metafields.length) return null;
  return { categoryId, categoryName: String(product?.category?.fullName ?? ""), metafields };
}

// Fetch a product's current syncable fields from Shopify as a row-patch map:
// description, productType, vendor, seoTitle/Description, compareAtPrice, hsCode,
// countryOfOrigin, tags, modelPicture (image URLs) and __categoryMetafields.
// Returns null if the product can't be read / doesn't exist. Shared by the
// products/update webhook sync AND the "Match Shopify & lock" reconciliation.
// Pass the row's own product id: a Length row ("…#length=Tall") gets only its
// own variants' SKU/barcode and its own name ("X - Tall"); the Regular row gets
// only the Regular variants (Koku 17 Dec 2026 — the Regular row was showing the
// Tall SKUs too). A bare numeric id behaves as before for products without Length.
export async function pullShopifyProductFields(shop: string, accessToken: string, productIdNumeric: string): Promise<Record<string, string> | null> {
  const rowId = String(productIdNumeric ?? "");
  const group = parseVirtualProductId(rowId).group;
  const num = numeric(parseVirtualProductId(rowId).realId);
  if (!num) return null;
  const json = await gql(shop, accessToken, `
    query CollectionsSyncPull($id: ID!) {
      product(id: $id) {
        id status title descriptionHtml productType vendor tags templateSuffix
        seo { title description }
        category { id fullName }
        media(first: 25) { nodes { ... on MediaImage { id alt image { url } } } }
        metafields(first: 250) {
          nodes {
            namespace key type value
            definition { name }
            references(first: 40) { nodes { __typename ... on Metaobject { id displayName type } ... on Product { id title } } }
            reference { __typename ... on Metaobject { id displayName type } }
          }
        }
        options { name optionValues { name } }
        variants(first: 100) { nodes { title price compareAtPrice sku barcode selectedOptions { name value } inventoryItem { harmonizedSystemCode countryCodeOfOrigin } } }
      }
    }
  `, { id: `gid://shopify/Product/${num}` }).catch(() => null);
  const product = json?.data?.product;
  if (!product?.id) return null;

  // Only this row's length (all variants for products with no Length option).
  const rowNodes: any[] = rowVariantNodes(group ? rowId : `gid://shopify/Product/${num}`, product.options, product.variants?.nodes ?? []);
  const v0 = rowNodes[0] ?? product.variants?.nodes?.[0] ?? {};
  const shopTags = Array.isArray(product.tags) ? product.tags.map((t: unknown) => String(t).trim()).filter(Boolean) : [];
  const pulled: Record<string, string> = {
    description: String(product.descriptionHtml ?? ""),
    productType: String(product.productType ?? ""),
    vendor: String(product.vendor ?? ""),
    seoTitle: String(product.seo?.title ?? ""),
    seoDescription: String(product.seo?.description ?? ""),
    compareAtPrice: v0.compareAtPrice ? String(v0.compareAtPrice) : "",
    hsCode: String(v0.inventoryItem?.harmonizedSystemCode ?? ""),
    countryOfOrigin: String(v0.inventoryItem?.countryCodeOfOrigin ?? ""),
  };
  // Keep the row's status chip in step with Shopify (ACTIVE/DRAFT/ARCHIVED), so a
  // product activated in Shopify shows as linked+active here and a later push
  // never reverts it. Reserved row key, not a user field.
  if (product.status) pulled[K_STATUS] = String(product.status);
  // Name / price / SKU / barcode — so an UNLOCK (and a locked row's webhook sync)
  // brings the portal fully up to date with Shopify before any portal push.
  // Only set when Shopify actually has a value, so an odd/partial read never
  // blanks a portal cell. SKU + barcode are one line per variant, in Shopify's
  // variant order (same multi-line format the portal's SKU/Barcode cells use).
  const vNodes: Array<{ price?: string; sku?: string | null; barcode?: string | null }> = rowNodes;
  const title = String(product.title ?? "").trim();
  if (title) pulled.name = group ? `${title} - ${group}` : title;
  // Theme template ("" = Default product).
  if (product.templateSuffix !== undefined) pulled.templateSuffix = String(product.templateSuffix ?? "");
  if (v0.price != null && String(v0.price).trim() !== "") pulled.price = String(Number(v0.price));
  const skuLines = vNodes.map((v) => String(v?.sku ?? "").trim()).filter(Boolean);
  if (skuLines.length) pulled.sku = skuLines.join("\n");
  const barcodeLines = vNodes.map((v) => String(v?.barcode ?? "").trim()).filter(Boolean);
  if (barcodeLines.length) pulled.barcode = barcodeLines.join("\n");
  // Complementary products (Search & Discovery metafield) → [{id,title}] JSON.
  {
    const mf = (product.metafields?.nodes ?? []).find((m: any) => String(m?.namespace ?? "") === COMPL_NS && String(m?.key ?? "") === COMPL_KEY);
    const refs: Array<{ id: string; title: string }> = (mf?.references?.nodes ?? [])
      .filter((r: any) => r?.__typename === "Product" && r?.id)
      .map((r: any) => ({ id: String(r.id), title: String(r.title ?? "") }));
    pulled.complementaryProducts = refs.length ? JSON.stringify(refs) : "";
    // 2+ complementary products in Shopify = the checklist item is done.
    if (refs.length >= 2) pulled.complProducts = "1";
  }
  // colour / categories custom metafields (list types come back as JSON arrays).
  for (const key of ["colour", "categories"]) {
    const mf = (product.metafields?.nodes ?? []).find((m: any) => String(m?.namespace ?? "") === "custom" && String(m?.key ?? "") === key);
    const raw = String(mf?.value ?? "").trim();
    if (!raw) continue;
    let val = raw;
    if (String(mf?.type ?? "").startsWith("list.")) {
      try { const arr = JSON.parse(raw); if (Array.isArray(arr)) val = arr.map((x) => String(x).trim()).filter(Boolean).join(", "); } catch { /* keep raw */ }
    }
    if (val) pulled[key] = val;
  }
  // Tags: mirror Shopify's, but never remove the pre-order system tags.
  {
    const kept = shopTags.filter((t: string) => { const s = t.toLowerCase(); return s !== "pre-order" && !s.startsWith("pre-order: ") && !s.startsWith("pre-order ships "); });
    if (product.tags !== undefined) pulled.tags = kept.join(", ");
  }
  // Images → Model Picture: [{thumb: CDN url, alt, src: "shopify-media:<id>"}]
  // — the alt text shows in the portal, and `src` lets an alt-only edit update
  // the existing Shopify media instead of re-uploading. Only when Shopify has
  // images, so an empty/partial fetch never wipes the row.
  const images = (product.media?.nodes ?? [])
    .map((n: { id?: string; alt?: string | null; image?: { url?: string } }) => ({ thumb: String(n?.image?.url ?? ""), alt: String(n?.alt ?? "").trim(), id: String(n?.id ?? "") }))
    .filter((x: { thumb: string }) => !!x.thumb);
  if (images.length) pulled.modelPicture = JSON.stringify(images.map((x: { thumb: string; alt: string; id: string }) => ({ thumb: x.thumb, ...(x.alt ? { alt: x.alt } : {}), ...(x.id ? { src: `shopify-media:${x.id}` } : {}) })));
  const catBlob = buildCategoryBlob(product);
  if (catBlob) pulled[K_CATEGORY] = JSON.stringify(catBlob);
  // Publishing (sales channels + scheduled date). Separate query because it
  // needs the read_publications permission — if that's missing it simply
  // fails and the rest of the pull still works.
  try {
    const pj = await gql(shop, accessToken, `
      query CollectionsSyncPubs($id: ID!) {
        product(id: $id) { resourcePublicationsV2(first: 30, onlyPublished: false) { nodes { isPublished publishDate publication { id } } } }
      }
    `, { id: `gid://shopify/Product/${num}` });
    const nodes: Array<{ isPublished?: boolean; publishDate?: string | null; publication?: { id?: string } }> | undefined = pj?.data?.product?.resourcePublicationsV2?.nodes;
    if (Array.isArray(nodes)) {
      const now = Date.now();
      const on = nodes.filter((n) => n?.publication?.id && (n.isPublished || (n.publishDate && Date.parse(n.publishDate) > now)));
      pulled.publishChannels = JSON.stringify(on.map((n) => String(n.publication!.id)));
      const future = on.map((n) => n.publishDate ? Date.parse(n.publishDate) : 0).filter((t) => t > now).sort((a, b) => a - b)[0];
      pulled.publishAt = future ? new Date(future).toISOString() : "";
    }
  } catch { /* no permission yet — leave publishing untouched */ }
  // A Length row ("…#length=Tall") shares the product with the Regular row:
  // only its own codes / name / price / status come over — never the product's
  // pictures, description, tags or SEO (those belong to the row itself).
  if (group) {
    const keep = new Set(["name", "sku", "barcode", "price", "compareAtPrice", K_STATUS]);
    for (const k of Object.keys(pulled)) if (!keep.has(k)) delete pulled[k];
  }
  return pulled;
}

export async function syncCollectionRowsForProduct(shop: string, productId: unknown): Promise<{ updated: number }> {
  const num = numeric(productId);
  if (!num || !shop) return { updated: 0 };

  // 1) Cheap first: is this product linked to ANY collection row (locked or
  //    unlocked)? If not, return without touching Shopify (products/update fires
  //    often). The text match runs inside Postgres, so the (large) rows of every
  //    other sheet are never loaded.
  const candidates = await prisma.$queryRaw<Array<{ id: number }>>`
    SELECT "id" FROM "Collection" WHERE "rows"::text LIKE ${`%${num}%`}`;
  if (!candidates.length) return { updated: 0 };
  const collections = await prisma.collection.findMany({ where: { id: { in: candidates.map((c) => c.id) } }, select: { id: true, rows: true } });
  const matched = collections.filter((c) =>
    (Array.isArray(c.rows) ? (c.rows as Array<Record<string, unknown>>) : []).some(
      (r) => rowProductNumber(r) === num,
    ),
  );
  if (!matched.length) return { updated: 0 };

  const session = await prisma.session.findFirst({ where: { shop, accessToken: { not: "" } }, orderBy: { isOnline: "asc" }, select: { accessToken: true } });
  if (!session?.accessToken) return { updated: 0 };

  // 2) Pull the current fields per row id (Regular row and "#length=Tall" row
  //    get their own variants).
  const pulledById = new Map<string, Record<string, string> | null>();
  for (const c of matched) for (const r of (Array.isArray(c.rows) ? (c.rows as Array<Record<string, unknown>>) : [])) {
    if (rowProductNumber(r) !== num) continue;
    const rid = String(r?.[K_PRODUCT_ID] ?? "").trim();
    if (!pulledById.has(rid)) pulledById.set(rid, await pullShopifyProductFields(shop, session.accessToken, rid).catch(() => null));
  }

  // Shopify unreachable / throttled → throw, so the queue tries again.
  if ([...pulledById.values()].every((v) => v === null)) throw new Error(`could not read product ${num} from Shopify`);

  // 3) Update the linked rows in each matched collection. The rows are re-read
  //    inside the collection lock, so a portal save made meanwhile is kept.
  let updated = 0;
  for (const { id: collectionId } of matched) await withCollectionLock(collectionId, async () => {
    const c = await prisma.collection.findUnique({ where: { id: collectionId }, select: { rows: true } });
    if (!c) return;
    const rows = Array.isArray(c.rows) ? (c.rows as Array<Record<string, unknown>>) : [];
    let changed = false;
    const next = rows.map((row) => {
      if (rowProductNumber(row) !== num) return row;
      const fromShopify = pulledById.get(String(row?.[K_PRODUCT_ID] ?? "").trim());
      if (!fromShopify) return row;
      const pulled = withRowRrp(row, fromShopify);
      const locked = String(row?.[K_LOCKED] ?? "") === "1";
      // Fields the user has edited in the portal but not yet pushed — never
      // clobber these from Shopify.
      const edited = new Set(String(row?.[K_EDITED] ?? "").split(",").map((s) => s.trim()).filter(Boolean));

      if (locked) {
        changed = true; updated += 1;
        // Don't overwrite the row's pictures if the user has a pending picture
        // edit (images are portal-curated and editable even when locked).
        if (edited.has("modelPicture")) {
          const { modelPicture: _skip, ...rest } = pulled;
          void _skip;
          return { ...row, ...rest };
        }
        return { ...row, ...pulled };
      }

      // Unlocked: mirror EVERYTHING from Shopify (so the portal is always up to
      // date after a save in Shopify), except fields the user has edited in the
      // portal and not yet pushed. Only apply values that actually differ (so a
      // Shopify save doesn't needlessly bump every linked collection's updatedAt).
      const apply: Record<string, string> = {};
      for (const [k, v] of Object.entries(pulled)) {
        if (edited.has(k)) continue;
        if (String(row?.[k] ?? "") !== v) apply[k] = v;
      }
      if (!Object.keys(apply).length) return row;
      changed = true; updated += 1;
      return { ...row, ...apply };
    });
    if (changed) await prisma.collection.update({ where: { id: collectionId }, data: { rows: next as unknown as object, updatedAt: new Date() } });
  });
  return { updated };
}

// products/update webhooks go through this queue one at a time. A sitewide sale
// saves ~1,000 products at once; running every sync in parallel used up all the
// database connections and most updates were lost (29 Dec 2026).
const syncQueue = createKeyedQueue(async (key) => {
  const [shop, productId] = key.split("|");
  const r = await syncCollectionRowsForProduct(shop, productId);
  if (r.updated) console.log(`[collections sync] ${shop}: updated ${r.updated} row(s) for product ${productId}`);
}, {
  onGiveUp: (key, error) => console.error(`[collections sync] gave up on ${key}:`, error instanceof Error ? error.message : error),
});
export function queueCollectionSync(shop: string, productId: unknown): void {
  const num = numeric(productId);
  if (shop && num) syncQueue.add(`${shop}|${num}`);
}
