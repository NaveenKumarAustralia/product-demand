# Length option (Regular / Tall)

Goal (Koku, Dec 2026): a Shopify product can have Size **and** Length options
(e.g. Remi Pants Black with Regular + Tall). In the portal each length is its
**own row** (Existing Products Restock, packing lists, FO, reorder planner); the
size columns stay the same (XS … 3XL). No separate Tall product in Shopify.

## Do not add a Length option to a live product before this branch is live

The old code matches variants by title = size. With a Length option titles
become `M / Regular`, so loading stock, barcodes and SKUs break for the Regular
row too, and Regular/Tall stock get mixed.

## Design: virtual products at the Shopify boundary (`app/variant-group.ts`)

- The default length (first value, normally "Regular") keeps the **real product
  id** → every existing order / packing line keeps working, no data migration.
- Other lengths get row id `<product gid>#length=Tall`, title `<title> - Tall`.
- Anything that stores or groups by `productId` (orders, packing lines,
  destinations, cut records, MCP) needs no schema change.
- Every Shopify read by row id goes to the real product and keeps only that
  length's variants, relabelled to the plain size (`rowVariantNodes`).
- Product lists (search, reorder snapshot) expand one product into one row per
  length (`splitProductIntoRows`).
- Sales are split by the variant's length (`salesRowKey`); maps keyed by numeric
  product id use `rowNumericKey` (`123` vs `123#length=tall`).

## What changed

product-demand (branch `length-option-rows`):
- `portal._index.tsx`: central fetchers (`getShopifyProductVariants`,
  `getShopifyInventoryVariants`, `getShopifyProductForLoad`,
  `getShopifyVariantCodes`, `getShopifyProductTitleImage`) → packing-list load
  to Shopify, JJ load, FO quantity edits, order creation, row refresh, reorder
  plan; SKU/barcode backfill; product search (restock + packing); reorder
  all-products snapshot, product-level and per-size sales, selling days;
  restock status / shipment detail keys; admin links; USA page and restock
  image/type lookups use the real product.
- Auto-close of in-shipment restock orders on load: unchanged logic, works
  because order and packing line carry the same row id.
- `api.product-inventory`, `api.product-variant-codes`, `api.packing-unload`,
  `api.packing-search`, `api.reorder-country-sales`, `api.packing-restock-audit`.
- `api.place-order` (Shopify admin order block): a Size + Length product is
  split into one order per length; adding to an existing order only accepts that
  order's length.
- Unchanged on purpose: Collections pages (rows link the real product), preorder
  (works per variant id), product status history.

inventory-load-existing-restock (branch `length-option-rows`): CSV row
`X - Tall` loads into the Tall variants of product `X`; `X` loads into the
default length. Exact title matches are preferred.

## Test plan (draft product first)
1. Draft product with Size XS–3XL and Length Regular/Tall, SKUs + barcodes.
2. Restock search shows two results: `X` and `X - Tall`; create an order for each.
3. Rows show correct per-length Shopify stock, SKU and barcode.
4. Put both on a packing list, load to Shopify: stock lands on the right length,
   both restock orders close.
5. Reorder planner: two rows, sales split.
6. Shopify admin order block on the product: one order per length.
7. Inventory upload CSV with `X` and `X - Tall` rows.

## Merging a temporary Tall product later
Orders / packing lines made against a temporary "X - Tall" product keep that
product's id. After moving Tall into `X` as a Length option, relink those rows to
`X - Tall` (search) before loading stock.
