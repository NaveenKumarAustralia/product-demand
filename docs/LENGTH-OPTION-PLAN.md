# Length option (Regular / Tall) — plan

Goal (Koku, Dec 2026): a Shopify product can have Size **and** Length options
(e.g. Remi Pants Black with Regular + Tall). On the Existing Products Restock page,
Collections and FO, each length is its **own row**; size columns stay the same
(XS … 3XL). No separate Tall product in Shopify.

## Why it is needed before adding a Length option to any live product

Today the portal matches variants by title = size and dedupes by size. With a
Length option the titles become `M / Regular`, `M / Tall`, so:

- reorder stock (`portal._index.tsx` ~12720) keeps only the first `M` it sees —
  Regular and Tall stock get mixed;
- `matchingVariantForSize` compares the whole title to the size — nothing matches,
  so loading stock, barcodes and SKUs break **for the Regular row too**.

So: **do not add a Length option to a live product until this branch is live.**

## Design: virtual products at the Shopify boundary (`app/variant-group.ts`)

- Default length (first value, normally "Regular") keeps the **real product id** →
  all existing orders keep working, no data migration.
- Other lengths get row id `<product gid>#length=Tall`, title `<title> - Tall`.
- Everything that stores/keys on `productId` (orders, packing lists, cut records,
  destinations, MCP) needs no schema change.
- Every place that reads a Shopify product by a row id must call
  `parseVirtualProductId()` and filter variants with `variantInGroup()`;
  every place that lists products must expand them with `splitProductIntoRows()`.
- Sales by product must attribute each sold line item to its row by the
  variant's Length option.

Helpers + tests done: `app/variant-group.ts`, `app/variant-group.test.ts`.

## Touchpoints still to change

Product lists (expand with `splitProductIntoRows`):
- `portal._index.tsx` ~12690 reorder all products, ~12774/12795, ~14130, ~14373, ~15021
- `collections-sync.server.ts` 73/86/166
- `api.packing-search.tsx` 47, `app._index.tsx` 52

Product by id (parse id → real id, filter variants):
- `portal._index.tsx` 1651, 3062, 3537, 4292, 4746, 7678, 7819, 8150, 8299, 8638,
  12896, 13010/13031 (`matchingVariantForSize`), 13222/13255, 13294, 14533, 14725, 15175, 35771
- `api.product-inventory.tsx` 80, `api.product-variant-codes.tsx` 22,
  `api.packing-unload.tsx` 66, `api.product-status-history.tsx` 47,
  `api.collection-*` (media/category: use real id only)
- preorder: `preorder-inventory-policy.server.ts` 295, `preorder-fulfillment.server.ts` 148
- sales aggregation per product (Growth/Shopify orders) → per row
- MCP tools (`app/mcp`) — accept and return row ids
- Separate repo **inventory-load-existing-restock**: when loading stock, pick the
  variant by size **and** length.

## Rollout
1. Finish touchpoints on this branch, typecheck, tests.
2. Test with one draft product that has Size + Length.
3. Merge to main (Railway deploys), then add Length to the real product.
