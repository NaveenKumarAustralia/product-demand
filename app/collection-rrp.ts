// Collections "Price (RRP)" vs Shopify's selling price.
//
// Every product save in Shopify is mirrored into the linked Collections rows.
// A sale (e.g. Launchpad) lowers Shopify's `price` and leaves `compareAtPrice`
// at full price, so mirroring `price` blindly turned the sale price into the RRP
// (Boxing Day 2026). Rules:
//  • Product NOT on sale in Shopify → RRP follows Shopify's price.
//  • Product on sale (price below compare-at) → the row's RRP is left alone. Only
//    an RRP that is empty, or below even the sale price, is filled from compare-at.
//  • The portal never sends Shopify a lower price than it already has.
// (No imports, so node --test can run it directly.)

const num = (v: unknown): number => {
  const n = Number(String(v ?? "").trim());
  return Number.isFinite(n) && n > 0 ? n : 0;
};

export function isOnSale(price: unknown, compareAt: unknown): boolean {
  const p = num(price);
  return p > 0 && num(compareAt) > p;
}

// The RRP a row should have, given Shopify's current price / compare-at.
// Returns null when the row's own RRP must stay as it is.
export function rrpFromShopify(rowPrice: unknown, price: unknown, compareAt: unknown): string | null {
  const p = num(price);
  if (!p) return null;
  if (!isOnSale(price, compareAt)) return String(p);
  return num(rowPrice) >= p ? null : String(num(compareAt));
}

// Values pulled from Shopify, made safe to spread over this row.
export function withRowRrp(row: Record<string, unknown> | null | undefined, pulled: Record<string, string>): Record<string, string> {
  if (pulled.price === undefined) return pulled;
  const { price, ...rest } = pulled;
  const rrp = rrpFromShopify(row?.price, price, pulled.compareAtPrice);
  return rrp === null ? rest : { ...rest, price: rrp };
}

// True when a portal price must NOT be pushed: it is lower than Shopify's price.
export function wouldLowerShopifyPrice(portalPrice: unknown, shopifyPrices: unknown[]): boolean {
  const p = num(portalPrice);
  return p > 0 && shopifyPrices.some((s) => num(s) > p);
}
