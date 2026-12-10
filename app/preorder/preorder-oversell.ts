// Pure "which lines are really pre-orders?" rule — no DB/Shopify imports so it is
// unit-testable.
//
// THE RULE (FIFO, same as the warehouse): physical stock goes to the OLDEST
// unfulfilled orders first. A variant's signed "available" (on_hand − committed)
// going negative by D means the NEWEST D unfulfilled units were sold beyond the
// physical stock — those, and only those, are pre-orders. Everything older is a
// normal in-stock sale and must ship now.
//
// The old rule ("variant is at available ≤ 0 right now → every unfulfilled order
// for it is a pre-order") wrongly captured the in-stock sales that themselves
// used up the stock: e.g. on_hand 5, five customers buy the last 5 → available 0
// → all five were held as pre-orders while their pieces sat on the shelf.
export type OversellLine = { key: string; createdMs: number; qty: number; alreadyPreorder: boolean };

/** Returns the keys of the lines (not already pre-orders) that fall inside the
 *  newest `deficit` units. A line only partly inside the deficit counts as a
 *  pre-order (we can't ship half a line). */
export function pickOversoldLines(lines: OversellLine[], deficit: number): string[] {
  let remaining = Math.max(0, Math.floor(deficit));
  if (remaining <= 0) return [];
  const newestFirst = [...lines].sort((a, b) => b.createdMs - a.createdMs || b.key.localeCompare(a.key));
  const out: string[] = [];
  for (const line of newestFirst) {
    if (remaining <= 0) break;
    const qty = Math.max(0, Math.floor(line.qty));
    if (!qty) continue;
    if (!line.alreadyPreorder) out.push(line.key);
    remaining -= qty;
  }
  return out;
}

/** Physical units free for waiting (held) pre-orders of one variant:
 *  on_hand − committed + held. committed already includes the held units, so
 *  adding them back gives the shelf units nobody else is shipping against. */
export function spareForHeldPreorders(onHand: number, committed: number, heldUnits: number): number {
  return Math.max(0, Math.floor(onHand) - Math.floor(committed) + Math.floor(heldUnits));
}

/** Units released to the warehouse beyond the physical stock (0 if fine):
 *  committed − held is what the warehouse is trying to ship; if that exceeds
 *  on_hand, the excess must go back on hold. */
export function overReleasedUnits(onHand: number, committed: number, heldUnits: number): number {
  return Math.max(0, Math.floor(committed) - Math.floor(heldUnits) - Math.floor(onHand));
}
