/** Shared, read-only input policy for both costing entry points. Dates are UTC calendar days. */
/** @param {unknown} from @param {unknown} to @returns {string|null} */
export function costingRangeError(from,to) {
  const valid = (value) => {
    if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value) || value.startsWith("0000-")) return false;
    const date = new Date(`${value}T00:00:00Z`);
    return Number.isFinite(date.getTime()) && date.toISOString().slice(0,10) === value;
  };
  if (!valid(from) || !valid(to)) return "from and to must be real calendar dates in YYYY-MM-DD format";
  if (from > to) return "from must be on or before to";
  const days = (Date.parse(`${to}T00:00:00Z`) - Date.parse(`${from}T00:00:00Z`)) / 86400000 + 1;
  if (days > 366) return "Costing reports are limited to 366 inclusive days; request shorter periods";
  return null;
}
