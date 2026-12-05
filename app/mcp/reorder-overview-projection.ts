/**
 * Connector-only projection. The browser deliberately supplies zero for size
 * sales until expansion, so its raw overview must not be treated as size sales.
 * Keep aggregate quantities across departments; disclose order metadata only
 * for currently granted departments.
 */
type OverviewProduct = {
  sizes: Array<{ size: string; stock: number; unitsSold: number }>;
  totalSold: number;
  weeksCover: number | null;
  onOrder: { entries: Array<{ orderId: number; supplier: string | null }>; bySize: Record<string, number> };
};
export function projectMcpReorderOverview<P extends OverviewProduct, T extends { salesAvailable: boolean }>(
  result: T & { products: P[] }, grants: { restock: boolean; jjRestock: boolean },
) {
  return {
    ...result,
    sizeSalesStatus: "unloaded" as const,
    aggregateSalesStatus: result.salesAvailable ? "reported_not_reconciled" : "unavailable",
    stockCompleteness: "unverified" as const,
    onOrderQuantityBasis: "ordered_not_remaining" as const,
    recommendationRequiresProductView: true,
    products: result.products.map(product => {
      const entries = product.onOrder.entries.filter(entry =>
        typeof entry.supplier === "string" &&
        (entry.supplier.trim().toLowerCase() === "jj" ? grants.jjRestock : grants.restock),
      );
      return {
        ...product,
        totalSold: result.salesAvailable ? product.totalSold : null,
        weeksCover: result.salesAvailable ? product.weeksCover : null,
        sizes: product.sizes.map(size => ({ ...size, unitsSold: null })),
        onOrder: {
          ...product.onOrder,
          entries,
          detailScope: entries.length === product.onOrder.entries.length ? "complete" : "restricted",
        },
      };
    }),
  };
}
