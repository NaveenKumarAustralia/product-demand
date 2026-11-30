import type { LoaderFunctionArgs } from "react-router";
import { authorizeAislingRequest } from "../api-auth.server";
import { readCostingReport } from "../mcp/portal-bridge.server";

// Costing feed for the Aisling Equation factory app (server-to-server only,
// AISLING_API_KEY). For shipments dated from..to it returns sales to Karma East
// and Aisling's variable cost per the packing list price formula, so Aisling
// Equation can work out real profit.
//
// GET ?from=YYYY-MM-DD&to=YYYY-MM-DD
export const loader = async ({ request }: LoaderFunctionArgs) => {
  const unauthorized = authorizeAislingRequest(request);
  if (unauthorized) return unauthorized;
  const url = new URL(request.url);
  const from = url.searchParams.get("from") ?? "";
  const to = url.searchParams.get("to") ?? "";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) {
    return Response.json({ error: "from and to must be YYYY-MM-DD" }, { status: 400 });
  }
  try {
    return Response.json(await readCostingReport(from, to));
  } catch (err) {
    console.error("aisling costing error:", err);
    return Response.json({ error: "Costing report failed" }, { status: 500 });
  }
};
