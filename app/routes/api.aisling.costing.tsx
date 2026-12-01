import type { LoaderFunctionArgs } from "react-router";
import { authorizeAislingRequest } from "../api-auth.server";
import { readCostingReport } from "../mcp/portal-bridge.server";
import { costingRangeError } from "../mcp/costing-range.js";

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
  const error = url.searchParams.getAll("from").length !== 1 || url.searchParams.getAll("to").length !== 1
    ? "Provide exactly one from and one to date" : costingRangeError(from, to);
  if (error) return Response.json({ error }, { status: 400, headers: { "Cache-Control": "no-store" } });
  try {
    return Response.json(await readCostingReport(from, to), { headers: { "Cache-Control": "no-store" } });
  } catch (err) {
    console.error("aisling costing error:", err);
    return Response.json({ error: "Costing report failed" }, { status: 500, headers: { "Cache-Control": "no-store" } });
  }
};
