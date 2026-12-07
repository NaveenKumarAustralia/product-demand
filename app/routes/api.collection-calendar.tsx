import type { LoaderFunctionArgs } from "react-router";
import { authorizeApiRequest } from "../api-auth.server";
import { collectionCalendarData } from "../collection-calendar.server";

// Read-only: the Collections → Yearly overview releases, for the growth engine
// (Karma East analytics dashboard), which shows them in its marketing calendar.
// Same shared-key check as the dashboard's other calls (X-Api-Key).
const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, OPTIONS",
  "Access-Control-Allow-Headers": "Authorization, Content-Type, X-Api-Key",
};

export const loader = async ({ request }: LoaderFunctionArgs) => {
  if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: CORS });
  const denied = authorizeApiRequest(request, CORS);
  if (denied) return denied;
  const { releases } = await collectionCalendarData();
  return Response.json({ releases, updatedAt: new Date().toISOString() }, { headers: CORS });
};
