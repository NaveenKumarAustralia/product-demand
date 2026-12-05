/**
 * Runs Production Portal operations through the portal's OWN action handler,
 * in-process, so every write gets exactly the same validation and side effects
 * as a click in the portal: fabric consumption, the production cut log,
 * pre-order alerts, note threads and the portal's activity log.
 *
 * The calls act as a dedicated portal user, "ChatGPT", which cannot log in to
 * the portal (it has no password). That keeps ChatGPT's changes clearly
 * labelled in the portal's own history. Who authorised each change is recorded
 * separately in McpAuditLog.
 */
import prisma from "../db.server";
import { costingRangeError } from "./costing-range.js";
import { internalMcpRequests, internalMcpFabricReads, internalMcpReorderPlanReads, internalMcpReorderOverviewReads } from "./internal-request.server";
import { PORTAL_USERS_KEY } from "../portal-messages.server";
import { PORTAL_USER_COOKIE } from "../preorder/preorder-portal-auth.server";
import { action as portalAction } from "../routes/portal._index";
import { loader as reorderFabricLoader } from "../routes/api.reorder-fabric";

export const MCP_PORTAL_USER_ID = "mcp-chatgpt";
export const MCP_PORTAL_USER_NAME = "ChatGPT";

let ensured = false;

/** Make sure the ChatGPT portal user exists (admin role, no password, so no UI login). */
export async function ensureMcpPortalUser(): Promise<void> {
  if (ensured) return;
  await prisma.$transaction(async (tx) => {
    // Lock the users row so a concurrent portal save can't be overwritten.
    await tx.$executeRaw`SELECT 1 FROM "PortalSetting" WHERE "key" = ${PORTAL_USERS_KEY} FOR UPDATE`;
    const row = await tx.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
    const users = Array.isArray(row?.value) ? (row!.value as Array<Record<string, unknown>>) : [];
    if (users.some((u) => u?.id === MCP_PORTAL_USER_ID)) return;
    // Never create the users list from scratch here: the portal seeds its own
    // superadmin on first load, and this must not pre-empt that.
    if (!row) throw new Error("Portal users are not set up yet; open the portal once first");
    const next = [
      ...users,
      {
        id: MCP_PORTAL_USER_ID,
        name: MCP_PORTAL_USER_NAME,
        username: MCP_PORTAL_USER_NAME.toLowerCase(),
        passwordHash: "",
        role: "admin",
        admin: true,
        active: true,
        canLoadInventory: false,
        pageAccess: {},
        preorderAccess: { manage: false, eta: false, safetyBuffer: false, notifications: false, reports: false },
      },
    ];
    await tx.portalSetting.update({ where: { key: PORTAL_USERS_KEY }, data: { value: next as never } });
  });
  ensured = true;
}

/**
 * Invoke one portal action intent as the ChatGPT user. Returns the parsed JSON
 * body when the portal answers with JSON, or null (the portal answers many
 * edits with null; callers verify by re-reading the database).
 */
export async function callPortalIntent(intent: string, fields: Record<string, string | number | null | undefined>): Promise<unknown> {
  await ensureMcpPortalUser();
  const form = new FormData();
  form.set("intent", intent);
  for (const [k, v] of Object.entries(fields)) {
    if (v !== undefined && v !== null) form.set(k, String(v));
  }
  const request = new Request("http://portal.internal/portal", {
    method: "POST",
    body: form,
    headers: { cookie: `${PORTAL_USER_COOKIE}=${encodeURIComponent(MCP_PORTAL_USER_ID)}` },
  });
  const result = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (result instanceof Response) {
    const type = result.headers.get("content-type") ?? "";
    if (type.includes("application/json")) return result.json();
    return null;
  }
  return result ?? null;
}

/** Read a per-product reorder plan as the authenticated connection owner, without creating a service user or forging a browser session. */
export async function readReorderPlan(fields: { productId: string; productTitle: string; since: string; until: string }, portalUserId: string): Promise<unknown> {
  const form = new FormData();
  form.set("intent", "reorder_plan");
  for (const [key, value] of Object.entries(fields)) form.set(key, value);
  const request = new Request("http://portal.internal/portal", { method: "POST", body: form });
  internalMcpReorderPlanReads.set(request, portalUserId);
  const response = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (!(response instanceof Response) || !response.ok) throw new Error("Reorder plan unavailable for current permissions or portal request failed");
  return response.json();
}

/** Read the catalog overview as the current OAuth connection owner. Only these fields can be forwarded. */
export async function readReorderOverview(fields: { since: string; until: string; q: string; type: string; tag: string; hideSale: string; page: number }, portalUserId: string): Promise<unknown> {
  const form = new FormData();
  for (const key of ["since", "until", "q", "type", "tag", "hideSale", "page"] as const) form.set(key, String(fields[key]));
  form.set("intent", "reorder_overview");
  const request = new Request("http://portal.internal/portal", { method: "POST", body: form });
  internalMcpReorderOverviewReads.set(request, portalUserId);
  const response = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (!(response instanceof Response) || !response.ok) throw new Error("Reorder overview unavailable for current permissions or portal request failed");
  return response.json();
}

/** Read the fabric planner (same data the portal's fabric picker uses). */
export async function readFabric(params: { title?: string; pending?: boolean }, portalUserId: string): Promise<unknown> {
  const url = new URL("http://portal.internal/api/reorder-fabric");
  if (params.title) url.searchParams.set("title", params.title);
  if (params.pending) url.searchParams.set("pending", "1");
  const request = new Request(url);
  internalMcpFabricReads.set(request, portalUserId);
  const res = await reorderFabricLoader({ request, params: {}, context: {} } as Parameters<typeof reorderFabricLoader>[0]);
  if (!(res instanceof Response) || !res.ok) throw new Error(res instanceof Response && (res.status === 401 || res.status === 403) ? "Fabric read unavailable for the current account or page grant" : "Fabric availability unavailable; retry before committing fabric");
  const data = await res.json();
  if (data?.ok !== true) throw new Error("Fabric availability unavailable; retry before committing fabric");
  return data;
}

/** Costing report (price vs Aisling's variable cost) for shipments dated from..to. */
export async function readCostingReport(from: string, to: string): Promise<unknown> {
  const error = costingRangeError(from, to);
  if (error) throw new Error(error);
  const request = new Request("http://portal.internal/portal", {
    method: "POST",
    body: new URLSearchParams({ intent: "mcp_costing_report", from, to }),
  });
  internalMcpRequests.add(request);
  const response = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (!(response instanceof Response) || !response.ok) throw new Error("The costing report failed");
  return response.json();
}

/** Price to Karma East (₹/piece) for product titles, same as the packing list's Price ₹. */
export async function readProductPrices(titles: string[]): Promise<unknown> {
  const request = new Request("http://portal.internal/portal", {
    method: "POST",
    body: new URLSearchParams({ intent: "mcp_product_prices", titles: JSON.stringify(titles) }),
  });
  internalMcpRequests.add(request);
  const response = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (!(response instanceof Response) || !response.ok) throw new Error("The product price lookup failed");
  return response.json();
}

async function callFabricOrderAction(intent: string, fields: Record<string, string> = {}) {
  const request = new Request("http://portal.internal/portal", {
    method: "POST",
    body: new URLSearchParams({ intent, ...fields }),
  });
  internalMcpRequests.add(request);
  const response = await portalAction({ request, params: {}, context: {} } as Parameters<typeof portalAction>[0]);
  if (!(response instanceof Response) || !response.ok) throw new Error("The fabric order action failed");
  return response.json();
}

export async function readFabricOrderSheets() {
  return callFabricOrderAction("mcp_list_fabric_order_sheets");
}

export async function readFabricOrderSheetSnapshot(gid: string, name: string): Promise<{ name: string; matchingQuantities: string[] } | null> {
  return callFabricOrderAction("mcp_read_fabric_order_sheet", { gid, name });
}

export async function appendFabricOrderFromMcp(gid: string, name: string, meters: number, expected: string) {
  return callFabricOrderAction("mcp_append_fabric_order", { gid, name, meters: String(meters), expected });
}
