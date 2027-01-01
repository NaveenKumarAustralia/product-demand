/**
 * What one portal account may open and do. Pure: used by the server (which
 * decides) and by the page (menu, notices). Koku, 1 Jan 2027: every box in
 * Settings → Users must really work, not only hide a menu line.
 *
 * Boxes that take something away (viewOnly, canChangeStatus, canDeleteOrders)
 * start as "allowed", so nobody lost anything the day they were added.
 */
export type PermissionUser = {
  role?: string;
  pageAccess?: Record<string, boolean>;
  canSendDailyReport?: boolean;
  canSeeDailyReports?: boolean;
  viewOnly?: boolean;
  canChangeStatus?: boolean;
  canDeleteOrders?: boolean;
};

/** Pages that are part of another page's box. */
const PAGE_BOX: Record<string, string> = { "collections-yearly": "collections", "usa-stock": "restock" };
/** Pages with their own box in Settings → Users. Any other page (settings, search, notes…) has its own rules. */
const BOXED = new Set(["restock", "jj-restock", "jj-new-products", "reorder", "production-cuts", "factory-ops", "reports", "preorders", "fabric", "packing", "productinfo", "samples", "visionboard", "collections", "dropbox", "ai"]);

export function canOpenPage(user: PermissionUser | null | undefined, page: string): boolean {
  if (!user) return false;
  const box = PAGE_BOX[page] ?? page;
  if (user.role === "superadmin" || !BOXED.has(box)) return true;
  // Daily Reports follows its own two ticks (head / sees everyone's reports).
  if (box === "reports") return Boolean(user.canSendDailyReport || user.canSeeDailyReports);
  // Everyone had the AI Assistant before its box worked: on unless unticked.
  if (box === "ai") return user.pageAccess?.ai !== false;
  return Boolean(user.pageAccess?.[box]);
}

/** Where to send someone who may not open a page. Null = they have no page at all. */
export function firstAllowedPage(user: PermissionUser, order: readonly string[]): string | null {
  return order.find((id) => canOpenPage(user, id)) ?? null;
}

/** Saves that only read, or only mark the person's own messages as seen. */
const READ_ONLY = /^(get_|list_|mcp_|mark_message_|mark_thread_read$|reorder_(search|plan|overview)$|(samples|collections)_todo_meta$|product_sales$|(vb_get_item|ps_get_shoot)$|(category_metafield_options|taxonomy_category_search|factory_cost_info)$|portal_log(in|out)$)/;
/** Things the page does by itself in the background: refuse quietly. */
const BACKGROUND = /^(sync_|backfill_|jj_backfill_|migrate_|recompress_|update_(column|packing_column|photoshoot_column|jj_column)_widths$|update_row_height$)/;
const STATUS = new Set(["update_status", "set_collection_order_status"]);
const DELETE = new Set(["delete_order", "jj_delete_order", "delete_collection_rows", "delete_collection", "delete_all_collections"]);

/** Why this person may not do this, in Hindi and English; null = allowed. */
export function actionDenied(user: PermissionUser, intent: string): { error: string; quiet: boolean } | null {
  if (user.role === "superadmin" || READ_ONLY.test(intent)) return null;
  if (user.viewOnly) return { error: "आप सिर्फ़ देख सकते हैं, बदल नहीं सकते। You can look but not change anything.", quiet: BACKGROUND.test(intent) };
  if (user.canChangeStatus === false && STATUS.has(intent)) return { error: "आपको status बदलने की permission नहीं है। You do not have permission to change the status.", quiet: false };
  if (user.canDeleteOrders === false && DELETE.has(intent)) return { error: "आपको order delete करने की permission नहीं है। You do not have permission to delete orders.", quiet: false };
  return null;
}
