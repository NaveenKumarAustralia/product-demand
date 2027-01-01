import test from "node:test";
import assert from "node:assert/strict";
import { actionDenied, canOpenPage, firstAllowedPage } from "./portal-permissions.ts";

test("page boxes decide which pages open", () => {
  const u = { role: "user", pageAccess: { samples: true, collections: true } };
  for (const p of ["samples", "collections", "collections-yearly", "settings", "ai"]) assert.equal(canOpenPage(u, p), true, p);
  for (const p of ["restock", "usa-stock", "fabric", "packing", "visionboard", "productinfo", "factory-ops", "preorders", "reports"]) assert.equal(canOpenPage(u, p), false, p);
  assert.equal(canOpenPage({ role: "admin", pageAccess: {} }, "fabric"), false);
  assert.equal(canOpenPage({ role: "superadmin", pageAccess: {} }, "visionboard"), true);
  assert.equal(canOpenPage({ role: "user", pageAccess: { visionboard: true, ai: false } }, "visionboard"), true);
  assert.equal(canOpenPage({ role: "user", pageAccess: { ai: false } }, "ai"), false);
  assert.equal(canOpenPage({ role: "user", canSendDailyReport: true }, "reports"), true);
  assert.equal(firstAllowedPage(u, ["restock", "samples"]), "samples");
  assert.equal(firstAllowedPage({ role: "user", pageAccess: { ai: false } }, ["restock", "ai"]), null);
});

test("accounts saved before the new boxes keep everything they could do", () => {
  for (const i of ["update_status", "delete_order", "update_qty", "factory_cut_assign"]) assert.equal(actionDenied({ role: "user" }, i), null);
});

test("look-only, status and delete boxes", () => {
  const look = { role: "user", viewOnly: true };
  for (const i of ["update_qty", "delete_order", "add_portal_user", "factory_cut_assign", "", "reorder_samples", "reorder_collections"]) assert.ok(actionDenied(look, i), i);
  for (const i of ["get_collection_full", "reorder_search", "portal_logout", "mark_message_read", "product_sales"]) assert.equal(actionDenied(look, i), null, i);
  assert.equal(actionDenied(look, "sync_fabric_products")?.quiet, true);
  assert.ok(actionDenied({ role: "user", canChangeStatus: false }, "update_status"));
  assert.equal(actionDenied({ role: "user", canChangeStatus: false }, "update_qty"), null);
  assert.ok(actionDenied({ role: "user", canDeleteOrders: false }, "delete_order"));
  assert.equal(actionDenied({ role: "superadmin", viewOnly: true, canDeleteOrders: false }, "delete_order"), null);
});
