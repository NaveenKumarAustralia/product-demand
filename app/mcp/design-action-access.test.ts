import { test } from "node:test";
import assert from "node:assert/strict";
import { canAccessDesignAction } from "./design-action-access.ts";

const sampleActions = ["add_sample", "get_sample_full", "rename_sample", "reorder_samples", "add_sample_iteration", "update_sample_iteration", "delete_sample_iteration", "delete_sample", "get_sample_iteration_thumbnails"];
const boardActions = ["vb_add_board", "vb_rename_board", "vb_delete_board", "vb_reorder_boards", "vb_add_item", "vb_rename_item", "vb_delete_item", "vb_reorder_items", "vb_get_item", "vb_update_item", "vb_append_item_image", "vb_remove_item_image"];
test("sample actions reject absent user and staff without Samples permission", () => {
  for (const intent of sampleActions) {
    assert.equal(canAccessDesignAction(intent, null), false);
    assert.equal(canAccessDesignAction(intent, { role: "user", pageAccess: {} }), false);
    assert.equal(canAccessDesignAction(intent, { role: "admin", pageAccess: { samples: false } }), false);
  }
});
test("sample actions retain explicit Samples grants and superadmin access", () => {
  for (const intent of sampleActions) {
    assert.equal(canAccessDesignAction(intent, { role: "user", pageAccess: { samples: true } }), true);
    assert.equal(canAccessDesignAction(intent, { role: "admin", pageAccess: { samples: true } }), true);
    assert.equal(canAccessDesignAction(intent, { role: "superadmin" }), true);
  }
});
test("all Vision Board actions including detail read remain superadmin-only", () => {
  for (const intent of boardActions) {
    assert.equal(canAccessDesignAction(intent, null), false);
    assert.equal(canAccessDesignAction(intent, { role: "user", pageAccess: { samples: true } }), false);
    assert.equal(canAccessDesignAction(intent, { role: "admin" }), false);
    assert.equal(canAccessDesignAction(intent, { role: "superadmin" }), true);
  }
});
test("unrelated production, fabric and messaging intents are not changed", () => {
  for (const intent of ["update_qtys", "update_fabric_cell", "update_notes", "reply_portal_message"]) assert.equal(canAccessDesignAction(intent, { role: "user" }), true);
});
