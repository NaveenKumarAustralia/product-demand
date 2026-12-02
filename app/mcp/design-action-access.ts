// Server-side counterpart to the Samples and Vision Board navigation permissions.
const sampleActions = new Set([
  "add_sample", "get_sample_full", "rename_sample", "reorder_samples",
  "add_sample_iteration", "update_sample_iteration", "delete_sample_iteration",
  "delete_sample", "get_sample_iteration_thumbnails",
]);
type DesignUser = { role: string; pageAccess?: { samples?: boolean } };
export function canAccessDesignAction(intent: string, user: DesignUser | null | undefined): boolean {
  if (sampleActions.has(intent)) return user?.role === "superadmin" || user?.pageAccess?.samples === true;
  if (intent.startsWith("vb_")) return user?.role === "superadmin";
  return true; // Unrelated actions retain their existing authorization rules.
}
