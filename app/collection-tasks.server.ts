import prisma from "./db.server";

// Tasks + hub notes that hang off a WHOLE collection group or a single sheet
// (collection) — not a cell/row. Tasks are a simple checklist: text, an
// assignee, a due date, done/undone. Stored as one settings row (like the
// collection groups themselves) so there's no schema change.
export const COLLECTION_TASKS_KEY = "collections-tasks-v1";
// Group/sheet-level notes reuse PortalMessage (so they ride the same unread
// bell) with these entityTypes + a fixed field.
export const COLLECTION_HUB_NOTE_FIELD = "hub_note";
export const GROUP_NOTE_ENTITY = "collection_group";
export const SHEET_NOTE_ENTITY = "collection_sheet";

export type CollectionScopeType = "group" | "collection";

export type CollectionTask = {
  id: string;
  scopeType: CollectionScopeType;
  scopeId: string; // group id (string) or collection id (numeric-as-string)
  scopeName: string | null; // human label for the group/sheet, for the bell + "my tasks"
  text: string;
  assigneeId: string | null;
  assigneeName: string | null;
  // Everyone the to-do is for (the first is mirrored in assigneeId/Name for
  // older code). Missing on older tasks → just assigneeId/Name.
  assignees?: Array<{ id: string; name: string }>;
  due: string | null; // YYYY-MM-DD
  done: boolean;
  doneAt: string | null;
  imageKey: string | null; // optional attached image (CollectionImage key)
  createdBy: string | null;
  createdAt: string;
  // ── Hand off (optional; older tasks have none of these) ──
  // What the task is about ("Red Tiger 4040: new order"); `text` is then the
  // current step. Set on the first hand-off or when started from a chain.
  title?: string | null;
  step?: number;              // current step number, from 1
  chainId?: string | null;    // the saved chain it was started from
  history?: TaskHistoryEntry[];
  // Notes / To-do (Koku 14 Dec 2026): a "note" is information (no date; the
  // person ticks it as seen); a missing kind = a task.
  kind?: "task" | "note";
};

// One line in a task's history. Names are kept as well as ids so old
// entries still read right if someone is renamed or removed.
export type TaskHistoryEntry = {
  at: string;
  kind: "created" | "handoff" | "sent_back" | "done";
  byId: string | null;
  by: string | null;
  step?: string | null;       // the step that was finished / sent back
  toId?: string | null;
  to?: string | null;
  next?: string | null;       // the step handed on
  note?: string | null;
  // On a hand-off: who had it and its due date before, so it can be undone.
  prevAssignees?: Array<{ id: string; name: string }>;
  prevDue?: string | null;
};

// A saved chain of steps that hand on from person to person
// (e.g. Pick styles → Quantities and fabric → Place fabric order).
export const TODO_CHAINS_KEY = "todo-chains-v1";
export type TodoChainStep = { text: string; personId: string | null; personName: string | null };
export type TodoChain = { id: string; name: string; steps: TodoChainStep[]; createdBy: string | null; createdAt: string; uses?: number };

export function normalizeTodoChains(value: unknown): TodoChain[] {
  const arr = value && typeof value === "object" && Array.isArray((value as { chains?: unknown }).chains) ? (value as { chains: unknown[] }).chains : [];
  const out: TodoChain[] = [];
  for (const raw of arr) {
    if (!raw || typeof raw !== "object") continue;
    const c = raw as Record<string, unknown>;
    const id = String(c.id ?? "").trim();
    const name = String(c.name ?? "").trim();
    const steps = (Array.isArray(c.steps) ? c.steps : [])
      .map((x) => x as Record<string, unknown>)
      .map((x) => ({ text: String(x?.text ?? "").trim().slice(0, 300), personId: x?.personId ? String(x.personId) : null, personName: x?.personName ? String(x.personName) : null }))
      .filter((x) => x.text);
    if (!id || !name || !steps.length) continue;
    out.push({ id, name: name.slice(0, 120), steps: steps.slice(0, 20), createdBy: c.createdBy ? String(c.createdBy) : null, createdAt: c.createdAt ? String(c.createdAt) : new Date().toISOString(), uses: Number(c.uses) || 0 });
  }
  return out;
}
export async function readTodoChains(): Promise<TodoChain[]> {
  const row = await prisma.portalSetting.findUnique({ where: { key: TODO_CHAINS_KEY }, select: { value: true } }).catch(() => null);
  return normalizeTodoChains(row?.value);
}
export async function writeTodoChains(chains: TodoChain[]): Promise<void> {
  await prisma.portalSetting.upsert({
    where: { key: TODO_CHAINS_KEY },
    create: { key: TODO_CHAINS_KEY, value: { chains } },
    update: { value: { chains } },
  });
}

// The steps a task has been through so far (plus the one it's on), for
// "Save as chain": each finished step with who did it, then the current one.
export function stepsFromTask(t: CollectionTask): TodoChainStep[] {
  const steps: TodoChainStep[] = [];
  for (const h of t.history ?? []) {
    if (h.kind === "handoff" && h.step) steps.push({ text: h.step, personId: h.byId ?? null, personName: h.by ?? null });
    if (h.kind === "sent_back") steps.pop();
  }
  const now = taskAssignees(t)[0];
  steps.push({ text: t.text, personId: now?.id ?? null, personName: now?.name ?? null });
  return steps;
}

export function scopeKey(scopeType: CollectionScopeType, scopeId: string): string {
  return `${scopeType}:${scopeId}`;
}

export function normalizeCollectionTasks(value: unknown): CollectionTask[] {
  const arr = value && typeof value === "object" && Array.isArray((value as { tasks?: unknown }).tasks)
    ? (value as { tasks: unknown[] }).tasks
    : Array.isArray(value) ? value : [];
  const out: CollectionTask[] = [];
  for (const raw of arr) {
    if (!raw || typeof raw !== "object") continue;
    const t = raw as Record<string, unknown>;
    const id = String(t.id ?? "").trim();
    const scopeType = t.scopeType === "group" ? "group" : t.scopeType === "collection" ? "collection" : null;
    const scopeId = String(t.scopeId ?? "").trim();
    const text = String(t.text ?? "").trim();
    if (!id || !scopeType || !scopeId || !text) continue;
    const dueRaw = String(t.due ?? "").trim();
    const due = /^\d{4}-\d{2}-\d{2}$/.test(dueRaw) ? dueRaw : null;
    out.push({
      id,
      scopeType,
      scopeId,
      scopeName: t.scopeName != null ? String(t.scopeName) : null,
      text,
      assigneeId: t.assigneeId ? String(t.assigneeId) : null,
      assigneeName: t.assigneeName ? String(t.assigneeName) : null,
      ...(Array.isArray(t.assignees) ? { assignees: (t.assignees as unknown[]).map((a) => a as { id?: unknown; name?: unknown }).filter((a) => typeof a?.id === "string" && typeof a?.name === "string").map((a) => ({ id: String(a.id), name: String(a.name) })) } : {}),
      due,
      done: t.done === true,
      doneAt: t.doneAt ? String(t.doneAt) : null,
      imageKey: t.imageKey ? String(t.imageKey) : null,
      createdBy: t.createdBy ? String(t.createdBy) : null,
      createdAt: t.createdAt ? String(t.createdAt) : new Date().toISOString(),
      ...(t.title ? { title: String(t.title) } : {}),
      ...(Number(t.step) > 0 ? { step: Number(t.step) } : {}),
      ...(t.chainId ? { chainId: String(t.chainId) } : {}),
      ...(t.kind === "note" ? { kind: "note" as const } : {}),
      ...(Array.isArray(t.history) ? { history: (t.history as unknown[]).filter((h): h is TaskHistoryEntry => Boolean(h) && typeof h === "object" && typeof (h as TaskHistoryEntry).kind === "string").slice(-100) } : {}),
    });
  }
  return out;
}

export async function readAllCollectionTasks(): Promise<CollectionTask[]> {
  const row = await prisma.portalSetting.findUnique({ where: { key: COLLECTION_TASKS_KEY }, select: { value: true } }).catch(() => null);
  return normalizeCollectionTasks(row?.value);
}

export async function writeAllCollectionTasks(tasks: CollectionTask[]): Promise<void> {
  await prisma.portalSetting.upsert({
    where: { key: COLLECTION_TASKS_KEY },
    create: { key: COLLECTION_TASKS_KEY, value: { tasks } },
    update: { value: { tasks } },
  });
}

export function tasksForScope(tasks: CollectionTask[], scopeType: CollectionScopeType, scopeId: string): CollectionTask[] {
  return tasks.filter((t) => t.scopeType === scopeType && t.scopeId === scopeId);
}

// Map of scopeKey -> number of OPEN (not done) tasks, for tile badges.
export function openTaskCountsByScope(tasks: CollectionTask[]): Record<string, number> {
  const m: Record<string, number> = {};
  for (const t of tasks) {
    if (t.done) continue;
    const k = scopeKey(t.scopeType, t.scopeId);
    m[k] = (m[k] ?? 0) + 1;
  }
  return m;
}

// Everyone a task is for (new multi-person list, or the single older assignee).
export function taskAssignees(t: CollectionTask): Array<{ id: string; name: string }> {
  if (t.assignees && t.assignees.length) return t.assignees;
  return t.assigneeId ? [{ id: t.assigneeId, name: t.assigneeName ?? "" }] : [];
}
