import prisma from "./db.server";

export const PORTAL_USERS_KEY = "supplier-portal-users-v1";

export type PortalMessageUser = {
  id: string;
  name: string;
  admin?: boolean;
  active?: boolean;
};

export function normalizePortalMessageUsers(value: unknown): PortalMessageUser[] {
  if (!Array.isArray(value)) return [];
  return value
    .map((item) => {
      if (!item || typeof item !== "object") return null;
      const user = item as Record<string, unknown>;
      const id = String(user.id ?? "");
      const name = String(user.name ?? "").trim();
      if (!id || !name) return null;
      return {
        id,
        name,
        admin: Boolean(user.admin),
        active: user.active !== false,
      };
    })
    .filter(Boolean) as PortalMessageUser[];
}

function normalizeTag(value: string) {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function aliasesForUser(user: PortalMessageUser) {
  const parts = user.name.trim().split(/\s+/).filter(Boolean);
  return new Set([
    normalizeTag(user.name),
    normalizeTag(parts[0] ?? ""),
    normalizeTag(user.name.replace(/\s+/g, "")),
  ].filter(Boolean));
}

export function taggedUsersFromText(text: string | null | undefined, users: PortalMessageUser[]) {
  const tags = new Set(Array.from(text?.matchAll(/@([a-z0-9._-]+)/gi) ?? [], (match) => normalizeTag(match[1])));
  if (!tags.size) return [];

  return users
    .filter((user) => user.active !== false)
    .filter((user) => Array.from(aliasesForUser(user)).some((alias) => tags.has(alias)));
}

export async function syncSampleIterationMessages({
  iterationId,
  sampleName,
  text,
  fromName,
}: {
  iterationId: number;
  sampleName: string;
  text: string | null | undefined;
  fromName?: string | null;
}) {
  const usersSetting = await prisma.portalSetting.findUnique({
    where: { key: PORTAL_USERS_KEY },
    select: { value: true },
  });
  const users = normalizePortalMessageUsers(usersSetting?.value);
  const taggedUsers = taggedUsersFromText(text, users);

  await prisma.portalMessage.deleteMany({
    where: { orderId: iterationId, field: "sample_notes", readAt: null },
  });

  if (!taggedUsers.length) return;

  await prisma.portalMessage.createMany({
    data: taggedUsers.map((user) => ({
      userId: user.id,
      userName: user.name,
      // Saved as a samples note so links and labels go to Samples, not Restock.
      entityType: "sample_iteration",
      orderId: iterationId,
      field: "sample_notes",
      fromName: fromName || null,
      productTitle: sampleName,
      body: text?.trim() || "",
    })),
  });
}

export async function syncOrderNoteMessages({
  orderId,
  field,
  text,
  fromName,
}: {
  orderId: number;
  field: "factory_notes" | "notes";
  text: string | null | undefined;
  fromName?: string | null;
}) {
  const order = await prisma.supplierOrder.findUnique({
    where: { id: orderId },
    select: { productTitle: true },
  });
  await syncEntityNoteMessages({
    entityType: "supplier_order",
    orderId,
    entityKey: null,
    field,
    text,
    fromName,
    productTitle: order?.productTitle || null,
  });
}

// A note record is a PortalMessage owned by no real user (userId
// NOTE_RECORD_USER_ID, already read) that holds a cell's note text, so the 💬
// drawer shows EVERY note — including ones that tag nobody. It never rings
// anyone's bell (no real userId, readAt set). Updated in place when the note
// changes, so replies stay attached to it.
export const NOTE_RECORD_USER_ID = "__note__";
export async function upsertNoteRecord({
  entityType,
  orderId,
  entityKey,
  field,
  text,
  fromName,
  productTitle,
}: {
  entityType: string;
  orderId: number;
  entityKey: string | null;
  field: string;
  text: string | null | undefined;
  fromName?: string | null;
  productTitle?: string | null;
}) {
  const cell = { entityType, orderId, entityKey: entityKey ?? null, field };
  const body = (text ?? "").trim();
  const existing = await prisma.portalMessage.findFirst({
    where: { ...cell, userId: NOTE_RECORD_USER_ID, parentMessageId: null },
    orderBy: { id: "asc" },
  });
  if (!body) {
    if (existing) {
      const replies = await prisma.portalMessage.count({ where: { parentMessageId: existing.id } });
      if (!replies) await prisma.portalMessage.delete({ where: { id: existing.id } }).catch(() => {});
    }
    return;
  }
  if (existing) {
    if (existing.body !== body || (productTitle && existing.productTitle !== productTitle)) {
      await prisma.portalMessage.update({
        where: { id: existing.id },
        data: {
          body,
          ...(existing.body !== body ? { editedAt: new Date() } : {}),
          ...(fromName ? { fromName } : {}),
          ...(productTitle ? { productTitle } : {}),
        },
      });
    }
    return;
  }
  await prisma.portalMessage.create({
    data: {
      ...cell,
      userId: NOTE_RECORD_USER_ID,
      userName: fromName || "Note",
      fromName: fromName || null,
      productTitle: productTitle || null,
      body,
      readAt: new Date(),
    },
  });
}

// Generalised sync — used for ANY note cell across the portal.
// Top-level mentions sync the way restock notes always have: delete
// stale unread mentions for this cell, re-create one PortalMessage
// per tagged user. Reply messages go through createReplyMessage()
// below instead so this never wipes them.
export async function syncEntityNoteMessages({
  entityType,
  orderId,
  entityKey,
  field,
  text,
  fromName,
  productTitle,
}: {
  entityType: string;
  orderId: number;
  entityKey: string | null;
  field: string;
  text: string | null | undefined;
  fromName?: string | null;
  productTitle?: string | null;
}) {
  const usersSetting = await prisma.portalSetting.findUnique({
    where: { key: PORTAL_USERS_KEY },
    select: { value: true },
  });
  const users = normalizePortalMessageUsers(usersSetting?.value);
  const taggedUsers = taggedUsersFromText(text, users);

  // Only touch top-level mentions (parentMessageId IS NULL) so
  // existing thread replies aren't wiped when the parent note is
  // edited.
  await prisma.portalMessage.deleteMany({
    where: {
      entityType,
      orderId,
      entityKey: entityKey ?? null,
      field,
      parentMessageId: null,
      readAt: null,
    },
  });

  // Every note (tagged or not) gets a "note record" so it shows in the cell's
  // 💬 drawer — not only notes that @-mention someone.
  await upsertNoteRecord({ entityType, orderId, entityKey, field, text, fromName, productTitle });

  if (!taggedUsers.length) return;

  await prisma.portalMessage.createMany({
    data: taggedUsers.map((user) => ({
      userId: user.id,
      userName: user.name,
      orderId,
      field,
      entityType,
      entityKey: entityKey ?? null,
      fromName: fromName || null,
      productTitle: productTitle || null,
      body: text?.trim() || "",
    })),
  });
}

// A reply pings the parent message's author + everyone else who's
// posted in the thread + every user @-mentioned in the reply text.
// Each recipient gets their own PortalMessage row so the bell-unread
// query stays simple. Returns the IDs of the created replies.
export async function resolveReplyRecipients({
  parentMessageId,
  fromUserId,
  body,
  replyToName,
}: {
  parentMessageId: number;
  fromUserId: string;
  body: string;
  // Set when replying to one person (the "For you" pop-up): the reply goes only
  // to that person plus anyone @tagged — not to everyone in the thread.
  replyToName?: string | null;
}) {
  const parent = await prisma.portalMessage.findUnique({ where: { id: parentMessageId } });
  if (!parent) return null;

  const usersSetting = await prisma.portalSetting.findUnique({
    where: { key: PORTAL_USERS_KEY },
    select: { value: true },
  });
  const users = normalizePortalMessageUsers(usersSetting?.value);
  const explicitlyTagged = taggedUsersFromText(body, users);

  if (replyToName != null) {
    const want = replyToName.trim().toLowerCase();
    const recipientsByUserId = new Map<string, PortalMessageUser>();
    for (const u of explicitlyTagged) recipientsByUserId.set(u.id, u);
    const to = want ? users.find((u) => u.name.trim().toLowerCase() === want) : undefined;
    if (to) recipientsByUserId.set(to.id, to);
    recipientsByUserId.delete(fromUserId);
    return { parent, recipientsByUserId };
  }

  // A reply that @-tags someone goes ONLY to the people it tags — not to
  // everyone who ever wrote in this cell (Kat was getting Girish→Chhavi
  // replies because she had written in that cell weeks earlier).
  if (explicitlyTagged.length) {
    const recipientsByUserId = new Map<string, PortalMessageUser>();
    for (const u of explicitlyTagged) recipientsByUserId.set(u.id, u);
    recipientsByUserId.delete(fromUserId);
    return { parent, recipientsByUserId };
  }

  // No tag: everyone in THIS thread (the note + its replies), except people
  // who resolved the thread from their own account.
  const cell = {
    entityType: parent.entityType,
    orderId: parent.orderId,
    entityKey: parent.entityKey,
    field: parent.field,
  };
  const allInThread = await prisma.portalMessage.findMany({
    where: {
      OR: [
        { id: parent.id },
        { parentMessageId: parent.id },
        // the per-recipient copies of the original note
        { ...cell, parentMessageId: null, body: parent.body },
      ],
    },
    select: { userId: true, fromName: true },
  });
  const participantUserIds = new Set<string>();
  for (const m of allInThread) participantUserIds.add(m.userId);
  // The parent message's fromName needs resolving to a userId via
  // the user list; same for every participant's fromName.
  const allFromNames = new Set<string>();
  for (const m of allInThread) if (m.fromName) allFromNames.add(m.fromName.toLowerCase());
  if (parent.fromName) allFromNames.add(parent.fromName.toLowerCase());
  const lookupByName = new Map<string, PortalMessageUser>();
  for (const u of users) {
    lookupByName.set(u.name.toLowerCase(), u);
    lookupByName.set(u.name.toLowerCase().split(/\s+/)[0] ?? "", u);
  }
  const participantsFromNames = Array.from(allFromNames)
    .map((name) => lookupByName.get(name))
    .filter(Boolean) as PortalMessageUser[];

  // Union: thread participants (by userId), participants resolved
  // from fromName, explicitly @-tagged users. Drop the sender.
  const recipientsByUserId = new Map<string, PortalMessageUser>();
  for (const u of explicitlyTagged) recipientsByUserId.set(u.id, u);
  for (const u of participantsFromNames) recipientsByUserId.set(u.id, u);
  for (const userId of participantUserIds) {
    const found = users.find((u) => u.id === userId);
    if (found) recipientsByUserId.set(found.id, found);
  }
  recipientsByUserId.delete(fromUserId);
  for (const id of await threadResolverIds(cell)) recipientsByUserId.delete(id);

  return { parent, recipientsByUserId };
}

export const THREADS_RESOLVED_SETTING_KEY = "portal-threads-resolved-v1";
export function threadKeyFor(cell: { entityType: string; orderId: number; entityKey: string | null; field: string }) {
  return `${cell.entityType}:${cell.orderId}:${cell.entityKey ?? ""}:${cell.field}`;
}
// User ids who resolved this thread from their own account (only while the
// thread is still resolved).
export async function threadResolverIds(cell: { entityType: string; orderId: number; entityKey: string | null; field: string }): Promise<string[]> {
  try {
    const setting = await prisma.portalSetting.findUnique({ where: { key: THREADS_RESOLVED_SETTING_KEY }, select: { value: true } });
    const map = (setting?.value && typeof setting.value === "object" && !Array.isArray(setting.value))
      ? (setting.value as Record<string, { userIds?: string[] }>) : {};
    const r = map[threadKeyFor(cell)];
    return Array.isArray(r?.userIds) ? r.userIds.map(String) : [];
  } catch {
    return [];
  }
}

export async function createReplyMessage({
  parentMessageId,
  fromUserId,
  fromName,
  body,
  expectedRecipientIds,
  replyToName,
}: {
  parentMessageId: number;
  fromUserId: string;
  fromName: string;
  body: string;
  expectedRecipientIds?: string[];
  replyToName?: string | null;
}): Promise<{ replyIds: number[] }> {
  const resolved = await resolveReplyRecipients({ parentMessageId, fromUserId, body, replyToName });
  if (!resolved) return { replyIds: [] };
  const { parent, recipientsByUserId } = resolved;
  if (expectedRecipientIds && JSON.stringify([...recipientsByUserId.keys()].sort()) !== JSON.stringify(expectedRecipientIds)) {
    throw new Error("Thread recipients changed since the preview. Preview the reply again.");
  }

  // No one else to notify? Still record the reply for thread history —
  // create a single row addressed to the sender with readAt = now so
  // it doesn't show in their own bell. This is what makes
  // "replying to yourself" actually save the reply text.
  if (!recipientsByUserId.size) {
    const created = await prisma.portalMessage.create({
      data: {
        userId: fromUserId,
        userName: fromName,
        orderId: parent.orderId,
        field: parent.field,
        entityType: parent.entityType,
        entityKey: parent.entityKey,
        parentMessageId,
        fromName,
        productTitle: parent.productTitle,
        body: body.trim(),
        readAt: new Date(),
      },
      select: { id: true },
    });
    return { replyIds: [created.id] };
  }

  // One shared timestamp for every per-recipient copy of this reply, so readers
  // that collapse copies by (parent, author, body, createdAt) — e.g. the
  // collection hub — don't show the reply once per recipient.
  const createdAt = new Date();
  const rows = Array.from(recipientsByUserId.values()).map((user) => ({
    userId: user.id,
    userName: user.name,
    orderId: parent.orderId,
    field: parent.field,
    entityType: parent.entityType,
    entityKey: parent.entityKey,
    parentMessageId,
    fromName,
    productTitle: parent.productTitle,
    body: body.trim(),
    createdAt,
  }));
  const created = await prisma.$transaction(rows.map((data) => prisma.portalMessage.create({ data, select: { id: true } })));
  return { replyIds: created.map((r) => r.id) };
}

// Edit / delete a message (anyone can — the user said so). Returns
// the updated row count.
// A logical note/reply is stored as one row PER RECIPIENT, so edit/delete must
// act on EVERY copy (same cell, author, parent and body) — otherwise an edited
// copy and the un-edited copies become different messages and the note "doubles".
async function logicalCopyIds(messageId: number): Promise<number[]> {
  const target = await prisma.portalMessage.findUnique({ where: { id: messageId } });
  if (!target) return [];
  const copies = await prisma.portalMessage.findMany({
    where: {
      entityType: target.entityType, orderId: target.orderId, entityKey: target.entityKey,
      field: target.field, parentMessageId: target.parentMessageId, fromName: target.fromName, body: target.body,
    },
    select: { id: true },
  });
  return copies.map((c) => c.id);
}

export async function editPortalMessage({
  messageId,
  body,
}: {
  messageId: number;
  body: string;
}) {
  const ids = await logicalCopyIds(messageId);
  if (!ids.length) return { count: 0 };
  return prisma.portalMessage.updateMany({
    where: { id: { in: ids } },
    data: { body: body.trim(), editedAt: new Date() },
  });
}

export async function deletePortalMessage({ messageId }: { messageId: number }) {
  const ids = await logicalCopyIds(messageId);
  if (!ids.length) return { count: 0 };
  // Delete every copy of this message AND the replies pointing at any copy.
  await prisma.portalMessage.deleteMany({ where: { parentMessageId: { in: ids } } });
  return prisma.portalMessage.deleteMany({ where: { id: { in: ids } } });
}
