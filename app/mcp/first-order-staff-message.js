import { normalizePortalAuthUsers, canReadPortalPage } from "./portal-session.server.mjs";

// Development-only planner. Does not send a message or update a note.
// Call again under the final approval transaction, with current directory,
// order, and full conversation count. Do not trust a caller-supplied count.
// Existing conversations require a dedicated append/reply, never replacement.
export function planFirstOrderStaffMessage({order, expected, field, actorId, rawUsers, recipients, message, conversationCount, taggedUsers}) {
  if (!order || !expected || !Number.isSafeInteger(order.id) || order.id <= 0 ||
      order.id !== expected.id || typeof order.supplier !== "string" ||
      !order.supplier.trim() || order.supplier !== expected.supplier ||
      typeof order.productId !== "string" || !order.productId || order.productId !== expected.productId ||
      typeof order.productTitle !== "string" || !order.productTitle || order.productTitle !== expected.productTitle)
    throw new Error("Order identity changed or unavailable");
  const column = field === "notes" ? "notes" : field === "factory_notes" ? "factoryNotes" : null;
  if (!column || expected.field !== field || order[column] !== expected.note ||
      (order[column] !== null && typeof order[column] !== "string"))
    throw new Error("Note changed or invalid");
  if (order[column] !== null && order[column] !== "" || conversationCount !== 0)
    throw new Error("Existing note or conversation: use a reply or dedicated append");
  if (!Array.isArray(rawUsers) || !rawUsers.length) throw new Error("Staff unavailable");
  const users = normalizePortalAuthUsers(rawUsers);
  if (users.length !== rawUsers.length) throw new Error("Staff unavailable or ambiguous");
  const page = order.supplier.trim().toLowerCase() === "jj" ? "jj-restock" : "restock";
  const actor = users.find(u => u.id === actorId);
  if (!actor?.admin || actor.id === "mcp-chatgpt" || !canReadPortalPage(actor, page))
    throw new Error("Current order permission required");
  if (!Array.isArray(recipients) || recipients.length < 1 || recipients.length > 20 ||
      new Set(recipients.map(r => r?.id)).size !== recipients.length)
    throw new Error("Invalid recipients");
  for (const recipient of recipients) {
    const user = users.find(u => u.id === recipient?.id);
    if (!user || user.id === "mcp-chatgpt" || user.name !== recipient.name || !canReadPortalPage(user, page))
      throw new Error("Recipient changed or lacks order access");
  }
  if (typeof message !== "string" || !message.trim() || message.length > 1500)
    throw new Error("Invalid message");
  const body = recipients.map(r => "@" + r.name.replace(/\s+/g, "")).join(" ") +
    " " + message.trim() + " — sent by ChatGPT for Koku";
  const mentions = new Set(taggedUsers(body, users).map(u => u.id));
  if (mentions.size !== recipients.length || recipients.some(r => !mentions.has(r.id)))
    throw new Error("Notification recipients differ from approved recipients");
  const anchor = {entityType:"supplier_order", orderId:order.id, entityKey:null, field};
  return {column, before:order[column], after:body, anchor,
    notifications: recipients.map(r => ({...anchor,userId:r.id,userName:r.name,
      fromName:"ChatGPT",productTitle:order.productTitle,body,parentMessageId:null}))};
}
