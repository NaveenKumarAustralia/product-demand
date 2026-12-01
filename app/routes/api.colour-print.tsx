import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";
import { ensureColourPrint, loadColourPrints, saveColourPrints, sameName, type ColourPrintEntry } from "../colour-print.server";

// Colours & Prints list API.
//   GET  → { entries }
//   POST JSON { intent: "ensure", name, productName, imageUrl, description } → { entry }
//             { intent: "approve" | "delete", name }
//             { intent: "update", name, kind?, description?, newName? }
//             { intent: "add", name, kind, description }   (manual, approved)
export const loader = async ({ request }: LoaderFunctionArgs) => {
  await requirePreorderPortalUser(request);
  return Response.json({ entries: await loadColourPrints() });
};

export const action = async ({ request }: ActionFunctionArgs) => {
  const user = await requirePreorderPortalUser(request);
  const b = (await request.json().catch(() => ({}))) as Record<string, string>;
  const name = String(b.name ?? "").trim();
  if (b.intent === "ensure") {
    const entry = await ensureColourPrint({ name, productName: String(b.productName ?? ""), imageUrl: String(b.imageUrl ?? ""), description: String(b.description ?? "") });
    return Response.json({ ok: true, entry });
  }
  const list = await loadColourPrints();
  const idx = list.findIndex((e) => sameName(e.name, name));
  if (b.intent === "add") {
    if (!name || idx >= 0) return Response.json({ ok: false, error: idx >= 0 ? "Already on the list." : "Name required." });
    const entry: ColourPrintEntry = { name, kind: b.kind === "colour" ? "colour" : "print", description: String(b.description ?? "").trim(), status: "approved", source: "manual", createdAt: new Date().toISOString(), approvedBy: user.name, approvedAt: new Date().toISOString() };
    await saveColourPrints([...list, entry]);
    return Response.json({ ok: true, entries: [...list, entry] });
  }
  if (idx < 0) return Response.json({ ok: false, error: "Not found." });
  if (b.intent === "delete") list.splice(idx, 1);
  else if (b.intent === "approve") list[idx] = { ...list[idx], status: "approved", approvedBy: user.name, approvedAt: new Date().toISOString() };
  else if (b.intent === "update") {
    const e = list[idx];
    list[idx] = {
      ...e,
      ...(b.kind ? { kind: b.kind === "colour" ? "colour" : "print" } : {}),
      ...(b.description !== undefined ? { description: String(b.description).trim() } : {}),
      ...(b.newName && b.newName.trim() ? { name: b.newName.trim() } : {}),
    };
  } else return Response.json({ ok: false, error: "Unknown intent." });
  await saveColourPrints(list);
  return Response.json({ ok: true, entries: list });
};
