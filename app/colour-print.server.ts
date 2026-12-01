import prisma from "./db.server";
import { PORTAL_USERS_KEY, normalizePortalMessageUsers } from "./portal-messages.server";

// Colour & print description list. Maps Karma East's own names ("Ganache",
// "Chai", "Nila") to plain words ("chocolate brown", "white base with a dense
// blue folk floral print") for alt text / SEO. New names are added
// automatically (AI looks at the product photo + description) as "pending",
// and Jani is notified to check them.
export const COLOUR_PRINT_KEY = "colour-print-descriptions-v1";
export type ColourPrintEntry = {
  name: string;
  kind: "colour" | "print";
  description: string;
  status: "pending" | "approved";
  source: "auto" | "manual";
  createdAt: string;
  productName?: string;
  imageUrl?: string;
  approvedBy?: string;
  approvedAt?: string;
};

export async function loadColourPrints(): Promise<ColourPrintEntry[]> {
  const row = await prisma.portalSetting.findUnique({ where: { key: COLOUR_PRINT_KEY }, select: { value: true } }).catch(() => null);
  const v = row?.value;
  return Array.isArray(v) ? (v as unknown as ColourPrintEntry[]) : [];
}
export async function saveColourPrints(list: ColourPrintEntry[]) {
  const value = list as unknown as object;
  await prisma.portalSetting.upsert({ where: { key: COLOUR_PRINT_KEY }, create: { key: COLOUR_PRINT_KEY, value }, update: { value } });
}
export const sameName = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();

async function aiDescribe(name: string, productName: string, imageUrl: string, descriptionHtml: string): Promise<{ kind: "colour" | "print"; description: string } | null> {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return null;
  const model = process.env.ANTHROPIC_MODEL || "claude-sonnet-5";
  const content: Array<Record<string, unknown>> = [];
  try {
    if (/^data:image\//.test(imageUrl)) {
      const m = imageUrl.match(/^data:([^;]+);base64,(.+)$/s);
      if (m) content.push({ type: "image", source: { type: "base64", media_type: m[1], data: m[2] } });
    } else if (/^https?:\/\//.test(imageUrl)) {
      const u = imageUrl.includes("cdn.shopify.com") ? `${imageUrl}${imageUrl.includes("?") ? "&" : "?"}width=800` : imageUrl;
      const r = await fetch(u, { signal: AbortSignal.timeout(15_000) });
      if (r.ok) {
        const mt = (r.headers.get("content-type") || "image/jpeg").split(";")[0].trim();
        if (/^image\/(jpeg|png|gif|webp)$/.test(mt)) content.push({ type: "image", source: { type: "base64", media_type: mt, data: Buffer.from(await r.arrayBuffer()).toString("base64") } });
      }
    }
  } catch { /* describe from text only */ }
  const descText = descriptionHtml.replace(/<[^>]*>/g, " ").replace(/&nbsp;/g, " ").replace(/\s+/g, " ").trim().slice(0, 1500);
  content.push({ type: "text", text: `Product: ${productName}\nName to describe: "${name}"\nProduct description: ${descText || "(none)"}\n\n"${name}" is this fashion brand's own name for either a solid COLOUR (e.g. a corduroy shade like "Ganache") or a fabric PRINT. Reply with JSON only: {"kind":"colour"|"print","description":"..."}. For a colour, give the plain colour a shopper would use (e.g. "chocolate brown", "warm beige"). For a print, give base colour + print in a few words (e.g. "white base with a dense blue folk floral print"). Lowercase, no brand name, under 80 characters.` });
  try {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json" },
      body: JSON.stringify({ model, max_tokens: 150, messages: [{ role: "user", content }] }),
      signal: AbortSignal.timeout(30_000),
    });
    if (!res.ok) return null;
    const j = (await res.json()) as { content?: Array<{ type?: string; text?: string }> };
    const text = (j.content ?? []).filter((c) => c.type === "text").map((c) => c.text ?? "").join("");
    const m = text.match(/\{[\s\S]*\}/);
    if (!m) return null;
    const parsed = JSON.parse(m[0]) as { kind?: string; description?: string };
    const description = String(parsed.description ?? "").trim();
    if (!description) return null;
    return { kind: parsed.kind === "colour" ? "colour" : "print", description };
  } catch { return null; }
}

async function notifyReviewer(entry: ColourPrintEntry) {
  const setting = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } }).catch(() => null);
  const users = normalizePortalMessageUsers(setting?.value);
  const jani = users.find((u) => u.name.trim().toLowerCase().startsWith("jani"));
  if (!jani) { console.warn("[colour-print] no user named Jani to notify"); return; }
  await prisma.portalMessage.create({
    data: {
      userId: jani.id,
      userName: jani.name,
      orderId: 0,
      field: entry.name,
      entityType: "colour_print",
      entityKey: null,
      fromName: "Portal",
      productTitle: entry.productName || null,
      body: `New ${entry.kind} "${entry.name}" was added automatically: "${entry.description}". Please check it on Colours & Prints.`,
    },
  }).catch((e: unknown) => console.warn("[colour-print] notify failed:", e));
}

// Make sure `name` is on the list; if not, describe it with AI, add it as
// pending and notify Jani. Returns the entry (existing or new) or null.
let ensureChain: Promise<unknown> = Promise.resolve();
export function ensureColourPrint(args: { name: string; productName: string; imageUrl: string; description: string }): Promise<ColourPrintEntry | null> {
  const run = async () => {
    const name = args.name.trim();
    if (!name || name.length > 60) return null;
    const list = await loadColourPrints();
    const hit = list.find((e) => sameName(e.name, name));
    if (hit) return hit;
    const ai = await aiDescribe(name, args.productName, args.imageUrl, args.description);
    if (!ai) return null;
    const entry: ColourPrintEntry = { name, kind: ai.kind, description: ai.description, status: "pending", source: "auto", createdAt: new Date().toISOString(), productName: args.productName, imageUrl: /^https?:/.test(args.imageUrl) ? args.imageUrl : undefined };
    const fresh = await loadColourPrints();
    if (fresh.some((e) => sameName(e.name, name))) return fresh.find((e) => sameName(e.name, name)) ?? null;
    await saveColourPrints([...fresh, entry]);
    await notifyReviewer(entry);
    return entry;
  };
  // One at a time so two editors can't add the same name twice.
  const p = ensureChain.then(run, run);
  ensureChain = p.catch(() => null);
  return p;
}
