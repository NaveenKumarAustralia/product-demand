import type { ActionFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import { loadColourPrints } from "../colour-print.server";

// AI image ALT TEXT generation for Collections images. Sends the image to the
// Anthropic Messages API (vision) and returns concise ecommerce alt text.
// POST form fields:
//   image        = a data URL (data:image/...;base64,....) — the image to describe
//   productName  = optional product/style name for context
// Returns { ok: true, text } or { ok: false, error }.

const MODEL = process.env.ANTHROPIC_MODEL || "claude-sonnet-5";
const ALLOWED_MEDIA = new Set(["image/jpeg", "image/png", "image/gif", "image/webp"]);

export const action = async ({ request }: ActionFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return Response.json({ ok: false, error: "AI isn't configured (missing ANTHROPIC_API_KEY)." });

  const form = await request.formData();
  const image = String(form.get("image") ?? "").trim();
  const productName = String(form.get("productName") ?? "").trim();
  // Optional product context (sent by the sheet's auto-fill; the manual button
  // sends only the name) — used for Kat's alt-text rules below.
  const descriptionHtml = String(form.get("description") ?? "");
  const productType = String(form.get("productType") ?? "").trim();
  const fabric = String(form.get("fabric") ?? "").trim();
  // SEO-written image file name (e.g. "aria-top-nila-blue-folk-floral-cotton-
  // relaxed-fit-top-…_70.jpg") — the team already puts colour, fabric and
  // features in it, so it's a primary source.
  const fileName = String(form.get("fileName") ?? "").trim();
  const fileWords = fileName.replace(/\?.*$/, "").replace(/^.*\//, "").replace(/\.[a-z0-9]+$/i, "")
    .replace(/_[0-9a-f]{8}-[0-9a-f-]{20,}$/i, "").replace(/[_-]+/g, " ").replace(/\b(karma east|womens)\b/gi, " ").replace(/\s+/g, " ").trim();

  const m = image.match(/^data:([^;]+);base64,(.+)$/s);
  if (!m) return Response.json({ ok: false, error: "No image (expected a base64 data URL)." });
  const mediaType = m[1].toLowerCase();
  const data = m[2];
  if (!ALLOWED_MEDIA.has(mediaType)) return Response.json({ ok: false, error: `Unsupported image type: ${mediaType}` });

  // Plain-words colour/print from the Colours & Prints list: the entry whose
  // name ends the product name ("Frankie Dress Nila" → "Nila").
  const nameLc = productName.toLowerCase();
  const cp = nameLc ? (await loadColourPrints().catch(() => [])).filter((e) => nameLc.endsWith(" " + e.name.toLowerCase()) || nameLc === e.name.toLowerCase()).sort((a, b) => b.name.length - a.name.length)[0] : undefined;
  const descText = descriptionHtml.replace(/<[^>]*>/g, " ").replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/\s+/g, " ").trim().slice(0, 1500);
  const isCorduroy = /corduroy/i.test(`${productName} ${productType} ${fabric}`);
  const isCotton = isCorduroy || /cotton/i.test(fabric) || /100\s*%\s*cotton/i.test(descText);

  // Karma East alt-text rules (from Kat).
  const system = [
    "You write ALT TEXT for fashion product photos on the Karma East online store.",
    "Rules:",
    "- Name the garment type plainly (e.g. corduroy pants, midi dress, collared top).",
    "- Always give the colour/print in plain words a shopper would search (e.g. 'chocolate brown', 'white base with a blue floral print'). Never use the brand's own colour/print name on its own (e.g. not just 'Ganache' or 'Nila').",
    "- If the product is cotton, always say '100% cotton'.",
    "- Mention key features that show or are in the description: pockets, lining, collar, sleeve length, length (midi/maxi), buttons. All corduroy pants have pockets.",
    "- The image file name and the product description are written by the team and are the best sources for colour, fabric and features — use their wording; the photo tells you the view and what's visible.",
    "- Say how it's shown when useful (on a model, back view, flat lay, close-up of the print).",
    "- 125 characters max. No quotes, no 'image of' / 'photo of', no marketing words. Output only the alt text.",
  ].join("\n");
  const facts = [
    productName && `Product: ${productName}`,
    productType && `Product type: ${productType}`,
    cp && `${cp.kind === "colour" ? "Colour" : "Print"} "${cp.name}" in plain words: ${cp.description}`,
    isCotton ? "Fabric: 100% cotton" : fabric ? `Fabric: ${fabric}` : "",
    fileWords && `Image file name (SEO keywords written by the team — use them): ${fileWords}`,
    descText && `Description: ${descText}`,
  ].filter(Boolean).join("\n");
  const user = `Write alt text for this product image.\n${facts}`;

  try {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json" },
      body: JSON.stringify({
        model: MODEL,
        max_tokens: 120,
        system,
        messages: [{
          role: "user",
          content: [
            { type: "image", source: { type: "base64", media_type: mediaType, data } },
            { type: "text", text: user },
          ],
        }],
      }),
    });
    if (!res.ok) {
      const detail = await res.text().catch(() => "");
      return Response.json({ ok: false, error: `AI request failed (${res.status}). ${detail.slice(0, 200)}` });
    }
    const json = await res.json() as { content?: Array<{ type?: string; text?: string }> };
    const text = (json.content ?? []).filter((c) => c.type === "text").map((c) => c.text ?? "").join("").trim().replace(/^["']|["']$/g, "");
    if (!text) return Response.json({ ok: false, error: "AI returned no text." });
    return Response.json({ ok: true, text });
  } catch (e) {
    return Response.json({ ok: false, error: (e as Error).message || "AI request errored." });
  }
};
