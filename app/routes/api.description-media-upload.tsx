import type { ActionFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePreorderPortalUser } from "../preorder/preorder-portal-auth.server";

// Upload an image or video for a product DESCRIPTION into Shopify Files and
// return its public Shopify CDN URL, so the <img>/<video> inserted in the
// description shows the same on the storefront after "Update in Shopify".
//   POST /api/description-media-upload   (multipart: file)
//   → { ok, url, kind: "image" | "video" }
const API_VERSION = "2025-10";
const IMAGE_MAX = 20 * 1024 * 1024;  // 20 MB
const VIDEO_MAX = 100 * 1024 * 1024; // 100 MB

async function gql(shop: string, token: string, query: string, variables: Record<string, unknown>) {
  const res = await fetch(`https://${shop}/admin/api/${API_VERSION}/graphql.json`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Shopify-Access-Token": token },
    body: JSON.stringify({ query, variables }),
  });
  if (!res.ok) throw new Error(`Shopify HTTP ${res.status}`);
  return res.json() as Promise<any>;
}

export const action = async ({ request }: ActionFunctionArgs) => {
  await requirePreorderPortalUser(request);
  const form = await request.formData();
  const file = form.get("file");
  if (!(file instanceof File)) return Response.json({ ok: false, error: "No file." }, { status: 400 });
  const mime = file.type || "application/octet-stream";
  const isVideo = mime.startsWith("video/");
  if (!isVideo && !mime.startsWith("image/")) return Response.json({ ok: false, error: "Only images and videos can be added." }, { status: 400 });
  const bytes = Buffer.from(await file.arrayBuffer());
  if (!bytes.length) return Response.json({ ok: false, error: "The file was empty." }, { status: 400 });
  if (bytes.length > (isVideo ? VIDEO_MAX : IMAGE_MAX)) return Response.json({ ok: false, error: isVideo ? "Video is over 100 MB — please trim or compress it." : "Image is over 20 MB." }, { status: 400 });

  // Fallback when Shopify Files can't be used (e.g. the app lacks the
  // write_files permission): keep the bytes in the portal and return its public
  // URL (/portal/collection-image/<key>, served without login).
  const collectionId = Number(form.get("collectionId")) || 0;
  const portalFallback = async (why: string) => {
    console.warn(`[description-media-upload] Shopify Files unavailable (${why}) — using portal URL`);
    const key = crypto.randomUUID();
    try {
      await prisma.$executeRawUnsafe(
        `INSERT INTO "CollectionImage" ("key", "collectionId", "mimeType", "bytes", "createdAt") VALUES ($1, $2, $3, $4, NOW())`,
        key, collectionId, mime, bytes,
      );
    } catch (e) {
      console.warn("[description-media-upload] portal fallback insert failed:", e);
      return Response.json({ ok: false, error: "Upload failed. Try again." }, { status: 500 });
    }
    const origin = new URL(request.url).origin.replace(/^http:/, "https:");
    return Response.json({ ok: true, url: `${origin}/portal/collection-image/${key}`, kind: isVideo ? "video" : "image", host: "portal" });
  };

  const session = await prisma.session.findFirst({ where: { accessToken: { not: "" } }, orderBy: { isOnline: "asc" } }).catch(() => null);
  if (!session?.shop || !session.accessToken) return portalFallback("no session");
  const { shop, accessToken } = session;
  const filename = (file.name || (isVideo ? "description-video.mp4" : "description-image.jpg")).replace(/[^a-zA-Z0-9._-]+/g, "-");

  try {
    // 1) Staged upload target.
    const staged = await gql(shop, accessToken, `
      mutation DescStage($input: [StagedUploadInput!]!) {
        stagedUploadsCreate(input: $input) {
          stagedTargets { url resourceUrl parameters { name value } }
          userErrors { field message }
        }
      }
    `, { input: [{ filename, mimeType: mime, httpMethod: "POST", resource: isVideo ? "VIDEO" : "IMAGE", fileSize: String(bytes.length) }] });
    const target = staged?.data?.stagedUploadsCreate?.stagedTargets?.[0];
    if (!target?.url || !target?.resourceUrl) return portalFallback(JSON.stringify(staged?.errors ?? staged?.data?.stagedUploadsCreate?.userErrors ?? "no target"));

    // 2) Send the bytes.
    const fd = new FormData();
    for (const p of (target.parameters ?? []) as Array<{ name: string; value: string }>) fd.append(p.name, p.value);
    fd.append("file", new Blob([new Uint8Array(bytes)], { type: mime }), filename);
    const up = await fetch(String(target.url), { method: "POST", body: fd });
    if (!up.ok) return portalFallback(`staged POST ${up.status}`);

    // 3) Register it as a Shopify File.
    const created = await gql(shop, accessToken, `
      mutation DescFileCreate($files: [FileCreateInput!]!) {
        fileCreate(files: $files) { files { id fileStatus } userErrors { field message } }
      }
    `, { files: [{ originalSource: target.resourceUrl, contentType: isVideo ? "VIDEO" : "IMAGE", alt: filename }] });
    const ue = created?.data?.fileCreate?.userErrors ?? [];
    const id = created?.data?.fileCreate?.files?.[0]?.id;
    if (ue.length || !id) return portalFallback(JSON.stringify(created?.errors ?? ue));

    // 4) Wait until Shopify has processed it and gives us a CDN URL.
    const deadline = Date.now() + (isVideo ? 90_000 : 30_000);
    while (Date.now() < deadline) {
      await new Promise((r) => setTimeout(r, 2000));
      const n = await gql(shop, accessToken, `
        query DescFile($id: ID!) {
          node(id: $id) {
            ... on MediaImage { fileStatus image { url } }
            ... on Video { fileStatus sources { url mimeType } }
          }
        }
      `, { id }).catch(() => null);
      const node = n?.data?.node;
      if (!node) continue;
      if (node.fileStatus === "FAILED") return Response.json({ ok: false, error: "Shopify couldn't process this file." }, { status: 502 });
      if (!isVideo && node.image?.url) return Response.json({ ok: true, url: String(node.image.url), kind: "image", host: "shopify" });
      if (isVideo) {
        const src = (node.sources ?? []).find((s: { mimeType?: string }) => String(s?.mimeType ?? "").includes("mp4")) ?? node.sources?.[0];
        if (node.fileStatus === "READY" && src?.url) return Response.json({ ok: true, url: String(src.url), kind: "video", host: "shopify" });
      }
    }
    return Response.json({ ok: false, error: "Shopify is still processing the file — try again in a minute (it's in Shopify → Content → Files)." }, { status: 504 });
  } catch (e) {
    return portalFallback(e instanceof Error ? e.message : String(e));
  }
};
