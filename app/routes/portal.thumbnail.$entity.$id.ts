import type { LoaderFunctionArgs } from "react-router";
import prisma from "../db.server";
import { requirePortalDesignImageAccess } from "../mcp/portal-session.server.mjs";

// Serves a single thumbnail (or first image) as a real binary image response
// with long-lived cache headers. Cards reference this via <img src=...> so the
// browser can cache, decode, and load thumbnails in parallel via HTTP/2.
//
// URL form: /portal/thumbnail/vision/123 or /portal/thumbnail/sample/456
// A `?v=<timestamp>` cache-buster is appended by the client so an updated
// thumbnail invalidates the cache.
export async function loader({ params, request }: LoaderFunctionArgs) {
  const entity = params.entity;
  const id = Number(params.id);
  if (!id || (entity !== "vision" && entity !== "visionV2" && entity !== "sample" && entity !== "collection" && entity !== "photoshoot")) {
    return new Response("Not found", { status: 404 });
  }
  const protectedDesign = entity === "vision" || entity === "visionV2" || entity === "sample";
  if (protectedDesign) await requirePortalDesignImageAccess(prisma, request, process.env.PORTAL_SESSION_SECRET, entity);
  // Collection and photoshoot access are reviewed separately because of cross-page callers.
  // ?size=full serves the higher-resolution stored image (images[0], ~800px)
  // instead of the tiny 240px thumbnail — used by the sample cards to upgrade
  // from a blur-up placeholder to a crisp image once in view.
  const wantsFull = new URL(request.url).searchParams.get("size") === "full";

  let dataUrl: string | null = null;
  try {
    if (entity === "vision") {
      const item = await prisma.visionBoardItem.findUnique({
        where: { id },
        select: { thumbnail: true, images: true },
      });
      if (item) {
        if (item.thumbnail) dataUrl = item.thumbnail;
        else if (Array.isArray(item.images) && item.images.length > 0) {
          const first = (item.images as unknown[])[0];
          if (typeof first === "string") dataUrl = first;
        }
      }
    } else if (entity === "visionV2") {
      const item = await prisma.visionBoardV2Item.findUnique({
        where: { id },
        select: { thumbnail: true, images: true },
      });
      if (item) {
        if (item.thumbnail) dataUrl = item.thumbnail;
        else if (Array.isArray(item.images) && item.images.length > 0) {
          const first = (item.images as unknown[])[0];
          if (typeof first === "string") dataUrl = first;
        }
      }
    } else if (entity === "sample") {
      const it = await prisma.sampleIteration.findUnique({
        where: { id },
        select: { thumbnail: true, images: true },
      });
      if (it) {
        const firstFull = Array.isArray(it.images) && it.images.length > 0 && typeof it.images[0] === "string"
          ? (it.images[0] as string) : null;
        // Full-res request: prefer the stored full image; fall back to the
        // thumbnail. Default request: prefer the small thumbnail; fall back to
        // the full image (older rows without a generated thumbnail).
        dataUrl = wantsFull ? (firstFull ?? it.thumbnail) : (it.thumbnail ?? firstFull);
      }
    } else if (entity === "photoshoot") {
      const ps = await prisma.photoShoot.findUnique({
        where: { id },
        select: { thumbnail: true },
      });
      if (ps?.thumbnail) dataUrl = ps.thumbnail;
    } else {
      // collection
      const c = await prisma.collection.findUnique({
        where: { id },
        select: { thumbnail: true },
      });
      if (c?.thumbnail) dataUrl = c.thumbnail;
    }
  } catch {
    return new Response("Lookup failed", { status: 500 });
  }

  if (!dataUrl) return new Response("No image", { status: 404 });

  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return new Response("Invalid image data", { status: 500 });
  const mimeType = match[1];
  const base64 = match[2];

  let binary: Buffer;
  try {
    binary = Buffer.from(base64, "base64");
  } catch {
    return new Response("Decode failed", { status: 500 });
  }

  // Private design thumbnails require current grants on every request.
  // Preserve the existing collection/photoshoot cache behavior until their scope is mapped.
  return new Response(binary, {
    status: 200,
    headers: {
      "Content-Type": mimeType,
      "Cache-Control": protectedDesign ? "private, no-store" : "private, max-age=31536000, immutable",
      ...(protectedDesign ? { "X-Content-Type-Options": "nosniff" } : {}),
      "Content-Length": String(binary.byteLength),
    },
  });
}
