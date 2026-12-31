import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import prisma from "../db.server";

// Style names from Product Information (FO → 📊 Styles groups products by
// these). Reads only the names via jsonb — the blob carries big images.
const PRODUCT_INFO_KEY = "production-portal-product-info-v2";

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const rows = await prisma.$queryRawUnsafe<Array<{ names: unknown }>>(
    `SELECT (SELECT jsonb_agg(s->'name') FROM jsonb_array_elements(value->'categories') cat, jsonb_array_elements(cat->'styles') s) AS names
       FROM "PortalSetting" WHERE key = $1`,
    PRODUCT_INFO_KEY,
  ).catch(() => []);
  const names = (Array.isArray(rows[0]?.names) ? rows[0].names : []).map((n) => String(n ?? "").trim()).filter(Boolean);
  return Response.json({ ok: true, names: Array.from(new Set(names)) });
};
