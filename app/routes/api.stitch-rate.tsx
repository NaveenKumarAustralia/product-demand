import type { LoaderFunctionArgs } from "react-router";
import { denyUnlessPortalLogin } from "../portal-auth.server";
import { stitchRatesForTitle } from "../stitch-rate.server";

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const denied = await denyUnlessPortalLogin(request);
  if (denied) return denied;
  const title = new URL(request.url).searchParams.get("title") ?? "";
  return Response.json({ ok: true, ...(await stitchRatesForTitle(title)) });
};
