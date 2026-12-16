import type { LoaderFunctionArgs } from "react-router";
import { stitchRatesForTitle } from "../stitch-rate.server";

export const loader = async ({ request }: LoaderFunctionArgs) => {
  const title = new URL(request.url).searchParams.get("title") ?? "";
  return Response.json({ ok: true, ...(await stitchRatesForTitle(title)) });
};
