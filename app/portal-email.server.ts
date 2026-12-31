/**
 * Sends the portal's own emails (forgotten passwords) through Resend.
 * Off until RESEND_API_KEY and PORTAL_EMAIL_FROM are set in Railway.
 */
export function portalEmailReady(): boolean {
  return Boolean(process.env.RESEND_API_KEY && process.env.PORTAL_EMAIL_FROM && process.env.SHOPIFY_APP_URL);
}

export async function sendPortalEmail(to: string, subject: string, text: string): Promise<void> {
  const res = await fetch(`${process.env.RESEND_API_URL || "https://api.resend.com"}/emails`, {
    method: "POST",
    headers: { Authorization: `Bearer ${process.env.RESEND_API_KEY}`, "Content-Type": "application/json", "User-Agent": "production-portal" },
    body: JSON.stringify({ from: process.env.PORTAL_EMAIL_FROM, to: [to], subject, text }),
    signal: AbortSignal.timeout(15_000),
  });
  // Never log the text: it holds the personal link.
  if (!res.ok) throw new Error(`email service answered ${res.status}: ${(await res.text()).slice(0, 200)}`);
}

/** At most `max` uses of one key in `windowMs`. In memory: the portal runs as one server. */
const seen = new Map<string, number[]>();
export function allowed(key: string, max: number, windowMs: number, now = Date.now()): boolean {
  if (seen.size > 5000) seen.clear();
  const recent = (seen.get(key) ?? []).filter((t) => now - t < windowMs);
  const ok = recent.length < max;
  if (ok) recent.push(now);
  seen.set(key, recent);
  return ok;
}
