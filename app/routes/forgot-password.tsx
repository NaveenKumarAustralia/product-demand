// "Forgot password?" (Koku 1 Jan 2027): type your email, get a link that works
// for one hour. The answer is the same whether or not the email is known, so
// this page cannot be used to find out who has an account.
import type { ActionFunctionArgs } from "react-router";
import { Form, useActionData, useLoaderData, useNavigation } from "react-router";
import prisma from "../db.server";
import { passwordLinkToken } from "../portal-auth.server";
import { allowed, portalEmailReady, sendPortalEmail } from "../portal-email.server";
import { PORTAL_USERS_KEY } from "../portal-messages.server";

type StoredUser = { id: string; name: string; email?: string; passwordHash: string; active?: boolean };

export function meta() {
  return [{ title: "Forgot password" }, { name: "robots", content: "noindex" }];
}
export async function loader() {
  return { ready: portalEmailReady() };
}

async function sendLink(email: string) {
  const row = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
  const users = Array.isArray(row?.value) ? (row!.value as unknown as StoredUser[]) : [];
  const user = users.find((u) => u?.active !== false && u?.passwordHash && String(u?.email ?? "").trim().toLowerCase() === email);
  if (!user) return;
  // The address comes from our own setting, never from the request.
  const base = String(process.env.SHOPIFY_APP_URL).replace(/\/+$/, "");
  const link = `${base}/set-password/${passwordLinkToken(user, Date.now(), 60 * 60)}`;
  await sendPortalEmail(email, "Production Portal: नया password / new password",
    `नमस्ते ${user.name},\n\nनया password यहाँ बनाओ। Link 1 घंटा चलेगा, और एक ही बार:\nSet a new password here. The link works for 1 hour, once:\n\n${link}\n\nतुमने नहीं माँगा तो इसे छोड़ दो, password वही रहेगा।\nIf you did not ask for this, ignore it. Your password stays the same.`);
}

export async function action({ request }: ActionFunctionArgs) {
  if (!portalEmailReady()) return { sent: false };
  const email = String((await request.formData()).get("email") ?? "").trim().toLowerCase().slice(0, 200);
  const ip = request.headers.get("x-real-ip") || request.headers.get("x-forwarded-for")?.split(",")[0]?.trim() || "?";
  if (email.includes("@") && allowed(`ip:${ip}`, 20, 3600_000) && allowed(`to:${email}`, 3, 3600_000) && allowed("all", 60, 86400_000)) {
    // Not awaited: the reply must take the same time for a known and an unknown email.
    void sendLink(email).catch((e) => console.error("[forgot password] email not sent:", e instanceof Error ? e.message : e));
  }
  return { sent: true };
}

export default function ForgotPassword() {
  const { ready } = useLoaderData<typeof loader>();
  const result = useActionData<typeof action>();
  const busy = useNavigation().state !== "idle";
  const p: React.CSSProperties = { margin: "10px 0 0", fontSize: 15, lineHeight: 1.5, color: "#475569" };
  return (
    <main style={{ minHeight: "100vh", boxSizing: "border-box", padding: 16, background: "#f1f5f9", color: "#111827", fontFamily: "system-ui, -apple-system, sans-serif", display: "grid", placeItems: "center" }}>
      <div style={{ width: "100%", maxWidth: 420, boxSizing: "border-box", background: "#fff", borderRadius: 12, padding: 24, border: "1px solid #e2e8f0" }}>
        <h1 style={{ margin: 0, fontSize: 22 }}>Password भूल गए?</h1>
        {!ready ? (
          <p style={p}>Koku से नया password link माँगो।<br />Ask Koku for a new password link.</p>
        ) : result?.sent ? (
          <p role="status" style={p}>अगर ये email portal में है, तो link भेज दिया है। Inbox और Spam दोनों देखो। 5 मिनट में न आए तो Koku को बताओ।<br /><br />If this email is in the portal, a link is on its way. Check your inbox and spam. If nothing comes in 5 minutes, tell Koku.</p>
        ) : (
          <Form method="post">
            <p style={p}>अपना email लिखो। नया password बनाने का link उसी पर आएगा।<br />Type your email. The link to set a new password goes there.</p>
            <label style={{ display: "block", fontSize: 15, fontWeight: 700, marginTop: 16 }}>Email
              <input name="email" type="email" required autoComplete="username" style={{ width: "100%", boxSizing: "border-box", fontSize: 16, padding: 12, border: "1px solid #94a3b8", borderRadius: 8, marginTop: 6 }} />
            </label>
            <button type="submit" disabled={busy} style={{ width: "100%", marginTop: 20, padding: 14, border: "none", borderRadius: 8, background: "#0f766e", color: "#fff", fontSize: 16, fontWeight: 700, cursor: "pointer" }}>{busy ? "भेज रहे हैं…" : "Link भेजो / Send link"}</button>
          </Form>
        )}
        <a href="/portal" style={{ display: "inline-block", marginTop: 18, padding: "6px 0", color: "#0f766e", fontSize: 15, fontWeight: 600 }}>← Login</a>
      </div>
    </main>
  );
}
