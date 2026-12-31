// "Set your own password" (Koku 1 Jan 2027). Opened from a personal link made in
// Settings → Users. The link itself is the key: it works for 3 days and stops
// working as soon as a password is set. Nobody else ever sees the password.
import bcrypt from "bcryptjs";
import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import { Form, useActionData, useLoaderData, useNavigation } from "react-router";
import prisma from "../db.server";
import { portalLoginCookie, userFromPasswordLink } from "../portal-auth.server";
import { PORTAL_USERS_KEY } from "../portal-messages.server";

type StoredUser = { id: string; name: string; email?: string; passwordHash: string; active?: boolean };
const MIN = 8;

export function headers() {
  return { "Cache-Control": "no-store", "Referrer-Policy": "no-referrer" };
}
export function meta() {
  return [{ title: "Set your password" }, { name: "robots", content: "noindex" }];
}

export async function loader({ params }: LoaderFunctionArgs) {
  const row = await prisma.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
  const users = Array.isArray(row?.value) ? (row!.value as unknown as StoredUser[]) : [];
  const user = userFromPasswordLink(params.token ?? "", users);
  return user ? { name: user.name, email: user.email ?? "" } : { name: "", email: "" };
}

export async function action({ request, params }: ActionFunctionArgs) {
  const form = await request.formData();
  const password = String(form.get("password") ?? "");
  if (password.length < MIN) return { error: "short" as const };
  if (new TextEncoder().encode(password).length > 72) return { error: "long" as const };
  if (password !== String(form.get("again") ?? "")) return { error: "different" as const };
  const passwordHash = await bcrypt.hash(password, 10);
  const user = await prisma.$transaction(async (tx: typeof prisma) => {
    await tx.$queryRaw`SELECT "key" FROM "PortalSetting" WHERE "key" = ${PORTAL_USERS_KEY} FOR UPDATE`;
    const row = await tx.portalSetting.findUnique({ where: { key: PORTAL_USERS_KEY }, select: { value: true } });
    const users = Array.isArray(row?.value) ? (row!.value as unknown as StoredUser[]) : [];
    const found = userFromPasswordLink(params.token ?? "", users);
    if (!found) return null;
    await tx.portalSetting.update({
      where: { key: PORTAL_USERS_KEY },
      data: { value: users.map((u) => (u.id === found.id ? { ...u, passwordHash } : u)) as unknown as object },
    });
    return { id: found.id, passwordHash };
  });
  if (!user) return { error: "link" as const };
  return new Response(null, { status: 303, headers: { Location: "/portal", "Set-Cookie": portalLoginCookie(user) } });
}

const ERR = {
  short: ["Password कम से कम 8 अक्षर का रखो।", "Use at least 8 characters."],
  long: ["Password बहुत लंबा है।", "That password is too long."],
  different: ["दोनों password एक जैसे नहीं हैं।", "The two passwords are not the same."],
  link: ["ये link अब नहीं चलता। नया link माँगो।", "This link no longer works. Ask for a new one."],
} as const;

export default function SetPassword() {
  const { name, email } = useLoaderData<typeof loader>();
  const result = useActionData<typeof action>() as { error?: keyof typeof ERR } | undefined;
  const busy = useNavigation().state !== "idle";
  const err = !name ? ERR.link : result?.error ? ERR[result.error] : null;
  const input: React.CSSProperties = { width: "100%", boxSizing: "border-box", fontSize: 16, padding: "12px", border: "1px solid #94a3b8", borderRadius: 8, marginTop: 6 };
  const label: React.CSSProperties = { display: "block", fontSize: 15, fontWeight: 700, marginTop: 16 };
  return (
    <main style={{ minHeight: "100vh", boxSizing: "border-box", padding: 16, background: "#f1f5f9", color: "#111827", fontFamily: "system-ui, -apple-system, sans-serif", display: "grid", placeItems: "center" }}>
      <div style={{ width: "100%", maxWidth: 420, boxSizing: "border-box", background: "#fff", borderRadius: 12, padding: 24, border: "1px solid #e2e8f0" }}>
        <h1 style={{ margin: 0, fontSize: 22 }}>{name ? `नमस्ते, ${name}` : "Production Portal"}</h1>
        {name ? (
          <p style={{ margin: "6px 0 0", fontSize: 15, lineHeight: 1.5, color: "#475569" }}>अपना password खुद बनाओ। इसे किसी को मत बताना।<br />Choose your own password. Do not share it.</p>
        ) : null}
        {err ? <div role="alert" style={{ marginTop: 14, padding: "10px 12px", borderRadius: 8, background: "#fef2f2", color: "#b91c1c", fontSize: 15, lineHeight: 1.45 }}>{err[0]}<br />{err[1]}</div> : null}
        {name ? (
          <Form method="post">
            <label style={label}>Email (इसी से login होगा)
              <input name="username" value={email} readOnly autoComplete="username" style={{ ...input, background: "#f8fafc" }} />
            </label>
            <label style={label}>नया password / New password
              <input name="password" type="password" required minLength={MIN} autoComplete="new-password" style={input} />
            </label>
            <label style={label}>फिर से वही password / Same again
              <input name="again" type="password" required minLength={MIN} autoComplete="new-password" style={input} />
            </label>
            <button type="submit" disabled={busy} style={{ width: "100%", marginTop: 20, padding: 14, border: "none", borderRadius: 8, background: "#0f766e", color: "#fff", fontSize: 16, fontWeight: 700, cursor: "pointer" }}>{busy ? "Save हो रहा है…" : "Save करो और login करो"}</button>
          </Form>
        ) : null}
      </div>
    </main>
  );
}
