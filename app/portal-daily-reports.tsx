import { useEffect, useMemo, useState } from "react";

// Daily Reports page (Koku 21 Dec 2026). Heads write one report a day;
// Koku / Girish (accounts with "Can see daily reports" ticked) read them all.
// Data lives behind /api/daily-reports.

type Field = "done" | "team" | "masters" | "myWork" | "stuck" | "portal" | "fabric" | "tomorrow" | "ideas";
type Report = { id: string; userId: string; userName: string; date: string; at: string; createdAt: string; fields: Partial<Record<Field, string>> };
type Me = { id: string; name: string; canSend: boolean; canSeeAll: boolean };

const FIELDS: Array<{ id: Field; title: string; hint: string }> = [
  { id: "done", title: "आज टीम ने क्या पूरा किया", hint: "कुल कितने पीस — हर ऑर्डर अलग नहीं, बस टोटल" },
  { id: "team", title: "टीम में किसने क्या किया", hint: "हर एक का एक लाइन में" },
  { id: "masters", title: "मास्टरों और स्टाफ के साथ काम कैसा रहा", hint: "क्या समझाया, समझ आया या नहीं, कोई शिकायत या दिक्कत" },
  { id: "myWork", title: "आज मैंने हेड के तौर पर क्या किया", hint: "किसको क्या काम दिया, क्या पहले करवाया और क्यों" },
  { id: "stuck", title: "क्या अटका और कैसे सुलझाया", hint: "जो नहीं सुलझा, वो भी लिखो" },
  { id: "portal", title: "पोर्टल में क्या दिक्कत आई", hint: "कुछ गलत दिखा, बटन समझ नहीं आया, एंट्री छूटी" },
  { id: "fabric", title: "फैब्रिक (अगर आपके काम में है)", hint: "फॉलो-अप किया, एंट्री हो गई — अलग हिसाब नहीं" },
  { id: "tomorrow", title: "कल का प्लान", hint: "कल क्या पहले होगा, किस चीज़ की ज़रूरत है" },
  { id: "ideas", title: "सुझाव", hint: "काम आसान या तेज़ करने का कोई तरीका" },
];

function prettyDate(d: string) {
  const dt = new Date(`${d}T00:00:00`);
  return dt.toLocaleDateString("en-AU", { weekday: "short", day: "numeric", month: "short", year: "numeric" });
}
function prettyTime(iso: string) {
  try {
    return new Date(iso).toLocaleTimeString("en-IN", { timeZone: "Asia/Kolkata", hour: "numeric", minute: "2-digit" }) + " India";
  } catch { return ""; }
}

const card: React.CSSProperties = { background: "#fff", border: "1px solid #e5e7eb", borderRadius: 10, padding: 16 };

function ReportView({ r, showName }: { r: Report; showName: boolean }) {
  const rows = FIELDS.filter((f) => (r.fields[f.id] ?? "").trim());
  return (
    <div style={{ ...card, display: "flex", flexDirection: "column", gap: 10 }}>
      <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap" }}>
        {showName && <span style={{ fontWeight: 700, fontSize: 15, color: "#0f766e" }}>{r.userName}</span>}
        <span style={{ fontWeight: 600, fontSize: 13, color: "#374151" }}>{prettyDate(r.date)}</span>
        <span style={{ fontSize: 12, color: "#9ca3af" }}>sent {prettyTime(r.at)}</span>
      </div>
      {rows.map((f) => (
        <div key={f.id}>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#6b7280" }}>{f.title}</div>
          <div style={{ fontSize: 14, color: "#111827", whiteSpace: "pre-wrap", marginTop: 2 }}>{r.fields[f.id]}</div>
        </div>
      ))}
    </div>
  );
}

export function DailyReportsPage() {
  const [data, setData] = useState<{ reports: Report[]; today: string; me: Me } | null>(null);
  const [error, setError] = useState("");
  const [draft, setDraft] = useState<Partial<Record<Field, string>>>({});
  const [saving, setSaving] = useState(false);
  const [savedMsg, setSavedMsg] = useState("");
  const [who, setWho] = useState("all");

  const load = async () => {
    try {
      const res = await fetch("/api/daily-reports", { credentials: "same-origin" });
      const j = await res.json();
      if (!res.ok) { setError(j.error || "Could not load reports"); return; }
      setData(j);
      const mine = (j.reports as Report[]).find((r) => r.userId === j.me.id && r.date === j.today);
      if (mine) setDraft(mine.fields);
    } catch { setError("Could not load reports"); }
  };
  useEffect(() => { load(); }, []);

  const myToday = data ? data.reports.find((r) => r.userId === data.me.id && r.date === data.today) : undefined;
  const heads = useMemo(() => {
    const m = new Map<string, string>();
    for (const r of data?.reports ?? []) m.set(r.userId, r.userName);
    return Array.from(m.entries()).sort((a, b) => a[1].localeCompare(b[1]));
  }, [data]);
  const shown = (data?.reports ?? []).filter((r) => who === "all" || r.userId === who);
  const byDate = useMemo(() => {
    const m = new Map<string, Report[]>();
    for (const r of shown) { const a = m.get(r.date) ?? []; a.push(r); m.set(r.date, a); }
    return Array.from(m.entries());
  }, [shown]);

  const submit = async () => {
    setSaving(true); setSavedMsg("");
    const fd = new FormData();
    for (const f of FIELDS) fd.set(f.id, draft[f.id] ?? "");
    try {
      const res = await fetch("/api/daily-reports", { method: "POST", body: fd, credentials: "same-origin" });
      const j = await res.json();
      if (!res.ok) { setSavedMsg(`⚠️ ${j.error || "Could not send"}`); }
      else { setSavedMsg(j.updated ? "✓ रिपोर्ट अपडेट हो गई" : "✓ रिपोर्ट भेज दी गई"); await load(); }
    } catch { setSavedMsg("⚠️ Could not send — check internet and try again"); }
    setSaving(false);
  };

  if (error) return <div style={{ ...card, color: "#b91c1c" }}>{error}</div>;
  if (!data) return <div style={{ padding: 20, color: "#6b7280" }}>Loading…</div>;

  const filled = FIELDS.some((f) => (draft[f.id] ?? "").trim());
  return (
    <div style={{ maxWidth: 860, margin: "0 auto", width: "100%", display: "flex", flexDirection: "column", gap: 16, paddingBottom: 40 }}>
      {data.me.canSend && (
        <div style={{ ...card, display: "flex", flexDirection: "column", gap: 12 }}>
          <div>
            <div style={{ fontSize: 17, fontWeight: 700 }}>आज की रिपोर्ट — {prettyDate(data.today)}</div>
            <div style={{ fontSize: 13, color: "#6b7280", marginTop: 4 }}>
              रिपोर्ट Koku और Girish को जाएगी। जिस point में आज कुछ बताने को नहीं है, उसे खाली छोड़ दो।
              {myToday ? " आज की रिपोर्ट भेजी जा चुकी है — बदलकर दोबारा भेज सकते हो।" : ""}
            </div>
          </div>
          {FIELDS.map((f) => (
            <label key={f.id} style={{ display: "flex", flexDirection: "column", gap: 4 }}>
              <span style={{ fontSize: 14, fontWeight: 700, color: "#111827" }}>{f.title}</span>
              <span style={{ fontSize: 12, color: "#9ca3af" }}>{f.hint}</span>
              <textarea
                value={draft[f.id] ?? ""}
                onChange={(e) => { setSavedMsg(""); setDraft((d) => ({ ...d, [f.id]: e.target.value })); }}
                rows={2}
                style={{ fontSize: 14, padding: 8, border: "1px solid #d1d5db", borderRadius: 8, resize: "vertical", fontFamily: "inherit" }}
              />
            </label>
          ))}
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <button
              type="button"
              disabled={saving || !filled}
              onClick={submit}
              style={{ background: filled ? "#0f766e" : "#9ca3af", color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", fontSize: 15, fontWeight: 700, cursor: filled ? "pointer" : "default" }}
            >
              {saving ? "Sending…" : myToday ? "Update report" : "Send report"}
            </button>
            {savedMsg && <span style={{ fontSize: 14, fontWeight: 600, color: savedMsg.startsWith("✓") ? "#15803d" : "#b91c1c" }}>{savedMsg}</span>}
          </div>
        </div>
      )}

      <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
        <div style={{ fontSize: 16, fontWeight: 700 }}>{data.me.canSeeAll ? "All reports" : "My past reports"}</div>
        {data.me.canSeeAll && heads.length > 1 && (
          <select value={who} onChange={(e) => setWho(e.target.value)} style={{ fontSize: 13, padding: "4px 8px", borderRadius: 6, border: "1px solid #d1d5db" }}>
            <option value="all">All heads</option>
            {heads.map(([id, name]) => <option key={id} value={id}>{name}</option>)}
          </select>
        )}
      </div>
      {byDate.length === 0 && <div style={{ ...card, color: "#6b7280" }}>No reports yet.</div>}
      {byDate.map(([date, list]) => (
        <div key={date} style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          <div style={{ fontSize: 13, fontWeight: 700, color: "#6b7280", textTransform: "uppercase", letterSpacing: 0.4 }}>{prettyDate(date)}</div>
          {list.map((r) => <ReportView key={r.id} r={r} showName={data.me.canSeeAll} />)}
        </div>
      ))}
    </div>
  );
}
