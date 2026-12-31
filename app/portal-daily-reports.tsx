import { Fragment, useEffect, useMemo, useRef, useState } from "react";
import { ExtraList, ExtraWorkForm, type Extra } from "./portal-extra-work";

// Daily Reports page (Koku 21 Dec 2026). Heads write one report a day;
// Koku / Girish (accounts with "Can see everyone's Daily Reports" ticked) read them all.
// Each head gets their own preset points (Settings → Users, one per line) and can
// add their own extra points too ("+ अपनी बात जोड़ो"). Data: /api/daily-reports.

type Answer = { q: string; a: string; own?: boolean; audio?: string[]; hi?: string; en?: string; qHi?: string; qEn?: string };
type Report = { id: string; userId: string; userName: string; date: string; at: string; createdAt: string; answers?: Answer[] };
type Me = { id: string; name: string; canSend: boolean; canSeeAll: boolean; points: string[] };
type Clip = { id?: string; url: string; data?: string };
type Row = { key: string; q: string; a: string; own: boolean; clips: Clip[] };

function prettyDate(d: string) {
  const dt = new Date(`${d}T00:00:00`);
  return dt.toLocaleDateString("en-AU", { weekday: "short", day: "numeric", month: "short", year: "numeric" });
}
function prettyTime(iso: string) {
  try {
    return new Date(iso).toLocaleTimeString("en-IN", { timeZone: "Asia/Kolkata", hour: "numeric", minute: "2-digit" }) + " India";
  } catch { return ""; }
}
// Koku 22 Dec 2026: हिंदी / English switch at the top (each person's pick is
// remembered on their device) and a 🎤 button on every box to write by speaking.
type Lang = "hi" | "en";
const POINT_EN: Record<string, string> = {
  "आज टीम ने क्या पूरा किया (कुल पीस, हर ऑर्डर अलग नहीं)": "What the team finished today (total pieces, not each order)",
  "टीम में किसने क्या किया": "Who in the team did what",
  "मास्टरों और स्टाफ के साथ काम कैसा रहा": "How work went with the masters and staff",
  "आज मैंने हेड के तौर पर क्या किया": "What I did today as head",
  "क्या अटका और कैसे सुलझाया": "What got stuck and how it was solved",
  "पोर्टल में क्या दिक्कत आई": "Any problem in the portal",
  "कल का प्लान": "Plan for tomorrow",
  "सुझाव": "Suggestions",
};
const T = {
  hi: {
    title: "आज की रिपोर्ट",
    intro: "रिपोर्ट Koku और Girish को जाएगी। जिस point में आज कुछ बताने को नहीं है, उसे खाली छोड़ दो। कुछ और बताना हो तो नीचे \"+ अपनी बात जोड़ो\" दबाओ। 🎤 दबाकर बोलो — बोला हुआ लिख जाएगा और आवाज़ भी report के साथ जाएगी। बोलना खत्म हो तो ⏹ दबाओ।",
    already: " आज की रिपोर्ट भेजी जा चुकी है — बदलकर दोबारा भेज सकते हो।",
    ownPh: "किस बारे में? (जैसे: मशीन, नया स्टाफ…)",
    addOwn: "+ अपनी बात जोड़ो",
    tagHint: "कोई बात ज़रूर पढ़वानी है? उस point के box में @ लिखो और नाम चुनो, या यहाँ नाम दबाओ। उन्हें notification जाएगा:",
    send: "रिपोर्ट भेजो", update: "रिपोर्ट अपडेट करो", sending: "भेज रहे हैं…",
    sent: "✓ रिपोर्ट भेज दी गई", updated: "✓ रिपोर्ट अपडेट हो गई",
    all: "सारी रिपोर्ट", mine: "मेरी पुरानी रिपोर्ट", allHeads: "सारे हेड", none: "अभी कोई रिपोर्ट नहीं।",
    other: "और बात", sentAt: "भेजी", extra: "एक्स्ट्रा काम", notSent: "रिपोर्ट अभी नहीं भेजी, सिर्फ़ एक्स्ट्रा काम लिखा है",
    mic: "बोलकर लिखो", micStop: "रुको", listening: "सुन रहे हैं… बोलो", noMic: "इस browser में बोलकर लिखना नहीं चलता। Chrome में खोलो, या फ़ोन के keyboard वाला 🎤 दबाओ।",
    noMicText: "इस browser में बोला हुआ अपने आप लिखा नहीं जाएगा, पर आवाज़ record होकर report के साथ जाएगी।",
    voice: "आवाज़", removeClip: "हटाओ",
  },
  en: {
    title: "Today's report",
    intro: "The report goes to Koku and Girish. Leave a point empty if there's nothing to say today. To add something else, press \"+ Add your own point\" below. Press 🎤 and speak — your words are written and your voice goes with the report too. Press ⏹ when done.",
    already: " Today's report is already sent — you can change it and send again.",
    ownPh: "About what? (e.g. machine, new staff…)",
    addOwn: "+ Add your own point",
    tagHint: "Need someone to read something? Type @ in that point's box and pick the name, or press a name here. They get a notification:",
    send: "Send report", update: "Update report", sending: "Sending…",
    sent: "✓ Report sent", updated: "✓ Report updated",
    all: "All reports", mine: "My past reports", allHeads: "All heads", none: "No reports yet.",
    other: "Other", sentAt: "sent", extra: "Extra work", notSent: "Report not sent yet, only extra work written",
    mic: "Speak to write", micStop: "Stop", listening: "Listening… speak now", noMic: "Speaking to write doesn't work in this browser. Open it in Chrome, or use the 🎤 on your phone's keyboard.",
    noMicText: "This browser can't turn speech into text, but your voice is recorded and goes with the report.",
    voice: "Voice", removeClip: "Remove",
  },
} as const;
const pointLabel = (q: string, lang: Lang) => (lang === "en" ? POINT_EN[q] ?? q : q);

type SpeechRec = { lang: string; continuous: boolean; interimResults: boolean; start: () => void; stop: () => void; onresult: ((e: { resultIndex: number; results: ArrayLike<ArrayLike<{ transcript: string }> & { isFinal: boolean }> }) => void) | null; onend: (() => void) | null; onerror: (() => void) | null };
function speechCtor(): (new () => SpeechRec) | null {
  if (typeof window === "undefined") return null;
  const w = window as unknown as { SpeechRecognition?: new () => SpeechRec; webkitSpeechRecognition?: new () => SpeechRec };
  return w.SpeechRecognition ?? w.webkitSpeechRecognition ?? null;
}

const audioUrl = (id: string) => `/api/daily-reports?audio=${encodeURIComponent(id)}`;
let keySeq = 0;
const newKey = () => `k${++keySeq}`;

const card: React.CSSProperties = { background: "#fff", border: "1px solid #e5e7eb", borderRadius: 10, padding: 16 };
const box: React.CSSProperties = { fontSize: 14, padding: 8, border: "1px solid #d1d5db", borderRadius: 8, fontFamily: "inherit" };

function withTags(text: string) {
  const parts = text.split(/(@[A-Za-z0-9._-]+)/g);
  return parts.map((p, i) => p.startsWith("@")
    ? <span key={i} style={{ background: "#ccfbf1", color: "#0f766e", fontWeight: 700, borderRadius: 4, padding: "0 3px" }}>{p}</span>
    : <Fragment key={i}>{p}</Fragment>);
}

function ReportView({ r, extra, showName, highlight, lang }: { r: Report; extra: Extra[]; showName: boolean; highlight?: boolean; lang: Lang }) {
  const rows = (r.answers ?? []).filter((x) => x.a.trim() || (x.audio ?? []).length);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => { if (highlight) ref.current?.scrollIntoView({ behavior: "smooth", block: "center" }); }, [highlight]);
  return (
    <div ref={ref} id={`report-${r.id}`} style={{ ...card, display: "flex", flexDirection: "column", gap: 10, ...(highlight ? { border: "2px solid #0f766e", boxShadow: "0 0 0 4px #ccfbf1" } : {}) }}>
      <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap" }}>
        {showName && <span style={{ fontWeight: 700, fontSize: 15, color: "#0f766e" }}>{r.userName}</span>}
        <span style={{ fontWeight: 600, fontSize: 13, color: "#374151" }}>{prettyDate(r.date)}</span>
        <span style={{ fontSize: 12, color: "#9ca3af" }}>{r.at ? `${T[lang].sentAt} ${prettyTime(r.at)}` : T[lang].notSent}</span>
      </div>
      {rows.map((x, i) => (
        <div key={i}>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#6b7280" }}>{x.q ? (x.own ? ((lang === "en" ? x.qEn : x.qHi) || x.q) : pointLabel(x.q, lang)) : T[lang].other}</div>
          {x.a ? (() => {
            const shown = (lang === "en" ? x.en : x.hi) || x.a;
            return (
              <>
                <div style={{ fontSize: 14, color: "#111827", whiteSpace: "pre-wrap", marginTop: 2 }}>{withTags(shown)}</div>
                {shown.trim() !== x.a.trim() && (
                  <details style={{ marginTop: 2 }}>
                    <summary style={{ fontSize: 11, color: "#9ca3af", cursor: "pointer" }}>{lang === "en" ? "As written / spoken" : "जैसा लिखा / बोला गया"}</summary>
                    <div style={{ fontSize: 13, color: "#4b5563", whiteSpace: "pre-wrap" }}>{withTags(x.a)}</div>
                  </details>
                )}
              </>
            );
          })() : null}
          {(x.audio ?? []).map((id) => <audio key={id} controls preload="none" src={audioUrl(id)} style={{ display: "block", marginTop: 6, height: 36, maxWidth: "100%" }} />)}
        </div>
      ))}
      {extra.length > 0 && (
        <div>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#6b7280", marginBottom: 4 }}>{T[lang].extra}</div>
          <ExtraList items={extra} lang={lang} />
        </div>
      )}
    </div>
  );
}

function buildRows(points: string[], saved?: Answer[]): Row[] {
  const rows: Row[] = points.map((q) => ({ key: newKey(), q, a: "", own: false, clips: [] }));
  for (const s of saved ?? []) {
    const clips = (s.audio ?? []).map((id) => ({ id, url: audioUrl(id) }));
    const hit = !s.own ? rows.find((r) => !r.own && r.q === s.q) : undefined;
    if (hit) { hit.a = s.a; hit.clips = clips; }
    else rows.push({ key: newKey(), q: s.q, a: s.a, own: true, clips });
  }
  return rows;
}

export function DailyReportsPage() {
  const [data, setData] = useState<{ reports: Report[]; today: string; me: Me; taggable?: Array<{ id: string; name: string }>; extra?: Extra[]; tasks?: string[] } | null>(null);
  const [focusKey, setFocusKey] = useState<string | null>(null);
  const [lang, setLangState] = useState<Lang>("hi");
  useEffect(() => { try { const v = localStorage.getItem("daily-report-lang"); if (v === "en" || v === "hi") setLangState(v); } catch { /* ignore */ } }, []);
  const setLang = (v: Lang) => { setLangState(v); try { localStorage.setItem("daily-report-lang", v); } catch { /* ignore */ } };
  const t = T[lang];
  // 🎤 speak-to-write: the words go into the box being listened to.
  const [micKey, setMicKey] = useState<string | null>(null);
  const [micNote, setMicNote] = useState("");
  const recRef = useRef<SpeechRec | null>(null);
  // The voice itself is recorded too, so it can be played back in the report.
  const mediaRef = useRef<{ rec: MediaRecorder; stream: MediaStream } | null>(null);
  const stopRecorder = () => {
    const m = mediaRef.current; mediaRef.current = null;
    if (m) { try { if (m.rec.state !== "inactive") m.rec.stop(); } catch { /* ignore */ } }
  };
  const startRecorder = async (key: string) => {
    try {
      if (typeof navigator === "undefined" || !navigator.mediaDevices?.getUserMedia || typeof MediaRecorder === "undefined") return;
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      const type = ["audio/webm;codecs=opus", "audio/webm", "audio/mp4", "audio/ogg"].find((t) => { try { return MediaRecorder.isTypeSupported(t); } catch { return false; } });
      const rec = type ? new MediaRecorder(stream, { mimeType: type, audioBitsPerSecond: 32000 }) : new MediaRecorder(stream);
      const chunks: Blob[] = [];
      rec.ondataavailable = (e) => { if (e.data && e.data.size) chunks.push(e.data); };
      rec.onstop = () => {
        stream.getTracks().forEach((tr) => tr.stop());
        const blob = new Blob(chunks, { type: rec.mimeType || type || "audio/webm" });
        if (blob.size < 1500) return;
        const url = URL.createObjectURL(blob);
        const fr = new FileReader();
        fr.onload = () => {
          const data = String(fr.result ?? "");
          setSavedMsg("");
          setRows((rs) => rs.map((r) => r.key === key ? { ...r, clips: [...r.clips, { url, data }] } : r));
        };
        fr.readAsDataURL(blob);
      };
      rec.start();
      mediaRef.current = { rec, stream };
    } catch { /* no mic permission: speech-to-text may still work */ }
  };
  const stopMic = () => { try { recRef.current?.stop(); } catch { /* ignore */ } recRef.current = null; stopRecorder(); setMicKey(null); };
  useEffect(() => () => { try { recRef.current?.stop(); } catch { /* ignore */ } try { mediaRef.current?.rec.stop(); } catch { /* ignore */ } }, []);
  const startMic = (key: string) => {
    if (micKey === key) { stopMic(); return; }
    stopMic();
    const Ctor = speechCtor();
    setMicNote(Ctor ? "" : T[lang].noMicText);
    void startRecorder(key);
    if (!Ctor) { setMicKey(key); return; }
    const rec = new Ctor();
    rec.lang = lang === "hi" ? "hi-IN" : "en-IN";
    rec.continuous = true;
    rec.interimResults = false;
    rec.onresult = (e) => {
      let text = "";
      for (let i = e.resultIndex; i < e.results.length; i++) if (e.results[i].isFinal) text += e.results[i][0].transcript;
      text = text.trim();
      if (!text) return;
      setSavedMsg("");
      setRows((rs) => rs.map((r) => r.key === key ? { ...r, a: `${r.a}${r.a && !/\s$/.test(r.a) ? " " : ""}${text}` } : r));
    };
    // Speech recognition can end by itself after a pause; restart it while the
    // person is still recording, so the words keep coming.
    rec.onend = () => { if (recRef.current === rec) { if (mediaRef.current) { try { rec.start(); } catch { recRef.current = null; } } else { recRef.current = null; setMicKey(null); } } };
    rec.onerror = () => { /* keep recording the voice; words may stop */ };
    recRef.current = rec;
    setMicKey(key);
    try { rec.start(); } catch { recRef.current = null; }
  };
  const [openReport] = useState<string>(() => (typeof window !== "undefined" ? new URLSearchParams(window.location.search).get("report") ?? "" : ""));
  const [error, setError] = useState("");
  const [rows, setRows] = useState<Row[]>([]);
  const [saving, setSaving] = useState(false);
  const [savedMsg, setSavedMsg] = useState("");
  const [who, setWho] = useState("all");

  const load = async (resetForm: boolean) => {
    try {
      const res = await fetch("/api/daily-reports", { credentials: "same-origin" });
      const j = await res.json();
      if (!res.ok) { setError(j.error || "Could not load reports"); return; }
      setData(j);
      if (resetForm) {
        const mine = (j.reports as Report[]).find((r) => r.userId === j.me.id && r.date === j.today);
        setRows(buildRows(j.me.points ?? [], mine?.answers));
      }
    } catch { setError("Could not load reports"); }
  };
  useEffect(() => { load(true); }, []);

  const myToday = data ? data.reports.find((r) => r.userId === data.me.id && r.date === data.today) : undefined;
  const extra = data?.extra ?? [];
  const setExtra = (fn: (l: Extra[]) => Extra[]) => setData((d) => d ? { ...d, extra: fn(d.extra ?? []) } : d);
  // A head who wrote extra work but has not sent the report still shows up.
  const reports = useMemo(() => {
    const list = [...(data?.reports ?? [])];
    const have = new Set(list.map((r) => `${r.userId}|${r.date}`));
    for (const x of data?.extra ?? []) {
      if (!x.byId || have.has(`${x.byId}|${x.date}`) || (!data!.me.canSeeAll && x.byId !== data!.me.id)) continue;
      have.add(`${x.byId}|${x.date}`);
      list.push({ id: `${x.byId}-${x.date}`, userId: x.byId, userName: x.by, date: x.date, at: "", createdAt: "" });
    }
    return list.sort((a, b) => b.date.localeCompare(a.date) || a.userName.localeCompare(b.userName));
  }, [data]);
  const heads = useMemo(() => {
    const m = new Map<string, string>();
    for (const r of reports) m.set(r.userId, r.userName);
    return Array.from(m.entries()).sort((a, b) => a[1].localeCompare(b[1]));
  }, [reports]);
  const shown = reports.filter((r) => who === "all" || r.userId === who);
  const byDate = useMemo(() => {
    const m = new Map<string, Report[]>();
    for (const r of shown) { const a = m.get(r.date) ?? []; a.push(r); m.set(r.date, a); }
    return Array.from(m.entries());
  }, [shown]);

  const setRow = (key: string, patch: Partial<Row>) => { setSavedMsg(""); setRows((rs) => rs.map((r) => r.key === key ? { ...r, ...patch } : r)); };
  const addOwn = () => { setSavedMsg(""); setRows((rs) => [...rs, { key: newKey(), q: "", a: "", own: true, clips: [] }]); };
  const tagWord = (name: string) => `@${name.split(/\s+/)[0]}`;
  const addTag = (name: string) => {
    setSavedMsg("");
    setRows((rs) => {
      if (!rs.length) return rs;
      const key = focusKey && rs.some((r) => r.key === focusKey) ? focusKey : (rs.filter((r) => r.a.trim()).slice(-1)[0]?.key ?? rs[0].key);
      return rs.map((r) => r.key === key ? { ...r, a: `${r.a}${r.a && !/\s$/.test(r.a) ? " " : ""}${tagWord(name)} ` } : r);
    });
  };
  // Typing "@" in a box opens a list of names (the report readers) to pick.
  const atQuery = (text: string): string | null => { const m = /(^|\s)@([^\s@]*)$/.exec(text); return m ? m[2].toLowerCase() : null; };
  const pickTag = (key: string, name: string) => {
    setSavedMsg("");
    setRows((rs) => rs.map((r) => r.key === key ? { ...r, a: r.a.replace(/@([^\s@]*)$/, `${tagWord(name)} `) } : r));
  };
  const removeRow = (key: string) => { setSavedMsg(""); setRows((rs) => rs.filter((r) => r.key !== key)); };

  const submit = async () => {
    stopMic();
    setSaving(true); setSavedMsg("");
    const fd = new FormData();
    fd.set("answers", JSON.stringify(rows.map((r) => ({
      q: r.q.trim(), a: r.a, ...(r.own ? { own: true } : {}),
      audio: r.clips.filter((c) => c.id).map((c) => c.id),
      audioNew: r.clips.filter((c) => !c.id && c.data).map((c) => c.data),
    }))));
    try {
      const res = await fetch("/api/daily-reports", { method: "POST", body: fd, credentials: "same-origin" });
      const j = await res.json();
      if (!res.ok) setSavedMsg(`⚠️ ${j.error || "Could not send"}`);
      else { setSavedMsg(j.updated ? T[lang].updated : T[lang].sent); await load(true); }
    } catch { setSavedMsg("⚠️ Could not send — check internet and try again"); }
    setSaving(false);
  };

  if (error) return <div style={{ ...card, color: "#b91c1c" }}>{error}</div>;
  if (!data) return <div style={{ padding: 20, color: "#6b7280" }}>Loading…</div>;

  const filled = rows.some((r) => r.a.trim() || r.clips.length) || extra.some((x) => x.byId === data.me.id && x.date === data.today);
  const langBtn = (v: Lang, label: string) => (
    <button key={v} type="button" onClick={() => { stopMic(); setLang(v); }}
      style={{ border: "none", padding: "8px 22px", fontSize: 15, fontWeight: 700, cursor: "pointer", background: lang === v ? "#0f766e" : "transparent", color: lang === v ? "#fff" : "#0f766e", borderRadius: 999 }}>{label}</button>
  );
  return (
    <div style={{ maxWidth: 860, margin: "0 auto", width: "100%", display: "flex", flexDirection: "column", gap: 16, paddingBottom: 40 }}>
      <style>{"@keyframes drMicPulse{0%,100%{box-shadow:0 0 0 0 rgba(220,38,38,.45)}50%{box-shadow:0 0 0 6px rgba(220,38,38,0)}}"}</style>
      <div style={{ display: "flex", justifyContent: "flex-end" }}>
        <div role="tablist" style={{ display: "inline-flex", gap: 2, padding: 3, border: "1px solid #0f766e", borderRadius: 999, background: "#fff" }}>
          {langBtn("hi", "हिंदी")}{langBtn("en", "English")}
        </div>
      </div>
      {micNote && <div style={{ ...card, background: "#fef3c7", borderColor: "#fcd34d", color: "#92400e", fontSize: 14 }}>{micNote}</div>}
      {data.me.canSend && (
        <div style={{ ...card, display: "flex", flexDirection: "column", gap: 12 }}>
          <div>
            <div style={{ fontSize: 17, fontWeight: 700 }}>{t.title} — {prettyDate(data.today)}</div>
            <div style={{ fontSize: 13, color: "#6b7280", marginTop: 4 }}>
              {t.intro}
              {myToday ? t.already : ""}
            </div>
          </div>
          {rows.map((r) => (
            <div key={r.key} style={{ display: "flex", flexDirection: "column", gap: 4 }}>
              {r.own ? (
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <input value={r.q} onChange={(e) => setRow(r.key, { q: e.target.value })} placeholder={t.ownPh} style={{ ...box, flex: 1, fontWeight: 700 }} />
                  <button type="button" onClick={() => removeRow(r.key)} title="Remove" style={{ background: "none", border: "1px solid #e5e7eb", borderRadius: 6, padding: "4px 8px", cursor: "pointer", color: "#9ca3af" }}>✕</button>
                </div>
              ) : (
                <span style={{ fontSize: 14, fontWeight: 700, color: "#111827" }}>{pointLabel(r.q, lang)}</span>
              )}
              <div style={{ display: "flex", gap: 8, alignItems: "stretch" }}>
                <textarea value={r.a} onFocus={() => setFocusKey(r.key)} onChange={(e) => setRow(r.key, { a: e.target.value })} rows={2} style={{ ...box, resize: "vertical", flex: 1, ...(focusKey === r.key || micKey === r.key ? { borderColor: "#0f766e" } : {}) }} />
                <button type="button" onClick={() => { setFocusKey(r.key); startMic(r.key); }} title={micKey === r.key ? t.micStop : t.mic} aria-label={micKey === r.key ? t.micStop : t.mic}
                  style={{ width: 52, flex: "0 0 52px", borderRadius: 8, border: micKey === r.key ? "2px solid #dc2626" : "1px solid #d1d5db", background: micKey === r.key ? "#fee2e2" : "#fff", fontSize: 22, cursor: "pointer", animation: micKey === r.key ? "drMicPulse 1.2s ease-in-out infinite" : undefined }}>
                  {micKey === r.key ? "⏹" : "🎤"}
                </button>
              </div>
              {micKey === r.key && <span style={{ fontSize: 12, fontWeight: 700, color: "#dc2626" }}>● {t.listening}</span>}
              {r.clips.map((c, ci) => (
                <div key={c.url} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 12, fontWeight: 700, color: "#6b7280" }}>🔊 {t.voice} {ci + 1}</span>
                  <audio controls preload="none" src={c.url} style={{ height: 34, flex: 1, maxWidth: 420 }} />
                  <button type="button" onClick={() => { setSavedMsg(""); setRows((rs) => rs.map((x) => x.key === r.key ? { ...x, clips: x.clips.filter((_, j) => j !== ci) } : x)); }}
                    style={{ background: "none", border: "1px solid #e5e7eb", borderRadius: 6, padding: "2px 8px", cursor: "pointer", color: "#9ca3af", fontSize: 12 }}>{t.removeClip}</button>
                </div>
              ))}
              {(() => {
                if (focusKey !== r.key) return null;
                const qy = atQuery(r.a);
                if (qy === null) return null;
                const opts = (data.taggable ?? []).filter((x) => x.name.toLowerCase().startsWith(qy) || x.name.toLowerCase().includes(qy));
                if (!opts.length) return <span style={{ fontSize: 12, color: "#9ca3af" }}>{lang === "hi" ? "इस नाम का कोई report पढ़ने वाला नहीं है" : "No report reader by that name"}</span>;
                return (
                  <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center", background: "#f0fdfa", border: "1px solid #99f6e4", borderRadius: 8, padding: "6px 8px" }}>
                    <span style={{ fontSize: 12, color: "#0f766e", fontWeight: 700 }}>{lang === "hi" ? "किसे tag करना है?" : "Tag who?"}</span>
                    {opts.map((x) => (
                      <button key={x.id} type="button" onMouseDown={(e) => e.preventDefault()} onClick={() => pickTag(r.key, x.name)}
                        style={{ background: "#0f766e", color: "#fff", border: "none", borderRadius: 999, padding: "4px 12px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>{x.name}</button>
                    ))}
                  </div>
                );
              })()}
            </div>
          ))}
          <div>
            <button type="button" onClick={addOwn} style={{ background: "#f0fdfa", color: "#0f766e", border: "1px dashed #0f766e", borderRadius: 8, padding: "6px 14px", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>{t.addOwn}</button>
          </div>
          <ExtraWorkForm lang={lang} me={data.me.id} items={extra.filter((x) => x.date === data.today)} all={extra} tasks={data.tasks ?? []} onChange={setExtra} />
          {(data.taggable ?? []).length > 0 && (
            <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", background: "#f8fafc", border: "1px solid #e5e7eb", borderRadius: 8, padding: "8px 10px" }}>
              <span style={{ fontSize: 13, color: "#374151" }}>{t.tagHint}</span>
              {(data.taggable ?? []).map((t) => (
                <button key={t.id} type="button" onMouseDown={(e) => e.preventDefault()} onClick={() => addTag(t.name)}
                  style={{ background: "#fff", color: "#0f766e", border: "1px solid #0f766e", borderRadius: 999, padding: "3px 12px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>{tagWord(t.name)}</button>
              ))}
            </div>
          )}
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <button
              type="button"
              disabled={saving || !filled || micKey !== null}
              onClick={submit}
              style={{ background: filled ? "#0f766e" : "#9ca3af", color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", fontSize: 15, fontWeight: 700, cursor: filled ? "pointer" : "default" }}
            >
              {saving ? t.sending : myToday ? t.update : t.send}
            </button>
            {savedMsg && <span style={{ fontSize: 14, fontWeight: 600, color: savedMsg.startsWith("✓") ? "#15803d" : "#b91c1c" }}>{savedMsg}</span>}
          </div>
        </div>
      )}

      <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
        <div style={{ fontSize: 16, fontWeight: 700 }}>{data.me.canSeeAll ? t.all : t.mine}</div>
        {data.me.canSeeAll && heads.length > 1 && (
          <select value={who} onChange={(e) => setWho(e.target.value)} style={{ fontSize: 13, padding: "4px 8px", borderRadius: 6, border: "1px solid #d1d5db" }}>
            <option value="all">{t.allHeads}</option>
            {heads.map(([id, name]) => <option key={id} value={id}>{name}</option>)}
          </select>
        )}
      </div>
      {byDate.length === 0 && <div style={{ ...card, color: "#6b7280" }}>{t.none}</div>}
      {byDate.map(([date, list]) => (
        <div key={date} style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          <div style={{ fontSize: 13, fontWeight: 700, color: "#6b7280", textTransform: "uppercase", letterSpacing: 0.4 }}>{prettyDate(date)}</div>
          {list.map((r) => <ReportView key={r.id} r={r} extra={extra.filter((x) => x.byId === r.userId && x.date === r.date)} showName={data.me.canSeeAll} highlight={openReport === r.id} lang={lang} />)}
        </div>
      ))}
    </div>
  );
}
