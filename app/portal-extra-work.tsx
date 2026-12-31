import { useEffect, useMemo, useState } from "react";

// "एक्स्ट्रा काम" inside a head's Daily Report (Koku 1 Jan 2027): pick the
// people, the work and the hours. Saved the moment the hours are pressed.
export type Extra = { id: string; staffId: number; name: string; date: string; task: string; hours: number; note?: string; at: string; by: string; byId?: string };
type Staff = { id: number; name: string; type: string; position: string };
type Lang = "hi" | "en";

const TASK_HI: Record<string, string> = {
  "Fabric shifting / stacking": "फैब्रिक उठाना / रखना", "Fabric checking": "फैब्रिक चेक करना", "Alteration / repair": "अल्टर / मरम्मत",
  "Sampling": "सैंपल का काम", "Ordering trims (zips, buttons, labels)": "ज़िप, बटन, लेबल मँगवाना", "Production Portal entries": "पोर्टल में एंट्री",
  "Stock count": "स्टॉक गिनना", "Loading / unloading": "माल चढ़ाना / उतारना", "Machine maintenance": "मशीन की देखभाल",
  "Cleaning": "सफ़ाई", "Supervision": "काम की देखरेख", "Other": "और काम",
};
export const taskLabel = (t: string, lang: Lang) => (lang === "hi" ? TASK_HI[t] ?? t : t);
const T = {
  hi: {
    title: "एक्स्ट्रा काम", intro: "पीस वाला काम पोर्टल में अपने आप दर्ज होता है। उसके अलावा किसी ने कुछ किया हो तो यहाँ लिखो।",
    who: "1. किसने किया? (एक से ज़्यादा भी चुन सकते हो)", search: "नाम खोजो…", more: "टेलर और फैब्रिकेटर भी दिखाओ", less: "टेलर और फैब्रिकेटर छिपाओ",
    what: "2. क्या काम किया?", own: "या यहाँ काम लिखो", hours: "3. हर एक ने कितने घंटे? दबाते ही save होगा", hr: "घंटे", first: "पहले नाम और काम चुनो।",
    loading: "नाम आ रहे हैं…", fail: "नाम नहीं आ पाए।", retry: "फिर कोशिश करो", none: "इस नाम का कोई नहीं मिला।", saving: "Save हो रहा है…",
    err: "Save नहीं हुआ। Internet देखकर फिर दबाओ।", today: "आज लिखा गया", by: "लिखा:", remove: "हटाओ",
  },
  en: {
    title: "Extra work", intro: "Piece work is recorded in the portal by itself. Write here anything else someone did.",
    who: "1. Who did it? (you can pick more than one)", search: "Search a name…", more: "Show tailors and fabricators too", less: "Hide tailors and fabricators",
    what: "2. What work?", own: "or type the work here", hours: "3. How many hours each? Saves when you press", hr: "hrs", first: "Pick the name and the work first.",
    loading: "Loading names…", fail: "Could not load the names.", retry: "Try again", none: "No one by that name.", saving: "Saving…",
    err: "Not saved. Check the internet and press again.", today: "Written today", by: "by", remove: "Remove",
  },
} as const;
const HOURS = [0.5, 1, 1.5, 2, 3, 4, 6, 8];
const hoursText = (h: number, lang: Lang) => `${h} ${T[lang].hr}`;

// Read-only lines, used in the sent reports.
export function ExtraList({ items, lang, me, onRemove }: { items: Extra[]; lang: Lang; me?: string; onRemove?: (id: string) => void }) {
  const byPerson = new Map<string, Extra[]>();
  for (const x of items) { const k = `${x.staffId}|${x.name}`; byPerson.set(k, [...(byPerson.get(k) ?? []), x]); }
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
      {Array.from(byPerson.entries()).map(([k, list]) => (
        <div key={k} style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", fontSize: 14 }}>
          <span style={{ fontWeight: 700, color: "#111827" }}>{list[0].name}</span>
          {list.map((x) => (
            <span key={x.id} style={{ display: "inline-flex", alignItems: "center", gap: 6, background: "#ecfeff", color: "#0e7490", borderRadius: 999, padding: "3px 10px", fontSize: 13, fontWeight: 600 }}>
              {taskLabel(x.task, lang)}{x.hours ? ` · ${hoursText(x.hours, lang)}` : ""}{x.note ? ` · ${x.note}` : ""}
              {me && x.byId !== me ? <span style={{ color: "#6b7280", fontWeight: 400 }}>({T[lang].by} {x.by})</span> : null}
              {me && x.byId === me && onRemove ? (
                <button type="button" onClick={() => onRemove(x.id)} aria-label={`${T[lang].remove}: ${x.name}, ${x.task}`} style={{ border: "none", background: "transparent", color: "#dc2626", fontSize: 18, lineHeight: 1, padding: "2px 4px", cursor: "pointer" }}>×</button>
              ) : null}
            </span>
          ))}
        </div>
      ))}
    </div>
  );
}

export function ExtraWorkForm({ lang, me, items, all, tasks, onChange }: { lang: Lang; me: string; items: Extra[]; all: Extra[]; tasks: string[]; onChange: (fn: (list: Extra[]) => Extra[]) => void }) {
  const t = T[lang];
  const [staff, setStaff] = useState<Staff[] | null>(null);
  const [failed, setFailed] = useState(false);
  const [q, setQ] = useState("");
  const [more, setMore] = useState(false);
  const [picked, setPicked] = useState<number[]>([]);
  const [task, setTask] = useState("");
  const [own, setOwn] = useState("");
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState("");
  const loadStaff = async () => {
    setFailed(false);
    try {
      const j = await (await fetch("/api/daily-reports?staff=1", { credentials: "same-origin" })).json();
      if (!Array.isArray(j.staff) || !j.staff.length) setFailed(true); else setStaff(j.staff);
    } catch { setFailed(true); }
  };
  useEffect(() => { void loadStaff(); }, []);
  // The people this head writes about most come first.
  const used = useMemo(() => { const m = new Map<number, number>(); for (const x of all) if (x.byId === me) m.set(x.staffId, (m.get(x.staffId) ?? 0) + 1); return m; }, [all, me]);
  const isOutside = (m: Staff) => m.type === "Tailor" || m.type === "Fabricator";
  const query = q.trim().toLowerCase();
  const shown = (staff ?? [])
    .filter((m) => query ? m.name.toLowerCase().includes(query) : more || !isOutside(m) || picked.includes(m.id))
    .sort((a, b) => (used.get(b.id) ?? 0) - (used.get(a.id) ?? 0) || a.name.localeCompare(b.name));
  const work = own.trim() || task;
  const ready = picked.length > 0 && !!work && !busy;
  const send = (fields: Record<string, string>) => {
    const fd = new FormData();
    for (const [k, v] of Object.entries(fields)) fd.set(k, v);
    return fetch("/api/daily-reports", { method: "POST", body: fd, credentials: "same-origin" });
  };
  const save = async (hours: number) => {
    if (!ready) return;
    setBusy(true); setErr("");
    try {
      const people = (staff ?? []).filter((m) => picked.includes(m.id)).map((m) => ({ id: m.id, name: m.name }));
      const res = await send({ intent: "extra_add", people: JSON.stringify(people), task: work, hours: String(hours) });
      const j = await res.json();
      if (!res.ok) throw new Error();
      onChange((l) => [...l, ...(j.added as Extra[])]);
      setPicked([]); setTask(""); setOwn(""); setQ("");
    } catch { setErr(t.err); }
    setBusy(false);
  };
  const remove = async (id: string) => {
    setErr("");
    const gone = items.find((x) => x.id === id);
    onChange((l) => l.filter((x) => x.id !== id));
    try { const r = await send({ intent: "extra_remove", id }); if (!r.ok) throw new Error(); }
    catch { if (gone) onChange((l) => [...l, gone]); setErr(t.err); }
  };
  const chip = (on: boolean): React.CSSProperties => ({ border: `1px solid ${on ? "#0f766e" : "#d1d5db"}`, background: on ? "#0f766e" : "#fff", color: on ? "#fff" : "#111827", borderRadius: 999, padding: "8px 14px", fontSize: 14, fontWeight: 600, cursor: "pointer", fontFamily: "inherit" });
  const label: React.CSSProperties = { fontSize: 14, fontWeight: 700, color: "#111827" };
  const input: React.CSSProperties = { fontSize: 16, padding: "8px 10px", border: "1px solid #d1d5db", borderRadius: 8, fontFamily: "inherit", width: "100%", maxWidth: 320, boxSizing: "border-box" };
  const link: React.CSSProperties = { background: "none", border: "none", color: "#0f766e", fontSize: 13, fontWeight: 700, padding: "6px 0", cursor: "pointer", textDecoration: "underline" };
  return (
    <section aria-label={t.title} style={{ border: "1px solid #99f6e4", background: "#f8fffd", borderRadius: 10, padding: 14, display: "flex", flexDirection: "column", gap: 12 }}>
      <div>
        <div style={{ fontSize: 16, fontWeight: 700, color: "#0f766e" }}>{t.title}</div>
        <div style={{ fontSize: 13, color: "#6b7280", marginTop: 2 }}>{t.intro}</div>
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        <span style={label}>{t.who}</span>
        {failed ? <span style={{ fontSize: 14, color: "#b91c1c" }}>{t.fail} <button type="button" style={link} onClick={() => void loadStaff()}>{t.retry}</button></span>
          : !staff ? <span style={{ fontSize: 14, color: "#6b7280" }}>{t.loading}</span> : (
          <>
            <input value={q} onChange={(e) => setQ(e.target.value)} placeholder={t.search} aria-label={t.search} style={input} />
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", maxHeight: 220, overflowY: "auto" }}>
              {shown.map((m) => { const on = picked.includes(m.id); return (
                <button key={m.id} type="button" aria-pressed={on} onClick={() => setPicked((p) => on ? p.filter((x) => x !== m.id) : [...p, m.id])} style={chip(on)}>{on ? "✓ " : ""}{m.name}</button>
              ); })}
              {!shown.length && <span style={{ fontSize: 14, color: "#6b7280" }}>{t.none}</span>}
            </div>
            {!query && staff.some(isOutside) && <div><button type="button" style={link} onClick={() => setMore((v) => !v)}>{more ? t.less : t.more}</button></div>}
          </>
        )}
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        <span style={label}>{t.what}</span>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          {tasks.filter((x) => x !== "Other").map((x) => { const on = !own.trim() && task === x; return (
            <button key={x} type="button" aria-pressed={on} onClick={() => { setOwn(""); setTask(on ? "" : x); }} style={chip(on)}>{taskLabel(x, lang)}</button>
          ); })}
        </div>
        <input value={own} onChange={(e) => setOwn(e.target.value)} placeholder={t.own} aria-label={t.own} maxLength={120} style={input} />
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
        <span style={label}>{t.hours}</span>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          {HOURS.map((h) => (
            <button key={h} type="button" disabled={!ready} onClick={() => void save(h)} style={{ ...chip(false), minWidth: 74, borderRadius: 8, fontWeight: 700, ...(ready ? { background: "#0f766e", borderColor: "#0f766e", color: "#fff" } : { background: "#f3f4f6", color: "#6b7280", cursor: "default" }) }}>{hoursText(h, lang)}</button>
          ))}
        </div>
        <span role="status" style={{ fontSize: 13, color: err ? "#b91c1c" : "#6b7280", fontWeight: err ? 700 : 400 }}>{err || (busy ? t.saving : !ready ? t.first : "")}</span>
      </div>
      {items.length > 0 && (
        <div style={{ borderTop: "1px solid #ccfbf1", paddingTop: 10, display: "flex", flexDirection: "column", gap: 6 }}>
          <span style={label}>{t.today}</span>
          <ExtraList items={items} lang={lang} me={me} onRemove={(id) => void remove(id)} />
        </div>
      )}
    </section>
  );
}
