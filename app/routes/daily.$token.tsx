// Personal "aaj ka kaam" page for factory staff. Each person gets their own
// secret link (made on Factory Operations → Staff → person). No login: the
// link itself is the key. Entries always go on today's date (India time).
import type { ActionFunctionArgs, LoaderFunctionArgs } from "react-router";
import { useFetcher, useLoaderData } from "react-router";
import { useEffect, useRef, useState } from "react";
import prisma from "../db.server";

const LINKS_KEY = "factory-staff-links-v1";
const LOG_KEY = "factory-worklog-v1";
const TASKS_KEY = "factory-task-list-v1";
const DEFAULT_TASKS = [
  "Fabric shifting / stacking", "Fabric checking", "Layering", "Cutting", "Stitching", "Alteration / repair",
  "Thread cutting", "Kaj / Button", "Ironing & Folding", "Checking", "Packing", "Sampling",
  "Ordering trims (zips, buttons, labels)", "Production Portal entries", "Stock count", "Loading / unloading",
  "Machine maintenance", "Cleaning", "Supervision", "Other",
];

type Link = { staffId: number; name: string; createdAt: string; canEditTasks?: boolean; stage?: string };
const PLAN_KEY = "factory-plan-v1";
const STAGES: Array<[string, string]> = [["cutting", "Cutting"], ["stitching", "Stitching"], ["finishing", "Finishing"], ["checking", "Checking"], ["ironing", "Ironing & Folding"], ["packing", "Packing"]];
type PlanItem = { key: string; title: string; imageUrl: string | null; sizes: Record<string, number>; total: number; daysLeft: number | null; perDay: number | null; collection: boolean; eta: string | null; sale?: boolean; aiReason?: string };
type Plan = { builtAt: string; forDate: string; stages: Record<string, PlanItem[]> };
type Log = { id: string; staffId: number; name: string; date: string; task: string; hours: number; note?: string; at: string; by: string };

async function getJson<T>(key: string, fallback: T): Promise<T> {
  const row = await prisma.portalSetting.findUnique({ where: { key }, select: { value: true } }).catch(() => null);
  return (row?.value ?? fallback) as T;
}
const indiaToday = () => new Date(Date.now() + 5.5 * 3600 * 1000).toISOString().slice(0, 10);

async function resolve(token: string | undefined) {
  if (!token || token.length < 16) return null;
  const links = await getJson<Record<string, Link>>(LINKS_KEY, {});
  return links && typeof links === "object" ? links[token] ?? null : null;
}

export async function loader({ params }: LoaderFunctionArgs) {
  const link = await resolve(params.token);
  if (!link) throw new Response("This link is not valid any more. Ask your head for a new one.", { status: 404 });
  const today = indiaToday();
  const [logs, tasks, plan] = await Promise.all([getJson<Log[]>(LOG_KEY, []), getJson<string[]>(TASKS_KEY, DEFAULT_TASKS), getJson<Plan | null>(PLAN_KEY, null)]);
  // Only the top of each stage's list goes to the phone.
  const slim = plan && plan.stages ? {
    builtAt: plan.builtAt, forDate: plan.forDate,
    stages: Object.fromEntries(Object.entries(plan.stages).map(([k, v]) => [k, (Array.isArray(v) ? v : []).slice(0, 20)])),
  } : null;
  const mine = (Array.isArray(logs) ? logs : []).filter((l) => l.staffId === link.staffId && l.date === today);
  return { name: link.name, today, entries: mine, tasks: Array.isArray(tasks) && tasks.length ? tasks : DEFAULT_TASKS, canEditTasks: !!link.canEditTasks, plan: slim, myStage: link.stage && STAGES.some(([k]) => k === link.stage) ? link.stage : "cutting" };
}

export async function action({ request, params }: ActionFunctionArgs) {
  const link = await resolve(params.token);
  if (!link) return Response.json({ ok: false, error: "Link not valid" }, { status: 404 });
  const form = await request.formData();
  const intent = String(form.get("intent") ?? "");
  if (intent === "add_task") {
    // Heads (e.g. Girish) can grow the shared work list from their phone.
    if (!link.canEditTasks) return Response.json({ ok: false, error: "Not allowed" }, { status: 403 });
    const t = String(form.get("task") ?? "").trim().slice(0, 80);
    if (!t) return Response.json({ ok: false, error: "Write the task name" }, { status: 400 });
    const tasks = await getJson<string[]>(TASKS_KEY, DEFAULT_TASKS);
    const cur = Array.isArray(tasks) && tasks.length ? tasks : DEFAULT_TASKS;
    if (!cur.some((x) => x.toLowerCase() === t.toLowerCase())) {
      const other = cur.indexOf("Other");
      const next = other >= 0 ? [...cur.slice(0, other), t, ...cur.slice(other)] : [...cur, t];
      await prisma.portalSetting.upsert({ where: { key: TASKS_KEY }, create: { key: TASKS_KEY, value: next }, update: { value: next } });
    }
    return Response.json({ ok: true });
  }
  const logs = await getJson<Log[]>(LOG_KEY, []);
  const list = Array.isArray(logs) ? [...logs] : [];
  const today = indiaToday();
  if (intent === "add") {
    const task = String(form.get("task") ?? "").trim().slice(0, 120);
    const hours = Math.round(Number(form.get("hours") || 0) * 4) / 4;
    const note = String(form.get("note") ?? "").trim().slice(0, 1000);
    if (!task && !note) return Response.json({ ok: false, error: "Choose a task" }, { status: 400 });
    if (hours < 0 || hours > 24) return Response.json({ ok: false, error: "Hours?" }, { status: 400 });
    list.push({
      id: `log_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`,
      staffId: link.staffId, name: link.name, date: today, task: task || "Spoken report", hours,
      note: note || undefined, at: new Date().toISOString(), by: `${link.name} (phone)`,
    });
  } else if (intent === "remove") {
    // People can only undo their own entries from today.
    const id = String(form.get("id") ?? "");
    const i = list.findIndex((l) => l.id === id && l.staffId === link.staffId && l.date === today);
    if (i >= 0) list.splice(i, 1);
  } else {
    return Response.json({ ok: false, error: "Unknown" }, { status: 400 });
  }
  await prisma.portalSetting.upsert({ where: { key: LOG_KEY }, create: { key: LOG_KEY, value: list as unknown as object }, update: { value: list as unknown as object } });
  return Response.json({ ok: true });
}

export function meta() {
  return [{ title: "Aaj ka kaam" }, { name: "viewport", content: "width=device-width, initial-scale=1" }, { name: "robots", content: "noindex" }];
}

const HOURS = [0.5, 1, 2, 3, 4, 6, 8];

export default function DailyWorkPage() {
  const { name, today, entries, tasks, canEditTasks, plan, myStage } = useLoaderData<typeof loader>();
  const [stage, setStage] = useState<string>(myStage);
  const taskFetcher = useFetcher<{ ok?: boolean; error?: string }>();
  const [newTask, setNewTask] = useState("");
  useEffect(() => { if (taskFetcher.state === "idle" && taskFetcher.data?.ok) setNewTask(""); }, [taskFetcher.state, taskFetcher.data]);
  const fetcher = useFetcher<{ ok?: boolean; error?: string }>();
  const busy = fetcher.state !== "idle";
  const [task, setTask] = useState<string | null>(null);
  const [note, setNote] = useState("");
  const [listening, setListening] = useState(false);
  const recRef = useRef<any>(null);
  const canSpeak = typeof window !== "undefined" && !!((window as any).SpeechRecognition || (window as any).webkitSpeechRecognition);
  useEffect(() => { if (fetcher.state === "idle" && fetcher.data?.ok) { setTask(null); setNote(""); } }, [fetcher.state, fetcher.data]);

  const speak = () => {
    const SR = (window as any).SpeechRecognition || (window as any).webkitSpeechRecognition;
    if (!SR) return;
    if (listening) { recRef.current?.stop(); return; }
    const rec = new SR();
    rec.lang = "hi-IN";
    rec.interimResults = false;
    rec.continuous = false;
    rec.onresult = (e: any) => {
      const text = Array.from(e.results).map((r: any) => r[0].transcript).join(" ");
      setNote((prev) => (prev ? `${prev} ${text}` : text));
    };
    rec.onend = () => setListening(false);
    rec.onerror = () => setListening(false);
    recRef.current = rec;
    setListening(true);
    rec.start();
  };
  const save = (hours: number) => fetcher.submit({ intent: "add", task: task ?? "", hours: String(hours), note }, { method: "post" });

  const total = entries.reduce((a, l) => a + l.hours, 0);
  const dateLabel = new Date(`${today}T00:00:00`).toLocaleDateString("en-IN", { weekday: "long", day: "numeric", month: "long" });
  const card: React.CSSProperties = { background: "#fff", borderRadius: 14, padding: 14, boxShadow: "0 1px 3px rgba(0,0,0,0.08)", marginBottom: 12 };
  return (
    <div style={{ minHeight: "100vh", background: "#f1f5f9", fontFamily: "system-ui, -apple-system, sans-serif", padding: 16, color: "#111827" }}>
      <div style={{ maxWidth: 520, margin: "0 auto" }}>
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 22, fontWeight: 800 }}>नमस्ते, {name}</div>
          <div style={{ fontSize: 15, color: "#475569" }}>{dateLabel} · आज का काम</div>
        </div>

        <div style={card}>
          <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 4 }}>📋 आज की list — पहले ये करें</div>
          <div style={{ fontSize: 12, color: "#64748b", marginBottom: 8 }}>
            {plan ? `रात को बनी: ${new Date(plan.builtAt).toLocaleString("en-IN", { day: "numeric", month: "short", hour: "numeric", minute: "2-digit" })} · ऊपर वाला सबसे ज़रूरी` : "List अभी बनी नहीं है।"}
          </div>
          <div style={{ display: "flex", gap: 6, overflowX: "auto", paddingBottom: 6, marginBottom: 6 }}>
            {STAGES.map(([k, label]) => (
              <button key={k} type="button" onClick={() => setStage(k)}
                style={{ flex: "0 0 auto", border: `1px solid ${k === stage ? "#0d9488" : "#cbd5e1"}`, background: k === stage ? "#0d9488" : "#fff", color: k === stage ? "#fff" : "#334155", borderRadius: 999, padding: "6px 12px", fontSize: 13, fontWeight: 700 }}>
                {label} {plan?.stages?.[k]?.length ? `(${plan.stages[k].length})` : ""}
              </button>
            ))}
          </div>
          {!plan || !(plan.stages?.[stage] ?? []).length ? (
            <div style={{ color: "#64748b", fontSize: 14 }}>इस stage में अभी कुछ नहीं है।</div>
          ) : (plan.stages[stage] as PlanItem[]).map((it, i) => (
            <div key={it.key} style={{ display: "flex", gap: 10, padding: "8px 0", borderTop: "1px solid #f1f5f9", alignItems: "flex-start" }}>
              <div style={{ fontWeight: 800, color: "#94a3b8", minWidth: 18, paddingTop: 2 }}>{i + 1}</div>
              {it.imageUrl ? <img src={it.imageUrl} alt="" style={{ width: 46, height: 60, objectFit: "cover", borderRadius: 6, flex: "0 0 auto" }} /> : null}
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontWeight: 800, fontSize: 15 }}>{it.title}</div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 4, marginTop: 4 }}>
                  {Object.entries(it.sizes).map(([sz, n]) => <span key={sz} style={{ background: "#f1f5f9", borderRadius: 6, padding: "1px 6px", fontSize: 12.5, fontWeight: 700 }}>{sz}: {n}</span>)}
                  <span style={{ fontSize: 12.5, fontWeight: 800, color: "#0f766e", padding: "1px 4px" }}>= {it.total}</span>
                </div>
                {it.collection ? (
                  <div style={{ fontSize: 12, color: "#7c3aed", fontWeight: 700, marginTop: 3 }}>New collection{it.eta ? ` · ETA ${new Date(it.eta).toLocaleDateString("en-IN", { day: "numeric", month: "short" })}` : ""}</div>
                ) : it.sale ? (
                  <div style={{ fontSize: 12, color: "#64748b", fontWeight: 700, marginTop: 3 }}>Sale item · बाद में</div>
                ) : it.daysLeft != null ? (
                  <div style={{ fontSize: 12, fontWeight: 800, marginTop: 3, color: it.daysLeft <= 14 ? "#b91c1c" : it.daysLeft <= 45 ? "#92400e" : "#166534" }}>Stock {Math.round(it.daysLeft)} दिन में खत्म · {it.perDay}/day</div>
                ) : null}
                {it.aiReason ? <div style={{ fontSize: 12, color: "#4338ca", marginTop: 2 }}>🤖 {it.aiReason}</div> : null}
              </div>
            </div>
          ))}
        </div>

        <div style={card}>
          <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 10 }}>1. आज क्या काम किया? चुनिए</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
            {tasks.map((t) => {
              const on = t === task;
              return (
                <button key={t} type="button" onClick={() => setTask(on ? null : t)}
                  style={{ border: `2px solid ${on ? "#0d9488" : "#e2e8f0"}`, background: on ? "#0d9488" : "#fff", color: on ? "#fff" : "#111827", borderRadius: 10, padding: "12px 8px", fontSize: 15, fontWeight: 700, textAlign: "left", cursor: "pointer" }}>
                  {t}
                </button>
              );
            })}
          </div>
          {canEditTasks && (
            <div style={{ marginTop: 12, paddingTop: 10, borderTop: "1px dashed #cbd5e1" }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: "#475569", marginBottom: 6 }}>List में नया काम जोड़ें (सबको दिखेगा)</div>
              <div style={{ display: "flex", gap: 8 }}>
                <input value={newTask} onChange={(e) => setNewTask(e.currentTarget.value)} placeholder="जैसे: Fabric rolls unload"
                  style={{ flex: 1, border: "1px solid #cbd5e1", borderRadius: 10, padding: 10, fontSize: 16 }} />
                <button type="button" disabled={taskFetcher.state !== "idle" || !newTask.trim()} onClick={() => taskFetcher.submit({ intent: "add_task", task: newTask }, { method: "post" })}
                  style={{ border: "none", borderRadius: 10, background: "#0f766e", color: "#fff", padding: "0 16px", fontSize: 15, fontWeight: 800, cursor: "pointer" }}>+ जोड़ें</button>
              </div>
              {taskFetcher.data?.error ? <div style={{ marginTop: 6, color: "#b91c1c" }}>{taskFetcher.data.error}</div> : null}
            </div>
          )}
        </div>

        <div style={card}>
          <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 8 }}>2. कुछ और बताना है? (optional)</div>
          <div style={{ display: "flex", gap: 8 }}>
            <textarea value={note} onChange={(e) => setNote(e.currentTarget.value)} rows={2} placeholder="बोलिए या लिखिए…"
              style={{ flex: 1, border: "1px solid #cbd5e1", borderRadius: 10, padding: 10, fontSize: 16, fontFamily: "inherit" }} />
            {canSpeak && (
              <button type="button" onClick={speak} title="बोलिए"
                style={{ width: 64, border: "none", borderRadius: 12, background: listening ? "#dc2626" : "#0f766e", color: "#fff", fontSize: 28, cursor: "pointer" }}>
                {listening ? "■" : "🎤"}
              </button>
            )}
          </div>
          {listening && <div style={{ marginTop: 6, color: "#dc2626", fontWeight: 700 }}>सुन रहे हैं… बोलिए</div>}
        </div>

        <div style={card}>
          <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 10 }}>3. कितने घंटे? दबाते ही save होगा</div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {HOURS.map((h) => (
              <button key={h} type="button" disabled={busy || (!task && !note.trim())} onClick={() => save(h)}
                style={{ flex: "1 0 22%", border: "none", borderRadius: 10, padding: "14px 0", fontSize: 18, fontWeight: 800, background: !task && !note.trim() ? "#e2e8f0" : "#0d9488", color: !task && !note.trim() ? "#94a3b8" : "#fff", cursor: "pointer" }}>
                {h === 0.5 ? "½" : h} घंटे
              </button>
            ))}
          </div>
          {!task && !note.trim() ? <div style={{ marginTop: 8, fontSize: 13, color: "#64748b" }}>पहले ऊपर से काम चुनिए।</div> : null}
          {busy ? <div style={{ marginTop: 8, fontWeight: 700, color: "#0f766e" }}>Save हो रहा है…</div> : null}
          {fetcher.data?.error ? <div style={{ marginTop: 8, color: "#b91c1c" }}>{fetcher.data.error}</div> : null}
        </div>

        <div style={card}>
          <div style={{ fontSize: 16, fontWeight: 800, marginBottom: 8 }}>आज लिखा गया · {total} घंटे</div>
          {entries.length === 0 ? <div style={{ color: "#64748b" }}>अभी कुछ नहीं लिखा।</div> : entries.map((l) => (
            <div key={l.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderTop: "1px solid #f1f5f9", fontSize: 15 }}>
              <span style={{ fontWeight: 800, minWidth: 64 }}>{l.hours ? `${l.hours} घंटे` : "—"}</span>
              <span style={{ flex: 1 }}>{l.task}{l.note ? <span style={{ color: "#64748b" }}> — {l.note}</span> : null}</span>
              <button type="button" disabled={busy} onClick={() => fetcher.submit({ intent: "remove", id: l.id }, { method: "post" })}
                style={{ border: "none", background: "transparent", color: "#dc2626", fontSize: 22, cursor: "pointer" }} title="हटाएँ">×</button>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
