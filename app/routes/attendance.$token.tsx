// Face attendance kiosk for the iPad at the factory gate (Koku, 17 Dec 2026).
// Open /attendance/<token> on the iPad and leave it open. A staff member
// presses the big button, looks at the camera; a ring fills while the face is
// read, then ✓ + name + "ting" (IN / OUT logged) or ✕ + buzz.
// Recognition runs on the iPad itself (face-api, models served from /face),
// so it is fast and only 128 numbers per face are stored — never photos.
// ⚙ (with the PIN from FO → Staff) registers faces: pick a name, look at the
// camera, done.
import type { ActionFunctionArgs, LoaderFunctionArgs, MetaFunction } from "react-router";
import { useFetcher, useLoaderData } from "react-router";
import { useCallback, useEffect, useRef, useState } from "react";
import { ATT_FACES_KEY, ATT_PINS_KEY, attGet, attKiosk, attPunch, attSet, attStaff, attTodayPunches, type AttFaces } from "../attendance.server";

export const meta: MetaFunction = () => [{ title: "Attendance" }, { name: "viewport", content: "width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" }];

async function check(token: string | undefined) {
  const k = await attKiosk();
  return k && token && token === k.token ? k : null;
}

export async function loader({ params }: LoaderFunctionArgs) {
  const k = await check(params.token);
  if (!k) throw new Response("This attendance link is not valid any more. Make a new one in Production Portal → FO → Staff.", { status: 404 });
  const [faces, staff, today] = await Promise.all([attGet<AttFaces>(ATT_FACES_KEY, {}), attStaff(), attTodayPunches()]);
  return {
    faces: Object.entries(faces && typeof faces === "object" ? faces : {}).map(([id, f]) => ({ id: Number(id), name: f.name, d: f.d })),
    staff: staff.map((m) => ({ id: m.id, name: m.full_name, dept: m.department || m.employee_type || "" })).sort((a, b) => a.name.localeCompare(b.name)),
    today: today.map((p) => ({ staffId: p.staffId, name: p.name, at: p.at, kind: p.kind, pin: p.by === "PIN" })),
  };
}

export async function action({ request, params }: ActionFunctionArgs) {
  const k = await check(params.token);
  if (!k) return Response.json({ ok: false, error: "Link not valid" }, { status: 404 });
  const form = await request.formData();
  const intent = String(form.get("intent") ?? "");
  if (intent === "punch") {
    const staffId = Number(form.get("staffId"));
    const faces = await attGet<AttFaces>(ATT_FACES_KEY, {});
    const f = faces?.[String(staffId)];
    if (!f) return Response.json({ ok: false, error: "Not registered" }, { status: 400 });
    const dist = Number(form.get("dist"));
    const { punch, repeat } = await attPunch(staffId, f.name, Number.isFinite(dist) ? dist : undefined, "iPad");
    return Response.json({ ok: true, punch, repeat });
  }
  if (intent === "punch_pin") {
    // Face not read → the person's own 4-digit PIN. Marked "PIN" in reports.
    const pin = String(form.get("staffPin") ?? "").trim();
    const pins = await attGet<Record<string, string>>(ATT_PINS_KEY, {});
    const id = Object.entries(pins ?? {}).find(([, p]) => p === pin)?.[0];
    if (!/^\d{4}$/.test(pin) || !id) return Response.json({ ok: false, error: "Wrong PIN" });
    const staff = await attStaff();
    const m = staff.find((x) => x.id === Number(id));
    if (!m) return Response.json({ ok: false, error: "Wrong PIN" });
    const { punch, repeat } = await attPunch(m.id, m.full_name, undefined, "PIN");
    return Response.json({ ok: true, punch, repeat, pin: true });
  }
  // Registering / removing faces needs the PIN.
  if (String(form.get("pin") ?? "") !== k.pin) return Response.json({ ok: false, error: "Wrong PIN" }, { status: 403 });
  if (intent === "pin") return Response.json({ ok: true });
  const faces = await attGet<AttFaces>(ATT_FACES_KEY, {});
  const next: AttFaces = { ...(faces && typeof faces === "object" ? faces : {}) };
  if (intent === "enroll") {
    const staffId = Number(form.get("staffId"));
    const name = String(form.get("name") ?? "").trim().slice(0, 80);
    let d: number[][] = [];
    try { d = JSON.parse(String(form.get("d") ?? "[]")); } catch { /* bad */ }
    d = (Array.isArray(d) ? d : []).filter((v) => Array.isArray(v) && v.length === 128).map((v) => v.map((x) => Math.round(Number(x) * 10000) / 10000)).slice(0, 8);
    if (!staffId || !name || !d.length) return Response.json({ ok: false, error: "No face captured" }, { status: 400 });
    next[String(staffId)] = { name, d, at: new Date().toISOString() };
    await attSet(ATT_FACES_KEY, next);
    return Response.json({ ok: true });
  }
  if (intent === "forget") {
    delete next[String(Number(form.get("staffId")))];
    await attSet(ATT_FACES_KEY, next);
    return Response.json({ ok: true });
  }
  return Response.json({ ok: false, error: "Unknown" }, { status: 400 });
}

// ── Browser side ──
declare global { interface Window { faceapi?: any } } // eslint-disable-line @typescript-eslint/no-explicit-any
const MATCH = 0.5; // face distance below this = same person
const SCAN_MS = 4000; // give up after this long

function loadFaceApi(): Promise<any> { // eslint-disable-line @typescript-eslint/no-explicit-any
  if (window.faceapi) return Promise.resolve(window.faceapi);
  return new Promise((res, rej) => {
    const s = document.createElement("script");
    s.src = "/face/face-api.js";
    s.onload = () => res(window.faceapi);
    s.onerror = () => rej(new Error("Could not load face-api"));
    document.head.appendChild(s);
  });
}
let audio: AudioContext | null = null;
// iPad Safari only plays sound after a tap: open the audio on the first press.
function unlockAudio() {
  try {
    audio ||= new (window.AudioContext || (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext)();
    if (audio.state === "suspended") void audio.resume();
  } catch { /* no sound */ }
}
function sound(ok: boolean) {
  try {
    audio ||= new (window.AudioContext || (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext)();
    const tones = ok ? [[1318, 0], [1760, 0.13]] : [[220, 0], [180, 0.18]];
    for (const [f, t] of tones) {
      const o = audio.createOscillator(), g = audio.createGain();
      o.type = ok ? "sine" : "square"; o.frequency.value = f;
      const st = audio.currentTime + t;
      g.gain.setValueAtTime(0.0001, st); g.gain.exponentialRampToValueAtTime(ok ? 0.35 : 0.2, st + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, st + (ok ? 0.35 : 0.3));
      o.connect(g).connect(audio.destination); o.start(st); o.stop(st + 0.4);
    }
  } catch { /* no sound */ }
}
const dist = (a: number[] | Float32Array, b: number[]) => { let s = 0; for (let i = 0; i < 128; i++) { const x = a[i] - b[i]; s += x * x; } return Math.sqrt(s); };
const timeOf = (iso: string) => new Date(iso).toLocaleTimeString("en-IN", { hour: "numeric", minute: "2-digit", timeZone: "Asia/Kolkata" });

type Result = { ok: true; name: string; kind: "in" | "out"; at: string; repeat?: boolean; pin?: boolean } | { ok: false; msg: string };

export default function AttendanceKiosk() {
  const data = useLoaderData<typeof loader>();
  const videoRef = useRef<HTMLVideoElement>(null);
  const [ready, setReady] = useState<"loading" | "ready" | "error">("loading");
  const [err, setErr] = useState("");
  const [scanning, setScanning] = useState(false);
  const [progress, setProgress] = useState(0);
  const [result, setResult] = useState<Result | null>(null);
  const [today, setToday] = useState(data.today);
  const [faces, setFaces] = useState(data.faces);
  const [clock, setClock] = useState("");
  const [admin, setAdmin] = useState<{ pin: string } | null>(null);
  const [pinAsk, setPinAsk] = useState(false);
  const [pinText, setPinText] = useState("");
  const [enrolling, setEnrolling] = useState<{ id: number; name: string } | null>(null);
  const [q, setQ] = useState("");
  const punchF = useFetcher<{ ok: boolean; punch?: { kind: "in" | "out"; at: string; name: string; staffId: number }; repeat?: boolean; pin?: boolean; error?: string }>();
  const [pinPad, setPinPad] = useState(false);
  const [pinDigits, setPinDigits] = useState("");
  const pressDigit = (d: string) => {
    unlockAudio();
    const next = (pinDigits + d).slice(0, 4);
    setPinDigits(next);
    if (next.length === 4) { punchF.submit({ intent: "punch_pin", staffPin: next }, { method: "post" }); setPinPad(false); setPinDigits(""); setScanning(true); setProgress(0.6); }
  };
  const adminF = useFetcher<{ ok: boolean; error?: string }>();
  const pinF = useFetcher<{ ok: boolean; error?: string }>();
  const pinTried = useRef("");
  useEffect(() => {
    if (pinF.state !== "idle" || !pinF.data || !pinTried.current) return;
    if (pinF.data.ok) { setAdmin({ pin: pinTried.current }); setPinAsk(false); } else sound(false);
    pinTried.current = ""; setPinText("");
  }, [pinF.state, pinF.data]);

  useEffect(() => { const t = () => setClock(new Date().toLocaleTimeString("en-IN", { hour: "numeric", minute: "2-digit", second: "2-digit", timeZone: "Asia/Kolkata" })); t(); const i = setInterval(t, 1000); return () => clearInterval(i); }, []);
  useEffect(() => { setFaces(data.faces); setToday(data.today); }, [data]);

  // Models + camera once; kept warm so each scan is instant.
  useEffect(() => {
    let stream: MediaStream | null = null;
    (async () => {
      try {
        const fa = await loadFaceApi();
        await Promise.all([fa.nets.tinyFaceDetector.loadFromUri("/face/model"), fa.nets.faceLandmark68Net.loadFromUri("/face/model"), fa.nets.faceRecognitionNet.loadFromUri("/face/model")]);
        stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "user", width: { ideal: 640 }, height: { ideal: 480 } }, audio: false });
        if (videoRef.current) { videoRef.current.srcObject = stream; await videoRef.current.play().catch(() => {}); }
        // Warm-up run so the first real scan is fast.
        if (videoRef.current) await fa.detectSingleFace(videoRef.current, new fa.TinyFaceDetectorOptions({ inputSize: 224 })).withFaceLandmarks().withFaceDescriptor().catch(() => null);
        setReady("ready");
      } catch (e) {
        setErr(e instanceof Error ? e.message : String(e)); setReady("error");
      }
    })();
    return () => { stream?.getTracks().forEach((t) => t.stop()); };
  }, []);

  // One descriptor from the camera, retrying until a face is seen or time runs out.
  const readFace = useCallback(async (until: number, onTick: (p: number) => void, start: number): Promise<{ d: Float32Array; score: number } | null> => {
    const fa = window.faceapi;
    while (Date.now() < until) {
      onTick(Math.min(0.9, (Date.now() - start) / 1200));
      const v = videoRef.current;
      if (v && v.readyState >= 2) {
        const r = await fa.detectSingleFace(v, new fa.TinyFaceDetectorOptions({ inputSize: 320, scoreThreshold: 0.5 })).withFaceLandmarks().withFaceDescriptor().catch(() => null);
        if (r?.descriptor) return { d: r.descriptor, score: r.detection.score };
      }
      await new Promise((res) => setTimeout(res, 60));
    }
    return null;
  }, []);

  const finish = (r: Result) => {
    setProgress(1); setResult(r); sound(r.ok); setScanning(false);
    setTimeout(() => { setResult(null); setProgress(0); }, r.ok ? 2600 : 2200);
  };

  const scan = async () => {
    if (ready !== "ready" || scanning) return;
    unlockAudio();
    setResult(null); setScanning(true); setProgress(0.05);
    const start = Date.now();
    const got = await readFace(start + SCAN_MS, setProgress, start);
    if (!got) return finish({ ok: false, msg: "No face seen — stand in front and look at the screen" });
    let best: { id: number; name: string; dd: number } | null = null;
    for (const f of faces) for (const d of f.d) { const dd = dist(got.d, d); if (!best || dd < best.dd) best = { id: f.id, name: f.name, dd }; }
    if (!best || best.dd > MATCH) return finish({ ok: false, msg: "Face not recognised — try again, or ask to be registered" });
    punchF.submit({ intent: "punch", staffId: String(best.id), dist: String(best.dd) }, { method: "post" });
    setProgress(0.95);
  };
  useEffect(() => {
    if (punchF.state !== "idle" || !punchF.data) return;
    const d = punchF.data;
    if (d.ok && d.punch) {
      finish({ ok: true, name: d.punch.name, kind: d.punch.kind, at: d.punch.at, repeat: d.repeat, pin: d.pin });
      if (!d.repeat) setToday((t) => [...t, { staffId: d.punch!.staffId, name: d.punch!.name, at: d.punch!.at, kind: d.punch!.kind, pin: !!d.pin }]);
    } else finish({ ok: false, msg: d.error || "Could not save — try again" });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [punchF.state, punchF.data]);

  // Register a face: 5 good reads, a second apart in time, averaged into the store.
  const enroll = async (m: { id: number; name: string }) => {
    if (!admin || ready !== "ready") return;
    unlockAudio();
    setEnrolling(m); setResult(null); setScanning(true); setProgress(0);
    const ds: number[][] = [];
    const start = Date.now();
    while (ds.length < 5 && Date.now() - start < 15000) {
      const got = await readFace(Date.now() + 3000, () => {}, start);
      if (got) { ds.push(Array.from(got.d)); setProgress(ds.length / 5); }
      await new Promise((r) => setTimeout(r, 250));
    }
    setScanning(false); setEnrolling(null);
    if (ds.length < 3) return finish({ ok: false, msg: `Couldn't read ${m.name}'s face well — better light, look straight, try again` });
    adminF.submit({ intent: "enroll", pin: admin.pin, staffId: String(m.id), name: m.name, d: JSON.stringify(ds) }, { method: "post" });
    setFaces((f) => [...f.filter((x) => x.id !== m.id), { id: m.id, name: m.name, d: ds }]);
    finish({ ok: true, name: `${m.name} registered`, kind: "in", at: "" });
  };

  const R = 150, C = 2 * Math.PI * (R - 8);
  const ring = result ? (result.ok ? "#16a34a" : "#dc2626") : "#14b8a6";
  const inNow = new Map<number, { name: string; kind: "in" | "out"; at: string; first: string; pin: boolean }>();
  for (const p of today) { const cur = inNow.get(p.staffId); inNow.set(p.staffId, { name: p.name, kind: p.kind, at: p.at, first: cur?.first ?? p.at, pin: (cur?.pin ?? false) || !!p.pin }); }
  const present = [...inNow.values()].sort((a, b) => a.first.localeCompare(b.first));
  const registered = new Set(faces.map((f) => f.id));

  return (
    <div style={{ minHeight: "100vh", background: "#0f172a", color: "#fff", fontFamily: "system-ui, -apple-system, sans-serif", display: "flex", userSelect: "none", WebkitUserSelect: "none" }}>
      <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 22, padding: 20 }}>
        <div style={{ fontSize: 46, fontWeight: 800, letterSpacing: 1 }}>{clock}</div>
        <div style={{ position: "relative", width: R * 2, height: R * 2 }}>
          <video ref={videoRef} playsInline muted style={{ position: "absolute", inset: 14, width: R * 2 - 28, height: R * 2 - 28, objectFit: "cover", borderRadius: "50%", transform: "scaleX(-1)", background: "#1e293b" }} />
          <svg width={R * 2} height={R * 2} style={{ position: "absolute", inset: 0, transform: "rotate(-90deg)" }}>
            <circle cx={R} cy={R} r={R - 8} stroke="#334155" strokeWidth={10} fill="none" />
            <circle cx={R} cy={R} r={R - 8} stroke={ring} strokeWidth={10} fill="none" strokeLinecap="round" strokeDasharray={C} strokeDashoffset={C * (1 - progress)} style={{ transition: "stroke-dashoffset 0.15s linear, stroke 0.2s" }} />
          </svg>
          {result && (
            <div style={{ position: "absolute", inset: 14, borderRadius: "50%", background: result.ok ? "rgba(22,163,74,0.85)" : "rgba(220,38,38,0.85)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 130, fontWeight: 900 }}>{result.ok ? "✓" : "✕"}</div>
          )}
        </div>
        <div style={{ minHeight: 90, textAlign: "center" }}>
          {result?.ok ? (
            <>
              <div style={{ fontSize: 38, fontWeight: 800 }}>{result.name}</div>
              {result.at && <div style={{ fontSize: 26, color: result.kind === "in" ? "#86efac" : "#fcd34d", fontWeight: 800 }}>{result.kind === "in" ? "IN" : "OUT"} · {timeOf(result.at)}{result.pin ? " · by PIN" : ""}{result.repeat ? " (already done)" : ""}</div>}
            </>
          ) : result ? (
            <div style={{ fontSize: 24, color: "#fecaca", fontWeight: 700, maxWidth: 520 }}>{result.msg}</div>
          ) : enrolling ? (
            <div style={{ fontSize: 26, fontWeight: 700 }}>Registering {enrolling.name} — look at the screen, move your head a little</div>
          ) : scanning ? (
            <div style={{ fontSize: 26, fontWeight: 700, color: "#99f6e4" }}>Reading face…</div>
          ) : ready === "loading" ? (
            <div style={{ fontSize: 22, color: "#94a3b8" }}>Starting camera…</div>
          ) : ready === "error" ? (
            <div style={{ fontSize: 20, color: "#fecaca" }}>Camera / face reader didn't start: {err}. Allow the camera and reload.</div>
          ) : null}
        </div>
        <button type="button" onClick={scan} disabled={ready !== "ready" || scanning || !!admin}
          style={{ width: 420, maxWidth: "90vw", height: 110, borderRadius: 30, border: "none", background: ready === "ready" && !scanning ? "#14b8a6" : "#334155", color: "#fff", fontSize: 36, fontWeight: 900, boxShadow: "0 10px 30px rgba(20,184,166,0.35)", cursor: "pointer" }}>
          {scanning ? "…" : "👆 IN / OUT"}
        </button>
        <button type="button" onClick={() => { unlockAudio(); setPinPad((v) => !v); setPinDigits(""); }} disabled={scanning || !!admin}
          style={{ background: "transparent", border: "1px solid #475569", color: "#cbd5e1", borderRadius: 14, padding: "10px 22px", fontSize: 18, fontWeight: 700 }}>🔢 Face not working? Use PIN</button>
        {pinPad && (
          <div style={{ background: "#1e293b", borderRadius: 18, padding: 16, display: "flex", flexDirection: "column", alignItems: "center", gap: 10 }}>
            <div style={{ display: "flex", gap: 10 }}>{[0, 1, 2, 3].map((i) => <span key={i} style={{ width: 22, height: 22, borderRadius: "50%", background: i < pinDigits.length ? "#14b8a6" : "#334155" }} />)}</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 84px)", gap: 10 }}>
              {["1", "2", "3", "4", "5", "6", "7", "8", "9", "⌫", "0", "✕"].map((k) => (
                <button key={k} type="button" onClick={() => (k === "⌫" ? setPinDigits((d) => d.slice(0, -1)) : k === "✕" ? (setPinPad(false), setPinDigits("")) : pressDigit(k))}
                  style={{ height: 70, borderRadius: 16, border: "none", background: "#334155", color: "#fff", fontSize: 30, fontWeight: 800 }}>{k}</button>
              ))}
            </div>
          </div>
        )}
      </div>

      {/* Right: today's list, or the register panel (⚙ + PIN). */}
      <div style={{ width: 330, background: "#111827", borderLeft: "1px solid #1f2937", padding: 16, display: "flex", flexDirection: "column", gap: 10, overflow: "hidden" }}>
        <div style={{ display: "flex", alignItems: "center" }}>
          <div style={{ fontSize: 18, fontWeight: 800 }}>{admin ? "Register faces" : `Today · ${present.filter((p) => p.kind === "in").length} in`}</div>
          <button type="button" onClick={() => (admin ? setAdmin(null) : setPinAsk(true))} style={{ marginLeft: "auto", background: "transparent", border: "1px solid #374151", color: "#9ca3af", borderRadius: 8, padding: "4px 10px", fontSize: 16 }}>{admin ? "Done" : "⚙"}</button>
        </div>
        {pinAsk && !admin && (
          <div style={{ display: "flex", gap: 6 }}>
            <input value={pinText} onChange={(e) => setPinText(e.target.value)} inputMode="numeric" type="password" placeholder="PIN" style={{ flex: 1, fontSize: 20, padding: 8, borderRadius: 8, border: "none" }} />
            <button type="button" onClick={() => { unlockAudio(); pinTried.current = pinText; pinF.submit({ intent: "pin", pin: pinText }, { method: "post" }); }} style={{ background: "#14b8a6", border: "none", color: "#fff", borderRadius: 8, padding: "0 14px", fontWeight: 800 }}>OK</button>
          </div>
        )}
        {admin ? (
          <>
            <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search name" style={{ fontSize: 16, padding: 8, borderRadius: 8, border: "none" }} />
            <div style={{ fontSize: 12, color: "#9ca3af" }}>{registered.size} of {data.staff.length} registered. Tap a name, the person looks at the camera.</div>
            <div style={{ overflowY: "auto", flex: 1 }}>
              {data.staff.filter((m) => !q || m.name.toLowerCase().includes(q.toLowerCase())).map((m) => (
                <div key={m.id} style={{ display: "flex", alignItems: "center", gap: 6, padding: "7px 0", borderBottom: "1px solid #1f2937" }}>
                  <button type="button" disabled={scanning} onClick={() => enroll({ id: m.id, name: m.name })} style={{ flex: 1, textAlign: "left", background: "transparent", border: "none", color: "#fff", fontSize: 16, fontWeight: 700 }}>
                    {registered.has(m.id) ? "✅" : "⬜"} {m.name} <span style={{ fontSize: 12, color: "#6b7280", fontWeight: 500 }}>{m.dept}</span>
                  </button>
                  {registered.has(m.id) && <button type="button" onClick={() => { adminF.submit({ intent: "forget", pin: admin.pin, staffId: String(m.id) }, { method: "post" }); setFaces((f) => f.filter((x) => x.id !== m.id)); }} style={{ background: "transparent", border: "none", color: "#f87171", fontSize: 13 }}>remove</button>}
                </div>
              ))}
            </div>
          </>
        ) : (
          <div style={{ overflowY: "auto", flex: 1 }}>
            {present.length === 0 ? <div style={{ color: "#6b7280", fontSize: 15 }}>Nobody yet today.</div> : present.map((p) => (
              <div key={p.name} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: "1px solid #1f2937", fontSize: 16 }}>
                <span style={{ fontWeight: 700, color: p.kind === "in" ? "#fff" : "#6b7280" }}>{p.kind === "in" ? "🟢" : "⚪"} {p.name}{p.pin ? " 🔢" : ""}</span>
                <span style={{ color: "#9ca3af" }}>{timeOf(p.first)}{p.kind === "out" ? ` – ${timeOf(p.at)}` : ""}</span>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

// The kiosk keeps its own state; don't reload staff and faces after each punch.
export const shouldRevalidate = () => false;
