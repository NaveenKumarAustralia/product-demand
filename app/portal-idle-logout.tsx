import { useEffect } from "react";

/**
 * Logs out after 2 hours without a click, key, scroll or touch (Koku, 1 Jan 2027),
 * so the next person at a shared computer has to log in as themselves.
 * All tabs share one "last used" time. While someone is working the login is
 * renewed; if every tab is closed, it simply runs out on the server.
 */
const IDLE_MS = 2 * 60 * 60 * 1000;
const RENEW_MS = 5 * 60 * 1000;
const KEY = "portal-last-used";

export function IdleLogout() {
  useEffect(() => {
    let last = Date.now();
    let renewed = 0;
    let busy = false;
    let written = 0;
    let done = false;
    const lastUsed = () => {
      try { return Math.max(last, Number(localStorage.getItem(KEY)) || 0); } catch { return last; }
    };
    const leave = async () => {
      if (done) return;
      done = true;
      await fetch("/api/portal-session", { method: "POST", body: new URLSearchParams({ op: "logout" }) }).catch(() => {});
      window.location.assign("/portal");
    };
    const renew = async () => {
      if (busy || done || Date.now() - renewed < RENEW_MS) return;
      busy = true;
      try {
        const r = await fetch("/api/portal-session", { method: "POST", body: new URLSearchParams({ op: "renew" }) });
        if (r.ok) renewed = Date.now();
        else if (r.status === 401) { done = true; window.location.assign("/portal"); }
      } catch { /* offline: the next click tries again */ } finally { busy = false; }
    };
    const used = () => {
      // Waking a sleeping computer: the click that wakes it must not count as use.
      if (Date.now() - lastUsed() >= IDLE_MS) { void leave(); return; }
      last = Date.now();
      if (last - written > 10_000) { written = last; try { localStorage.setItem(KEY, String(last)); } catch { /* private mode */ } }
      void renew();
    };
    const check = () => { if (Date.now() - lastUsed() >= IDLE_MS) void leave(); };
    const events = ["pointerdown", "keydown", "wheel", "touchstart", "input"] as const;
    for (const e of events) window.addEventListener(e, used, { passive: true, capture: true });
    document.addEventListener("visibilitychange", check);
    const timer = window.setInterval(check, 30_000);
    used(); // opening the page counts as use
    return () => {
      for (const e of events) window.removeEventListener(e, used, { capture: true });
      document.removeEventListener("visibilitychange", check);
      window.clearInterval(timer);
    };
  }, []);
  return null;
}
