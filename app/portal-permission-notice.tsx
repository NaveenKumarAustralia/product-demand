import { useEffect, useState } from "react";

/**
 * Says so when the server refuses a save because of a box in Settings → Users.
 * Most table cells save quietly, so without this a refused change would look
 * saved until the next reload.
 */
export function PermissionNotice() {
  const [text, setText] = useState("");
  useEffect(() => {
    const original = window.fetch;
    const wrapped: typeof window.fetch = async (...args) => {
      const res = await original(...args);
      if (res.status === 403) {
        // React Router drops our headers on .data replies, so read the body.
        const body = await res.clone().text().catch(() => "");
        if (!body.includes("permissionDenied")) return res;
        const m = /(आप(?:को)?[^"\\]{5,160})/.exec(body);
        setText(m ? m[1] : "इसकी permission नहीं है, save नहीं हुआ। Not allowed, nothing was saved.");
      }
      return res;
    };
    window.fetch = wrapped;
    return () => { if (window.fetch === wrapped) window.fetch = original; };
  }, []);
  if (!text) return null;
  return (
    <div role="alert" style={{ position: "fixed", left: "50%", bottom: 24, transform: "translateX(-50%)", zIndex: 5000, width: "min(460px, calc(100vw - 32px))", boxSizing: "border-box", background: "#7f1d1d", color: "#fff", borderRadius: 10, padding: "12px 14px", display: "flex", gap: 12, alignItems: "center", fontFamily: "Inter, system-ui, sans-serif", fontSize: 15, lineHeight: 1.4, boxShadow: "0 10px 30px rgba(0,0,0,0.3)" }}>
      <span style={{ flex: 1 }}>{text} ये बदलाव save नहीं हुआ।</span>
      <button type="button" onClick={() => window.location.reload()} style={{ flexShrink: 0, border: "1px solid #fff", background: "transparent", color: "#fff", borderRadius: 8, padding: "8px 12px", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>ठीक है</button>
    </div>
  );
}
