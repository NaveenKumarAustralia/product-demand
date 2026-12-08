// Collections → Yearly overview. Year tabs across the top; twelve month lines,
// each opening to show that month's releases (date, collection name or
// "Unnamed collection", release number, products, notes). Intents are
// prefixed `cc_` and handled by the action in app/routes/portal._index.tsx.

import { useMemo, useState } from "react";
import { useFetcher, useSearchParams } from "react-router";

export type CalendarRelease = {
  id: string;
  month: string;
  date: string | null;
  name: string | null;
  release: string | null;
  collectionId: number | null;
  collectionName: string | null;
  products: string[];
  notes: string;
  updatedAt: string;
  updatedBy: string | null;
};
type CollectionOption = { id: number; name: string };
type ReleaseProducts = Record<number, Record<string, string[]>>;   // sheet id → release → product names

// Same matching as the server: "1", "One", "R1", "Release 1" → "1".
const WORDS: Record<string, string> = { one: "1", two: "2", three: "3", four: "4", five: "5", six: "6", seven: "7", eight: "8", nine: "9", ten: "10", eleven: "11", twelve: "12" };
function releaseKey(v: unknown): string {
  const t = String(v ?? "").trim().toLowerCase();
  if (!t) return "";
  for (const [w, n] of Object.entries(WORDS)) if (new RegExp(`\\b${w}\\b`).test(t)) return n;
  const d = t.match(/\d+/);
  return d ? String(Number(d[0])) : t;
}
// Collections sheets open in a new tab, with a way back to the Yearly overview.
const sheetHref = (id: number) => `/portal?page=collections&collectionId=${id}&from=yearly`;

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const TEAL = "#006061";

const ui = {
  tab: (on: boolean): React.CSSProperties => ({ padding: "7px 16px", borderRadius: 8, border: `1px solid ${on ? TEAL : "#d1d5db"}`, background: on ? TEAL : "#fff", color: on ? "#fff" : "#374151", fontWeight: 700, fontSize: 14, cursor: "pointer" }),
  card: { background: "#fff", border: "1px solid #e5e7eb", borderRadius: 10 } as React.CSSProperties,
  btn: { padding: "6px 12px", borderRadius: 7, border: "1px solid #d1d5db", background: "#fff", color: "#374151", fontSize: 13, fontWeight: 600, cursor: "pointer" } as React.CSSProperties,
  primary: { padding: "6px 14px", borderRadius: 7, border: `1px solid ${TEAL}`, background: TEAL, color: "#fff", fontSize: 13, fontWeight: 700, cursor: "pointer" } as React.CSSProperties,
  input: { width: "100%", boxSizing: "border-box", padding: "7px 10px", borderRadius: 7, border: "1px solid #d1d5db", fontSize: 13, background: "#fff" } as React.CSSProperties,
  label: { display: "flex", flexDirection: "column", gap: 4, fontSize: 12, fontWeight: 700, color: "#4b5563" } as React.CSSProperties,
  chip: { display: "inline-block", padding: "2px 9px", borderRadius: 99, background: "#e6f0f0", color: TEAL, fontSize: 12, fontWeight: 700, whiteSpace: "nowrap" } as React.CSSProperties,
  unnamed: { display: "inline-block", padding: "2px 9px", borderRadius: 99, background: "#f3f4f6", color: "#6b7280", fontSize: 12, fontWeight: 700, fontStyle: "italic", whiteSpace: "nowrap" } as React.CSSProperties,
};

const titleOf = (r: { name: string | null; release: string | null }) =>
  `${r.name || "Unnamed collection"}${r.release ? ` · Release ${r.release}` : ""}`;
const dayLabel = (iso: string) =>
  new Date(`${iso}T00:00:00`).toLocaleDateString("en-AU", { weekday: "short", day: "numeric", month: "short", year: "numeric" });

export function CollectionCalendarPanel({ releases, collections, releaseProducts = {}, canEdit }: { releases: CalendarRelease[]; collections: CollectionOption[]; releaseProducts?: ReleaseProducts; canEdit: boolean }) {
  const [searchParams, setSearchParams] = useSearchParams();
  const thisYear = new Date().getFullYear();
  // One or more years. Opens on the current year; tick others to compare side by side.
  const picked = (searchParams.get("ccYears") || "").split(",").map(Number).filter((y) => y > 2000);
  const selected = picked.length ? [...new Set(picked)].sort() : [thisYear];
  const year = selected[0];
  const years = useMemo(() => {
    const set = new Set<number>([thisYear - 1, thisYear, thisYear + 1, ...selected]);
    for (const r of releases) set.add(Number(r.month.slice(0, 4)));
    return [...set].sort();
  }, [releases, thisYear, selected.join(",")]); // eslint-disable-line react-hooks/exhaustive-deps
  const setYears = (ys: number[]) => setSearchParams((prev) => { const n = new URLSearchParams(prev); n.set("ccYears", [...new Set(ys)].sort().join(",")); n.delete("ccYear"); return n; }, { preventScrollReset: true });
  const toggleYear = (y: number) => setYears(selected.includes(y) ? (selected.length > 1 ? selected.filter((x) => x !== y) : selected) : [...selected, y]);
  const setYear = (y: number) => setYears([y]);
  const [open, setOpen] = useState<Record<string, boolean>>({});
  const [editing, setEditing] = useState<string | null>(null);   // release id, or "new:YYYY-MM"

  const byMonth = useMemo(() => {
    const m = new Map<string, CalendarRelease[]>();
    for (const r of releases) { if (!m.has(r.month)) m.set(r.month, []); m.get(r.month)!.push(r); }
    return m;
  }, [releases]);
  const yearCount = releases.filter((r) => r.month.startsWith(`${year}-`)).length;
  const compare = selected.length > 1;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 14, width: "100%" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
        {years.map((y) => (
          <span key={y} style={{ display: "inline-flex" }}>
            <button type="button" style={{ ...ui.tab(selected.includes(y)), borderTopRightRadius: 0, borderBottomRightRadius: 0 }} onClick={() => setYear(y)} title={`Show ${y}`}>{y}</button>
            <button type="button" onClick={() => toggleYear(y)} title={selected.includes(y) ? `Take ${y} out of the comparison` : `Compare ${y} alongside`}
              style={{ ...ui.tab(selected.includes(y)), borderLeft: "none", borderTopLeftRadius: 0, borderBottomLeftRadius: 0, padding: "7px 9px" }}>
              {selected.includes(y) ? (compare ? "✓" : "＋") : "＋"}
            </button>
          </span>
        ))}
        <button type="button" style={{ ...ui.btn, borderStyle: "dashed" }} onClick={() => setYear(years[years.length - 1] + 1)} title="Start planning the next year">+ {years[years.length - 1] + 1}</button>
        <span style={{ fontSize: 12, color: "#6b7280" }}>Click a year to view it. Click ＋ to compare years side by side.</span>
        {!compare && <span style={{ marginLeft: "auto", fontSize: 13, color: "#6b7280" }}>
          {yearCount ? `${yearCount} release${yearCount === 1 ? "" : "s"} in ${year}` : `Nothing planned for ${year} yet`}
          {" · "}
          <button type="button" style={{ background: "none", border: "none", color: TEAL, fontWeight: 700, cursor: "pointer", padding: 0, fontSize: 13 }}
            onClick={() => setOpen(Object.fromEntries(MONTHS.map((_, i) => [`${year}-${String(i + 1).padStart(2, "0")}`, true])))}>Open all</button>
          {" · "}
          <button type="button" style={{ background: "none", border: "none", color: TEAL, fontWeight: 700, cursor: "pointer", padding: 0, fontSize: 13 }}
            onClick={() => setOpen({})}>Close all</button>
        </span>}
      </div>

      {compare ? (
        <CompareYears years={selected} byMonth={byMonth} onOpen={(y, ym) => { setYear(y); setOpen({ [ym]: true }); }} />
      ) : (
      <div style={{ ...ui.card, overflow: "hidden" }}>
        {MONTHS.map((label, i) => {
          const ym = `${year}-${String(i + 1).padStart(2, "0")}`;
          const list = byMonth.get(ym) ?? [];
          const isOpen = !!open[ym] || editing === `new:${ym}` || list.some((r) => r.id === editing);
          return (
            <div key={ym} style={{ borderTop: i ? "1px solid #f0f0f0" : "none" }}>
              <button type="button" onClick={() => setOpen((o) => ({ ...o, [ym]: !isOpen }))}
                style={{ width: "100%", display: "flex", alignItems: "center", gap: 12, padding: "11px 14px", background: isOpen ? "#f8fafa" : "#fff", border: "none", cursor: "pointer", textAlign: "left" }}>
                <span style={{ width: 14, color: "#9ca3af", fontSize: 11 }}>{isOpen ? "▾" : "▸"}</span>
                <span style={{ width: 96, fontWeight: 800, color: "#111827", fontSize: 14 }}>{label}</span>
                <span style={{ display: "flex", gap: 6, flexWrap: "wrap", flex: 1 }}>
                  {list.length === 0 && <span style={{ fontSize: 13, color: "#9ca3af" }}>No releases</span>}
                  {list.map((r) => (
                    <span key={r.id} style={r.name ? ui.chip : ui.unnamed}>
                      {r.date ? `${Number(r.date.slice(8))} · ` : ""}{titleOf(r)}
                    </span>
                  ))}
                </span>
              </button>

              {isOpen && (
                <div style={{ padding: "4px 14px 14px 40px", display: "flex", flexDirection: "column", gap: 8, background: "#f8fafa" }}>
                  {list.map((r) => editing === r.id
                    ? <ReleaseForm key={r.id} release={r} month={ym} collections={collections} releaseProducts={releaseProducts} onDone={() => setEditing(null)} />
                    : <ReleaseRow key={r.id} release={r} canEdit={canEdit} onEdit={() => setEditing(r.id)} />)}
                  {editing === `new:${ym}`
                    ? <ReleaseForm month={ym} collections={collections} releaseProducts={releaseProducts} onDone={() => setEditing(null)} />
                    : canEdit && (
                      <div><button type="button" style={ui.btn} onClick={() => setEditing(`new:${ym}`)}>+ Add a release in {label}</button></div>
                    )}
                </div>
              )}
            </div>
          );
        })}
      </div>
      )}
      <p style={{ fontSize: 12, color: "#6b7280", margin: 0 }}>
        Release dates here also show in the growth engine's marketing calendar. Product activation will be scheduled from the release date.
      </p>
    </div>
  );
}

function ReleaseRow({ release: r, canEdit, onEdit }: { release: CalendarRelease; canEdit: boolean; onEdit: () => void }) {
  const [showProducts, setShowProducts] = useState(false);
  return (
    <div style={{ ...ui.card, padding: "10px 12px", display: "flex", gap: 14, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div style={{ width: 150, fontSize: 13, fontWeight: 700, color: r.date ? "#111827" : "#b45309" }}>
        {r.date ? dayLabel(r.date) : "Date not set yet"}
      </div>
      <div style={{ flex: 1, minWidth: 220, display: "flex", flexDirection: "column", gap: 4 }}>
        <div style={{ fontSize: 14, fontWeight: 800, color: r.name ? "#111827" : "#6b7280", fontStyle: r.name ? "normal" : "italic" }}>{titleOf(r)}</div>
        {r.collectionId && (
          <a href={sheetHref(r.collectionId)} target="_blank" rel="noreferrer" style={{ fontSize: 12, color: TEAL, fontWeight: 600 }}>
            Open the {r.collectionName || "collection"} sheet ↗
          </a>
        )}
        {r.products.length > 0 && (
          <div style={{ fontSize: 13, color: "#374151" }}>
            <button type="button" onClick={() => setShowProducts((s) => !s)} style={{ background: "none", border: "none", padding: 0, color: "#374151", cursor: "pointer", fontWeight: 600, fontSize: 13 }}>
              {showProducts ? "▾" : "▸"} {r.products.length} product{r.products.length === 1 ? "" : "s"}
            </button>
            {showProducts && <ul style={{ margin: "4px 0 0", paddingLeft: 18 }}>{r.products.map((p, i) => <li key={i}>{p}</li>)}</ul>}
          </div>
        )}
        {r.notes && <div style={{ fontSize: 12, color: "#4b5563", whiteSpace: "pre-wrap" }}>{r.notes}</div>}
      </div>
      {canEdit && <button type="button" style={ui.btn} onClick={onEdit}>Edit</button>}
    </div>
  );
}

function ReleaseForm({ release, month, collections, releaseProducts, onDone }: { release?: CalendarRelease; month: string; collections: CollectionOption[]; releaseProducts: ReleaseProducts; onDone: () => void }) {
  const fetcher = useFetcher();
  const [date, setDate] = useState(release?.date ?? "");
  const [name, setName] = useState(release?.name ?? "");
  const [rel, setRel] = useState(release?.release ?? "");
  const [collectionId, setCollectionId] = useState(release?.collectionId ? String(release.collectionId) : "");
  const [products, setProducts] = useState((release?.products ?? []).join("\n"));
  const [notes, setNotes] = useState(release?.notes ?? "");
  const [askDelete, setAskDelete] = useState(false);
  const busy = fetcher.state !== "idle";
  const sheetName = (id: string) => collections.find((c) => String(c.id) === id)?.name ?? "";
  const sheetProducts = (id: string, r: string) => (id && releaseKey(r) ? releaseProducts[Number(id)]?.[releaseKey(r)] ?? [] : []);
  // Picking a sheet fills in the name (unless you've typed your own), and a
  // sheet + release number fills in that release's products from the sheet.
  const chooseSheet = (id: string) => {
    if (!name.trim() || name === sheetName(collectionId)) setName(sheetName(id));
    fillProducts(id, rel);
    setCollectionId(id);
  };
  const chooseRelease = (r: string) => { fillProducts(collectionId, r); setRel(r); };
  const fillProducts = (id: string, r: string) => {
    const before = sheetProducts(collectionId, rel).join("\n");
    const next = sheetProducts(id, r);
    if (next.length && (!products.trim() || products.trim() === before)) setProducts(next.join("\n"));
  };
  const found = sheetProducts(collectionId, rel);

  const save = () => {
    fetcher.submit({ intent: "cc_save_release", release: JSON.stringify({ id: release?.id, month, date: date || null, name, release: rel, collectionId: collectionId || null, products: products.split("\n"), notes }) }, { method: "post" });
    onDone();
  };
  const remove = () => {
    fetcher.submit({ intent: "cc_delete_release", id: release!.id }, { method: "post" });
    onDone();
  };
  const [y, m] = month.split("-").map(Number);
  const first = `${month}-01`;
  const last = `${month}-${String(new Date(y, m, 0).getDate()).padStart(2, "0")}`;

  return (
    <div style={{ ...ui.card, padding: 14, display: "flex", flexDirection: "column", gap: 12, borderColor: TEAL }}>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))", gap: 12 }}>
        <label style={ui.label}>Release date
          <input type="date" value={date} min={first} max={last} onChange={(e) => setDate(e.target.value)} style={ui.input} />
          <span style={{ fontWeight: 400, color: "#6b7280" }}>Leave blank until it's set</span>
        </label>
        <label style={ui.label}>Collections – Current sheet
          <select value={collectionId} onChange={(e) => chooseSheet(e.target.value)} style={ui.input}>
            <option value="">Not linked</option>
            {collections.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          {collectionId && (
            <a href={sheetHref(Number(collectionId))} target="_blank" rel="noreferrer" style={{ fontWeight: 600, color: TEAL }}>Open this sheet ↗</a>
          )}
        </label>
        <label style={ui.label}>Collection name
          <input value={name} onChange={(e) => setName(e.target.value)} placeholder="Unnamed collection" style={ui.input} />
        </label>
        <label style={ui.label}>Release number
          <input value={rel} onChange={(e) => chooseRelease(e.target.value)} placeholder="e.g. 5" style={ui.input} />
          {collectionId && rel && (
            <span style={{ fontWeight: 400, color: found.length ? "#047857" : "#b45309" }}>
              {found.length ? `${found.length} product${found.length === 1 ? "" : "s"} in the sheet marked Release ${releaseKey(rel)}` : `Nothing in the sheet marked Release ${releaseKey(rel)} yet`}
            </span>
          )}
        </label>
      </div>
      <label style={ui.label}>Products <span style={{ fontWeight: 400, color: "#6b7280" }}>one per line (filled in from the sheet's Release column)</span>
        <textarea value={products} onChange={(e) => setProducts(e.target.value)} rows={4} style={{ ...ui.input, fontFamily: "inherit" }} placeholder={"Etta Wrap Dress Joy\nCeleste Top Joy"} />
      </label>
      <label style={ui.label}>Notes
        <textarea value={notes} onChange={(e) => setNotes(e.target.value)} rows={2} style={{ ...ui.input, fontFamily: "inherit" }} />
      </label>
      <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
        <button type="button" style={ui.primary} disabled={busy} onClick={save}>Save</button>
        <button type="button" style={ui.btn} onClick={onDone}>Cancel</button>
        {release && (askDelete ? (
          <span style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, color: "#374151", marginLeft: "auto" }}>
            Delete this release?
            <button type="button" style={{ ...ui.btn, borderColor: "#dc2626", color: "#dc2626" }} onClick={remove}>Yes, delete</button>
            <button type="button" style={ui.btn} onClick={() => setAskDelete(false)}>No</button>
          </span>
        ) : (
          <button type="button" style={{ ...ui.btn, marginLeft: "auto", color: "#dc2626" }} onClick={() => setAskDelete(true)}>Delete</button>
        ))}
      </div>
    </div>
  );
}

// Several years side by side: one row per month, one narrow column per year,
// so the same month lines up across years. Click a year's month to open it.
function CompareYears({ years, byMonth, onOpen }: { years: number[]; byMonth: Map<string, CalendarRelease[]>; onOpen: (year: number, ym: string) => void }) {
  return (
    <div style={{ ...ui.card, overflowX: "auto" }}>
      <div style={{ display: "grid", gridTemplateColumns: `110px repeat(${years.length}, minmax(180px, 1fr))`, minWidth: 110 + years.length * 180 }}>
        <div style={{ padding: "10px 12px", borderBottom: "1px solid #e5e7eb" }} />
        {years.map((y) => (
          <div key={y} style={{ padding: "10px 12px", borderBottom: "1px solid #e5e7eb", borderLeft: "1px solid #f0f0f0", fontWeight: 800, color: TEAL, fontSize: 15 }}>
            {y} <span style={{ fontWeight: 600, color: "#9ca3af", fontSize: 12 }}>{[...byMonth.entries()].filter(([k]) => k.startsWith(`${y}-`)).reduce((n, [, v]) => n + v.length, 0)} releases</span>
          </div>
        ))}
        {MONTHS.map((label, i) => {
          const mm = String(i + 1).padStart(2, "0");
          return [
            <div key={`m${mm}`} style={{ padding: "9px 12px", borderTop: i ? "1px solid #f0f0f0" : "none", fontWeight: 800, fontSize: 13, color: "#111827" }}>{label}</div>,
            ...years.map((y) => {
              const ym = `${y}-${mm}`;
              const list = byMonth.get(ym) ?? [];
              return (
                <button key={ym} type="button" onClick={() => onOpen(y, ym)} title={`Open ${label} ${y}`}
                  style={{ padding: "7px 10px", borderTop: i ? "1px solid #f0f0f0" : "none", borderLeft: "1px solid #f0f0f0", borderRight: "none", borderBottom: "none", background: "#fff", cursor: "pointer", textAlign: "left", display: "flex", flexDirection: "column", gap: 4, alignItems: "flex-start" }}>
                  {list.length === 0 && <span style={{ fontSize: 12, color: "#d1d5db" }}>—</span>}
                  {list.map((r) => (
                    <span key={r.id} style={{ ...(r.name ? ui.chip : ui.unnamed), whiteSpace: "normal" }}>
                      {r.date ? `${Number(r.date.slice(8))} · ` : ""}{titleOf(r)}
                    </span>
                  ))}
                </button>
              );
            }),
          ];
        })}
      </div>
    </div>
  );
}
