import { createFileRoute, Link } from "@tanstack/react-router";
import { useMemo, useState } from "react";
import {
  Search,
  Plus,
  Trash2,
  Copy,
  Pencil,
  ArrowUpRight,
  RefreshCw,
} from "lucide-react";
import { odata, useOData } from "@/lib/mock-odata";
import type { SessionStatus } from "@/lib/types";

export const Route = createFileRoute("/")({
  head: () => ({
    meta: [
      { title: "Succession Planning — Sessions" },
      { name: "description", content: "Plan, review, and track talent succession sessions across your organization." },
      { property: "og:title", content: "Succession Planning — Sessions" },
      { property: "og:description", content: "Plan, review, and track talent succession sessions across your organization." },
    ],
  }),
  component: Home,
});

const YEARS: (number | "all")[] = ["all", 2026, 2025, 2024];
const STATUSES: (SessionStatus | "all")[] = ["all", "Draft", "Active", "Completed", "Archived"];

const STATUS_STYLES: Record<SessionStatus, string> = {
  Draft: "bg-amber-500/20 text-amber-300 border-amber-500/30",
  Active: "bg-emerald-500/20 text-emerald-300 border-emerald-500/30",
  Completed: "bg-blue-500/20 text-blue-300 border-blue-500/30",
  Archived: "bg-slate-500/20 text-slate-300 border-slate-500/30",
};

// Deterministic card tint per session id
const CARD_TINTS = [
  "from-indigo-900/60 to-indigo-950/80 border-indigo-700/40",
  "from-emerald-900/60 to-emerald-950/80 border-emerald-700/40",
  "from-rose-900/60 to-rose-950/80 border-rose-700/40",
  "from-amber-900/60 to-amber-950/80 border-amber-700/40",
  "from-cyan-900/60 to-cyan-950/80 border-cyan-700/40",
  "from-violet-900/60 to-violet-950/80 border-violet-700/40",
];
function tintFor(id: string) {
  let h = 0;
  for (let i = 0; i < id.length; i++) h = (h * 31 + id.charCodeAt(i)) >>> 0;
  return CARD_TINTS[h % CARD_TINTS.length];
}

function Home() {
  const [year, setYear] = useState<number | "all">("all");
  const [status, setStatus] = useState<SessionStatus | "all">("all");
  const [search, setSearch] = useState("");
  const [sort, setSort] = useState<"newest" | "oldest" | "title">("newest");

  const sessions = useOData(() => odata.Sessions.list({ year, status, search, sort }).value);

  const grouped = useMemo(() => {
    const g: Record<number, typeof sessions> = {};
    for (const s of sessions) (g[s.year] ??= []).push(s);
    return Object.entries(g)
      .map(([y, list]) => ({ year: Number(y), list }))
      .sort((a, b) => b.year - a.year);
  }, [sessions]);

  const createNew = () => {
    const kinds = ["Q4 Review", "Talent Review", "Succession Workshop", "Executive Review"];
    const kind = kinds[Math.floor(Math.random() * kinds.length)];
    odata.Sessions.create(`${kind} ${Math.floor(Math.random() * 900) + 100}`, new Date().getFullYear());
  };

  return (
    <div className="min-h-screen bg-[#0b1020] text-slate-100">
      <div className="mx-auto max-w-[1400px] px-8 py-10">
        <header className="mb-8 flex items-start justify-between gap-6">
          <div>
            <h1 className="text-4xl font-bold tracking-tight">Succession Planning</h1>
            <p className="mt-1 text-sm text-slate-400">
              Consumes OData v4 (mock). Drag-and-drop talent across positions and tiers.
            </p>
          </div>
          <div className="flex items-center gap-3">
            <span className="text-sm text-slate-400">{sessions.length} session(s)</span>
            <button
              className="rounded-md border border-slate-700 p-2 text-slate-300 hover:bg-slate-800"
              onClick={() => setSearch("")}
              title="Reset"
            >
              <RefreshCw className="h-4 w-4" />
            </button>
            <button
              onClick={createNew}
              className="inline-flex items-center gap-2 rounded-md bg-violet-600 px-4 py-2 text-sm font-medium text-white hover:bg-violet-500"
            >
              <Plus className="h-4 w-4" /> New Session
            </button>
          </div>
        </header>

        <div className="mb-8 flex flex-wrap items-center gap-3 rounded-xl border border-slate-800 bg-slate-900/60 p-3">
          <div className="relative flex-1 min-w-[240px]">
            <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-500" />
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search sessions..."
              className="w-full rounded-md border border-slate-800 bg-slate-950 py-2 pl-9 pr-3 text-sm text-slate-100 placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-violet-500"
            />
          </div>
          <Select label="Year" value={String(year)} onChange={(v) => setYear(v === "all" ? "all" : Number(v))}
            options={YEARS.map((y) => ({ value: String(y), label: y === "all" ? "All Years" : String(y) }))}
          />
          <Select label="Status" value={status} onChange={(v) => setStatus(v as SessionStatus | "all")}
            options={STATUSES.map((s) => ({ value: s, label: s === "all" ? "All Statuses" : s }))}
          />
          <Select label="Sort" value={sort} onChange={(v) => setSort(v as any)}
            options={[
              { value: "newest", label: "Newest" },
              { value: "oldest", label: "Oldest" },
              { value: "title", label: "Title" },
            ]}
          />
        </div>

        {grouped.length === 0 ? (
          <div className="rounded-xl border border-dashed border-slate-800 py-16 text-center text-slate-500">
            No sessions match your filters.
          </div>
        ) : (
          grouped.map((g) => (
            <section key={g.year} className="mb-10">
              <h2 className="mb-4 text-lg font-semibold text-slate-300">{g.year}</h2>
              <div className="grid grid-cols-2 gap-4 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5">
                {g.list.map((s) => (
                  <div
                    key={s.id}
                    className={`group relative overflow-hidden rounded-xl border bg-gradient-to-br p-4 shadow-lg transition hover:-translate-y-0.5 hover:shadow-xl ${tintFor(s.id)}`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <h3 className="truncate text-base font-semibold text-white" title={s.title}>
                          {s.title}
                        </h3>
                        <p className="mt-0.5 text-xs text-slate-400">By {s.author}</p>
                      </div>
                      <div className="flex shrink-0 gap-1 opacity-0 transition group-hover:opacity-100">
                        <IconBtn title="Delete" onClick={() => odata.Sessions.remove(s.id)}>
                          <Trash2 className="h-3.5 w-3.5" />
                        </IconBtn>
                        <IconBtn title="Edit"><Pencil className="h-3.5 w-3.5" /></IconBtn>
                        <IconBtn title="Duplicate" onClick={() => odata.Sessions.duplicate(s.id)}>
                          <Copy className="h-3.5 w-3.5" />
                        </IconBtn>
                        <Link
                          to="/sessions/$sessionId"
                          params={{ sessionId: s.id }}
                          className="rounded p-1 text-slate-300 hover:bg-white/10 hover:text-white"
                          title="Open"
                        >
                          <ArrowUpRight className="h-3.5 w-3.5" />
                        </Link>
                      </div>
                    </div>
                    <Link
                      to="/sessions/$sessionId"
                      params={{ sessionId: s.id }}
                      className="absolute inset-0"
                      aria-label={`Open ${s.title}`}
                    />
                    <div className="relative mt-6 flex items-end justify-between">
                      <span className={`rounded-full border px-2 py-0.5 text-[10px] font-medium ${STATUS_STYLES[s.status]}`}>
                        {s.status}
                      </span>
                      <span className="text-[11px] text-slate-400">Year {s.year}</span>
                    </div>
                  </div>
                ))}
              </div>
            </section>
          ))
        )}
      </div>
    </div>
  );
}

function IconBtn({ children, onClick, title }: { children: React.ReactNode; onClick?: () => void; title?: string }) {
  return (
    <button
      onClick={(e) => { e.preventDefault(); e.stopPropagation(); onClick?.(); }}
      title={title}
      className="relative z-10 rounded p-1 text-slate-300 hover:bg-white/10 hover:text-white"
    >
      {children}
    </button>
  );
}

function Select({ label, value, onChange, options }: {
  label: string; value: string; onChange: (v: string) => void; options: { value: string; label: string }[];
}) {
  return (
    <label className="flex items-center gap-2 text-xs text-slate-400">
      {label}:
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="rounded-md border border-slate-800 bg-slate-950 px-2 py-1.5 text-sm text-slate-100 focus:outline-none focus:ring-2 focus:ring-violet-500"
      >
        {options.map((o) => (
          <option key={o.value} value={o.value}>{o.label}</option>
        ))}
      </select>
    </label>
  );
}
