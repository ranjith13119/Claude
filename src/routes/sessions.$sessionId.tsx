import { createFileRoute, Link, notFound } from "@tanstack/react-router";
import { useMemo, useState } from "react";
import {
  DndContext,
  PointerSensor,
  useSensor,
  useSensors,
  useDraggable,
  useDroppable,
  type DragEndEvent,
  DragOverlay,
} from "@dnd-kit/core";
import {
  ArrowLeft,
  Download,
  FileText,
  Plus,
  Trash2,
  Star,
  CheckCircle2,
  MessageSquare,
  Calendar,
  ChevronDown,
  Search,
  Users2,
} from "lucide-react";
import { odata, useOData } from "@/lib/mock-odata";
import type { Nominee, Position, SessionStatus, Skill, TierId } from "@/lib/types";
import { TIERS } from "@/lib/types";
import { exportToPDF, exportToPPTX, type Layout } from "@/lib/export-utils";

export const Route = createFileRoute("/sessions/$sessionId")({
  loader: ({ params }) => {
    const s = odata.Sessions.get(params.sessionId);
    if (!s) throw notFound();
    return { session: s };
  },
  head: ({ loaderData }) => ({
    meta: loaderData
      ? [
          { title: `${loaderData.session.title} — Succession Planning` },
          { name: "description", content: `Succession planning board for ${loaderData.session.title}, year ${loaderData.session.year}.` },
        ]
      : [{ title: "Session — Succession Planning" }],
  }),
  notFoundComponent: () => (
    <div className="flex min-h-screen items-center justify-center bg-slate-50">
      <div className="text-center">
        <p className="text-slate-500">Session not found</p>
        <Link to="/" className="mt-4 inline-block text-violet-600 hover:underline">Back to sessions</Link>
      </div>
    </div>
  ),
  component: Detail,
});

const STATUSES: SessionStatus[] = ["Draft", "Active", "Completed", "Archived"];
const STATUS_DOT: Record<SessionStatus, string> = {
  Draft: "bg-amber-500",
  Active: "bg-emerald-500",
  Completed: "bg-blue-500",
  Archived: "bg-slate-500",
};

const TIER_STYLES: Record<TierId, { bar: string; text: string; bg: string }> = {
  T1: { bar: "bg-blue-100", text: "text-blue-700", bg: "bg-blue-50/60" },
  T2: { bar: "bg-orange-100", text: "text-orange-700", bg: "bg-orange-50/60" },
  T3: { bar: "bg-emerald-100", text: "text-emerald-700", bg: "bg-emerald-50/60" },
};

const SKILL_STYLES: Record<Skill["type"], string> = {
  positive: "bg-emerald-100 text-emerald-800 border-emerald-200",
  warning: "bg-amber-100 text-amber-800 border-amber-200",
  negative: "bg-red-100 text-red-800 border-red-200",
  info: "bg-blue-100 text-blue-800 border-blue-200",
};
const SKILL_ICON: Record<Skill["type"], string> = {
  positive: "✓", warning: "⚠", negative: "✕", info: "ⓘ",
};

type TabId = "all" | "todo" | "done";

function Detail() {
  const { session: initial } = Route.useLoaderData();
  const sessionId = initial.id;
  const session = useOData<typeof initial>(() => odata.Sessions.get(sessionId) ?? initial);
  const positions = useOData(() => odata.Positions.listBySession(sessionId).value);
  const allNominees = useOData(() =>
    positions.flatMap((p) => odata.Nominees.listByPosition(p.id).value)
  );

  const nomineesByPosition = useMemo(() => {
    const map: Record<string, Nominee[]> = {};
    for (const p of positions) map[p.id] = [];
    for (const n of allNominees) (map[n.positionId] ??= []).push(n);
    return map;
  }, [positions, allNominees]);

  const [tab, setTab] = useState<TabId>("all");
  const [search, setSearch] = useState("");
  const [deptFilter, setDeptFilter] = useState("all");
  const [keyFilter, setKeyFilter] = useState<"all" | "yes" | "no">("all");
  const [discussedFilter, setDiscussedFilter] = useState<"all" | "yes" | "no">("all");
  const [layout, setLayout] = useState<Layout>("columns");
  const [exporting, setExporting] = useState(false);

  const departments = useMemo(
    () => Array.from(new Set(positions.map((p) => p.department))),
    [positions],
  );

  const visiblePositions = useMemo(() => {
    return positions.filter((p) => {
      if (tab === "todo" && p.discussed) return false;
      if (tab === "done" && !p.discussed) return false;
      if (deptFilter !== "all" && p.department !== deptFilter) return false;
      if (keyFilter === "yes" && !p.keyPosition) return false;
      if (keyFilter === "no" && p.keyPosition) return false;
      if (discussedFilter === "yes" && !p.discussed) return false;
      if (discussedFilter === "no" && p.discussed) return false;
      if (search) {
        const q = search.toLowerCase();
        if (!p.title.toLowerCase().includes(q) && !p.incumbent.toLowerCase().includes(q)) return false;
      }
      return true;
    });
  }, [positions, tab, deptFilter, keyFilter, discussedFilter, search]);

  const counts = {
    all: positions.length,
    todo: positions.filter((p) => !p.discussed).length,
    done: positions.filter((p) => p.discussed).length,
  };

  const [activeNominee, setActiveNominee] = useState<Nominee | null>(null);
  const sensors = useSensors(useSensor(PointerSensor, { activationConstraint: { distance: 4 } }));

  const onDragEnd = (e: DragEndEvent) => {
    setActiveNominee(null);
    const nominee = e.active.data.current?.nominee as Nominee | undefined;
    const drop = e.over?.data.current as { positionId: string; tier: TierId } | undefined;
    if (!nominee || !drop) return;
    if (nominee.positionId === drop.positionId && nominee.tier === drop.tier) return;
    odata.Nominees.move(nominee.id, drop.positionId, drop.tier);
  };

  const exportData = () => ({
    session,
    positions,
    nomineesByPosition,
  });

  const doExport = async (kind: "pdf" | "pptx") => {
    setExporting(true);
    try {
      if (kind === "pdf") await exportToPDF(exportData(), layout);
      else await exportToPPTX(exportData(), layout);
    } finally {
      setExporting(false);
    }
  };

  const addPosition = () => {
    const title = prompt("New position title?");
    if (!title) return;
    const dept = prompt("Department?", "Operations") ?? "Operations";
    odata.Positions.add(sessionId, title, dept);
  };

  return (
    <div className="min-h-screen bg-slate-50">
      {/* Top bar */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white">
        <div className="mx-auto flex max-w-[1600px] items-center justify-between gap-4 px-6 py-3">
          <div className="flex items-center gap-3">
            <Link to="/" className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900">
              <ArrowLeft className="h-4 w-4" />
            </Link>
            <div>
              <h1 className="text-base font-semibold text-slate-900">{session.title}</h1>
              <p className="text-xs text-slate-500">Year {session.year} | {session.status}</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <label className="flex items-center gap-2 text-xs text-slate-500">
              Status:
              <div className="relative">
                <select
                  value={session.status}
                  onChange={(e) => odata.Sessions.updateStatus(sessionId, e.target.value as SessionStatus)}
                  className="appearance-none rounded-md border border-slate-200 bg-white px-3 py-1.5 pr-7 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-violet-500"
                >
                  {STATUSES.map((s) => <option key={s} value={s}>{s}</option>)}
                </select>
                <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <span className={`absolute -left-2 top-1/2 h-2 w-2 -translate-y-1/2 rounded-full ${STATUS_DOT[session.status as SessionStatus]}`} />
              </div>
            </label>
            <label className="flex items-center gap-1.5 text-xs text-slate-500">
              Layout:
              <select
                value={layout}
                onChange={(e) => setLayout(e.target.value as Layout)}
                className="rounded-md border border-slate-200 bg-white px-2 py-1.5 text-sm text-slate-700 focus:outline-none focus:ring-2 focus:ring-violet-500"
              >
                <option value="columns">Columns (4 per page)</option>
                <option value="1x2">1×2 Side by Side</option>
                <option value="2x1">2×1 Tier Rows</option>
                <option value="2x2">2×2 Grid</option>
              </select>
            </label>
            <span className="inline-flex items-center gap-1 rounded-md bg-emerald-100 px-2.5 py-1.5 text-xs font-medium text-emerald-700">
              <Users2 className="h-3.5 w-3.5" /> Collaborate
            </span>
            <button
              disabled={exporting}
              onClick={() => doExport("pptx")}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-1.5 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
            >
              <FileText className="h-3.5 w-3.5" /> PPT
            </button>
            <button
              disabled={exporting}
              onClick={() => doExport("pdf")}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-600 px-3 py-1.5 text-sm font-medium text-white hover:bg-blue-500 disabled:opacity-50"
            >
              <Download className="h-3.5 w-3.5" /> {exporting ? "Exporting..." : "Export PDF"}
            </button>
          </div>
        </div>

        {/* Tabs */}
        <div className="mx-auto flex max-w-[1600px] items-center gap-6 px-6">
          {([
            ["all", `All Positions (${counts.all})`],
            ["todo", `To be Discussed (${counts.todo})`],
            ["done", `Discussed (${counts.done})`],
          ] as [TabId, string][]).map(([id, label]) => (
            <button
              key={id}
              onClick={() => setTab(id)}
              className={`relative py-3 text-sm transition ${
                tab === id ? "font-semibold text-blue-600" : "text-slate-600 hover:text-slate-900"
              }`}
            >
              {label}
              {tab === id && <span className="absolute inset-x-0 bottom-0 h-0.5 bg-blue-600" />}
            </button>
          ))}
          <div className="ml-auto flex items-center gap-2 pb-2">
            <button
              onClick={addPosition}
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <Plus className="h-3 w-3" /> Add Position
            </button>
          </div>
        </div>
      </header>

      {/* Filters */}
      <div className="mx-auto max-w-[1600px] px-6 pt-5">
        <div className="flex flex-wrap items-center gap-3 rounded-lg border border-slate-200 bg-white p-3 text-sm">
          <div className="relative flex-1 min-w-[220px]">
            <Search className="absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search title or incumbent..."
              className="w-full rounded-md border border-slate-200 bg-slate-50 py-1.5 pl-9 pr-3 text-sm text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-violet-500"
            />
          </div>
          <MiniSelect label="Department" value={deptFilter} onChange={setDeptFilter}
            options={[{ value: "all", label: "All" }, ...departments.map((d) => ({ value: d, label: d }))]} />
          <MiniSelect label="Key Position" value={keyFilter} onChange={(v) => setKeyFilter(v as any)}
            options={[{ value: "all", label: "All" }, { value: "yes", label: "Yes" }, { value: "no", label: "No" }]} />
          <MiniSelect label="Discussed" value={discussedFilter} onChange={(v) => setDiscussedFilter(v as any)}
            options={[{ value: "all", label: "All" }, { value: "yes", label: "Yes" }, { value: "no", label: "No" }]} />
          <span className="ml-auto text-xs text-slate-500">
            Showing {visiblePositions.length} position(s)
          </span>
        </div>
      </div>

      {/* Board */}
      <DndContext
        sensors={sensors}
        onDragStart={(e) => setActiveNominee((e.active.data.current?.nominee as Nominee) ?? null)}
        onDragEnd={onDragEnd}
        onDragCancel={() => setActiveNominee(null)}
      >
        <div className="mx-auto max-w-[1600px] overflow-x-auto px-6 py-6">
          <div className="flex gap-4">
            {visiblePositions.length === 0 ? (
              <div className="w-full rounded-xl border border-dashed border-slate-300 bg-white py-16 text-center text-sm text-slate-500">
                No positions match your filters.
              </div>
            ) : visiblePositions.map((p) => (
              <PositionColumn
                key={p.id}
                position={p}
                nominees={nomineesByPosition[p.id] ?? []}
              />
            ))}
          </div>
        </div>
        <DragOverlay>{activeNominee ? <NomineeCard nominee={activeNominee} dragging /> : null}</DragOverlay>
      </DndContext>
    </div>
  );
}

function MiniSelect({ label, value, onChange, options }: {
  label: string; value: string; onChange: (v: string) => void; options: { value: string; label: string }[];
}) {
  return (
    <label className="flex items-center gap-2 text-xs text-slate-600">
      {label}:
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="rounded-md border border-slate-200 bg-white px-2 py-1 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-violet-500"
      >
        {options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
    </label>
  );
}

function PositionColumn({ position, nominees }: { position: Position; nominees: Nominee[] }) {
  const [addingTier, setAddingTier] = useState<TierId | null>(null);

  return (
    <div className="w-[340px] shrink-0 rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <div className="mb-3 flex items-start justify-between gap-2">
        <div className="min-w-0">
          <h3 className="truncate text-sm font-semibold text-slate-900">{position.title}</h3>
          <p className="text-[11px] text-slate-500">Level {position.level} | {position.department}</p>
          <p className="mt-1 text-[11px] text-slate-500">
            Incumbent: <span className="font-medium text-blue-600">{position.incumbent}</span>
          </p>
        </div>
        <button
          className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600"
          title="Delete position"
          onClick={() => confirm(`Delete ${position.title}?`) && odata.Positions.remove(position.id)}
        >
          <Trash2 className="h-3.5 w-3.5" />
        </button>
      </div>

      <div className="mb-3 flex items-center gap-3 text-[11px]">
        <Toggle label="Discussed" checked={position.discussed}
          onChange={(v) => odata.Positions.toggle(position.id, "discussed", v)} />
        <Toggle label="Key Position" checked={position.keyPosition}
          onChange={(v) => odata.Positions.toggle(position.id, "keyPosition", v)} />
      </div>

      <button
        onClick={() => setAddingTier((t) => (t ? null : "T1"))}
        className="mb-3 flex w-full items-center justify-center gap-1 rounded-md border border-dashed border-blue-300 bg-blue-50/50 py-1.5 text-xs font-medium text-blue-600 hover:bg-blue-50"
      >
        <Plus className="h-3 w-3" /> Add Nominee
      </button>

      <div className="space-y-3">
        {TIERS.map((t) => (
          <TierDropZone
            key={t.id}
            positionId={position.id}
            tierId={t.id as TierId}
            label={`${t.label.toUpperCase()} (${t.range.toUpperCase()})`}
            nominees={nominees.filter((n) => n.tier === t.id)}
            adding={addingTier === t.id}
            onAddClick={() => setAddingTier(t.id as TierId)}
            onCancelAdd={() => setAddingTier(null)}
            onAdded={() => setAddingTier(null)}
          />
        ))}
      </div>
    </div>
  );
}

function Toggle({ label, checked, onChange }: { label: string; checked: boolean; onChange: (v: boolean) => void }) {
  return (
    <label className="flex items-center gap-1.5 text-slate-600">
      {label}
      <button
        type="button"
        role="switch"
        aria-checked={checked}
        onClick={() => onChange(!checked)}
        className={`relative inline-flex h-5 w-10 items-center rounded-full transition ${
          checked ? "bg-blue-600" : "bg-slate-300"
        }`}
      >
        <span className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow transition ${checked ? "translate-x-5" : "translate-x-1"}`} />
        <span className="absolute inset-0 flex items-center justify-center text-[8px] font-bold text-white">
          <span className={checked ? "ml-2" : "-ml-2"}>{checked ? "YES" : "NO"}</span>
        </span>
      </button>
    </label>
  );
}

function TierDropZone({
  positionId, tierId, label, nominees, adding, onAddClick, onCancelAdd, onAdded,
}: {
  positionId: string; tierId: TierId; label: string; nominees: Nominee[];
  adding: boolean; onAddClick: () => void; onCancelAdd: () => void; onAdded: () => void;
}) {
  const { isOver, setNodeRef } = useDroppable({
    id: `${positionId}::${tierId}`,
    data: { positionId, tier: tierId },
  });
  const style = TIER_STYLES[tierId];
  const [newName, setNewName] = useState("");

  return (
    <div
      ref={setNodeRef}
      className={`rounded-lg border transition ${isOver ? "border-blue-500 ring-2 ring-blue-200" : "border-slate-200"} ${style.bg}`}
    >
      <div className={`flex items-center justify-between rounded-t-lg px-3 py-1.5 ${style.bar}`}>
        <span className={`text-[10px] font-bold tracking-wider ${style.text}`}>{label}</span>
        <button className={`text-[10px] ${style.text} hover:underline`} onClick={onAddClick} title="Add to this tier">+</button>
      </div>
      <div className="space-y-2 p-2">
        {nominees.length === 0 && !adding && (
          <p className="px-1 py-2 text-[11px] italic text-slate-400">No nominees</p>
        )}
        {nominees.map((n) => <DraggableNominee key={n.id} nominee={n} />)}
        {adding && (
          <div className="rounded-md border border-blue-300 bg-white p-2">
            <input
              autoFocus
              value={newName}
              onChange={(e) => setNewName(e.target.value)}
              placeholder="Nominee name"
              className="w-full rounded border border-slate-200 px-2 py-1 text-xs focus:outline-none focus:ring-1 focus:ring-blue-500"
              onKeyDown={(e) => {
                if (e.key === "Enter" && newName.trim()) {
                  odata.Nominees.add(positionId, tierId, newName.trim());
                  setNewName("");
                  onAdded();
                } else if (e.key === "Escape") onCancelAdd();
              }}
            />
            <div className="mt-2 flex justify-end gap-1">
              <button onClick={onCancelAdd} className="rounded px-2 py-1 text-[11px] text-slate-500 hover:bg-slate-100">Cancel</button>
              <button
                onClick={() => {
                  if (!newName.trim()) return;
                  odata.Nominees.add(positionId, tierId, newName.trim());
                  setNewName("");
                  onAdded();
                }}
                className="rounded bg-blue-600 px-2 py-1 text-[11px] font-medium text-white hover:bg-blue-500"
              >Add</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

function DraggableNominee({ nominee }: { nominee: Nominee }) {
  const { attributes, listeners, setNodeRef, isDragging } = useDraggable({
    id: nominee.id,
    data: { nominee },
  });
  return (
    <div
      ref={setNodeRef}
      {...attributes}
      {...listeners}
      className={`cursor-grab active:cursor-grabbing ${isDragging ? "opacity-40" : ""}`}
    >
      <NomineeCard nominee={nominee} />
    </div>
  );
}

function NomineeCard({ nominee, dragging = false }: { nominee: Nominee; dragging?: boolean }) {
  const initials = nominee.name.split(" ").map((s) => s[0]).slice(0, 2).join("");
  return (
    <div className={`rounded-md border border-slate-200 bg-white p-3 shadow-sm ${dragging ? "shadow-xl ring-2 ring-blue-400" : ""}`}>
      <div className="flex items-start gap-2">
        <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-full bg-sky-100 text-xs font-semibold text-sky-700">
          {initials}
        </div>
        <div className="min-w-0 flex-1">
          <div className="flex items-start justify-between gap-1">
            <p className="truncate text-xs font-semibold text-slate-900">{nominee.name}</p>
            <button
              onClick={(e) => { e.stopPropagation(); odata.Nominees.remove(nominee.id); }}
              onPointerDown={(e) => e.stopPropagation()}
              className="rounded p-0.5 text-slate-300 hover:bg-red-50 hover:text-red-600"
              title="Remove"
            >
              <Trash2 className="h-3 w-3" />
            </button>
          </div>
          <p className="truncate text-[10px] text-slate-500">{nominee.email}</p>
          <p className="text-[10px] text-slate-400">Tenure: {nominee.tenureYears} yrs</p>
        </div>
      </div>
      <div className="mt-2 flex flex-wrap gap-1">
        {nominee.skills.map((s, i) => (
          <span key={i} className={`inline-flex items-center gap-0.5 rounded-md border px-1.5 py-0.5 text-[9px] font-medium ${SKILL_STYLES[s.type]}`}>
            <span>{SKILL_ICON[s.type]}</span>{s.name}
          </span>
        ))}
      </div>
      <div className="mt-2 flex items-center gap-2 text-slate-400">
        <MessageSquare className="h-3 w-3" />
        <Calendar className="h-3 w-3" />
        <Star className="h-3 w-3" />
        <CheckCircle2 className="h-3 w-3" />
      </div>
    </div>
  );
}
