/**
 * Mock OData v4 client + in-memory store.
 * Shapes responses like `{ "@odata.context": "...", value: [...] }` and
 * mimics `$filter`, `$orderby`, `$top`, `$skip` so swapping the base URL
 * for a real OData v4 service is a one-file change later.
 */
import { useSyncExternalStore, useRef } from "react";
import type {
  Nominee,
  Position,
  Session,
  SessionStatus,
  Skill,
  TierId,
} from "./types";

// ---- seed helpers ----
const RNG = (seed: number) => () => {
  seed = (seed * 9301 + 49297) % 233280;
  return seed / 233280;
};

const NAMES = [
  "James Bond", "Donna Paulsen", "Harvey Specter", "Grace Kim", "Iris Chen",
  "Henry Brown", "Jack Thompson", "Louis Litt", "Mike Ross", "Jessica Pearson",
  "Iris Silva", "Iris Brown", "Rachel Zane", "Katrina Bennett", "Samantha Wheeler",
];
const DEPTS = ["Engineering", "Marketing", "Product", "Operations", "Design", "Sales"];
const TITLES = ["VP Engineering", "VP Marketing", "VP Product", "Head of Ops", "VP Sales", "VP Design"];
const SESSION_KINDS = [
  "Succession Workshop", "Mid-Year Review", "Q1 Review", "Q4 Review",
  "Division Review", "Executive Review", "Talent Review", "Org Review",
  "Strategy Session", "Board Review",
];
const SKILL_POOL: Skill[] = [
  { name: "Python", type: "positive" },
  { name: "Data", type: "positive" },
  { name: "ML", type: "warning" },
  { name: "Analytics", type: "negative" },
  { name: "Snowflake", type: "info" },
  { name: "Social", type: "positive" },
  { name: "Content", type: "positive" },
  { name: "SEO", type: "warning" },
  { name: "Brand", type: "info" },
  { name: "Digital", type: "positive" },
  { name: "CRM", type: "negative" },
  { name: "SaaS", type: "positive" },
  { name: "UX", type: "warning" },
  { name: "Strategy", type: "warning" },
  { name: "Product", type: "negative" },
  { name: "Agile", type: "info" },
];

function pick<T>(rand: () => number, arr: T[]): T {
  return arr[Math.floor(rand() * arr.length)];
}
function pickN<T>(rand: () => number, arr: T[], n: number): T[] {
  const copy = [...arr];
  const out: T[] = [];
  for (let i = 0; i < n && copy.length; i++) {
    const idx = Math.floor(rand() * copy.length);
    out.push(copy.splice(idx, 1)[0]);
  }
  return out;
}

function emailOf(name: string) {
  const [f, l] = name.toLowerCase().split(" ");
  return `${f}.${(l ?? "x")[0]}@company.com`;
}

const STATUSES: SessionStatus[] = ["Draft", "Active", "Completed", "Archived"];

function seedSessions(): {
  sessions: Session[];
  positions: Position[];
  nominees: Nominee[];
} {
  const rand = RNG(42);
  const sessions: Session[] = [];
  const positions: Position[] = [];
  const nominees: Nominee[] = [];
  const years = [2026, 2025, 2024];
  let sIdx = 0;
  for (const year of years) {
    const count = year === 2026 ? 10 : year === 2025 ? 8 : 6;
    for (let i = 0; i < count; i++) {
      const id = `s_${year}_${i}`;
      const kind = pick(rand, SESSION_KINDS);
      const num = Math.floor(rand() * 900) + 100;
      const session: Session = {
        id,
        title: `${kind} ${num}`,
        year,
        status: pick(rand, STATUSES),
        author: "anonymous",
        createdAt: new Date(year, Math.floor(rand() * 12), 1).toISOString(),
      };
      sessions.push(session);
      // 3-4 positions per session
      const pCount = 3 + Math.floor(rand() * 2);
      for (let p = 0; p < pCount; p++) {
        const title = TITLES[(sIdx + p) % TITLES.length];
        const pos: Position = {
          id: `${id}_p${p}`,
          sessionId: id,
          title,
          level: 2 + Math.floor(rand() * 3),
          department: pick(rand, DEPTS),
          incumbent: pick(rand, NAMES),
          discussed: rand() > 0.5,
          keyPosition: rand() > 0.4,
          order: p,
        };
        positions.push(pos);
        // 0-2 nominees per tier
        (["T1", "T2", "T3"] as TierId[]).forEach((tier) => {
          const nCount = Math.floor(rand() * 3);
          for (let n = 0; n < nCount; n++) {
            const name = pick(rand, NAMES);
            nominees.push({
              id: `${pos.id}_${tier}_${n}_${Math.floor(rand() * 10000)}`,
              positionId: pos.id,
              tier,
              name,
              email: emailOf(name),
              tenureYears: 1 + Math.floor(rand() * 12),
              skills: pickN(rand, SKILL_POOL, 3 + Math.floor(rand() * 3)),
            });
          }
        });
      }
      sIdx++;
    }
  }
  return { sessions, positions, nominees };
}

// ---- store ----
interface Store {
  sessions: Session[];
  positions: Position[];
  nominees: Nominee[];
}
let store: Store = seedSessions();
let storeVersion = 0;
const listeners = new Set<() => void>();
const notify = () => {
  storeVersion++;
  listeners.forEach((l) => l());
};
function mutate(fn: (s: Store) => Store) {
  store = fn(store);
  notify();
}

// ---- OData-shaped read API ----
export interface ODataResponse<T> {
  "@odata.context": string;
  "@odata.count"?: number;
  value: T[];
}

const wrap = <T,>(entity: string, value: T[]): ODataResponse<T> => ({
  "@odata.context": `$metadata#${entity}`,
  "@odata.count": value.length,
  value,
});

export const odata = {
  Sessions: {
    list: (opts?: { year?: number | "all"; status?: SessionStatus | "all"; search?: string; sort?: "newest" | "oldest" | "title" }) => {
      let v = [...store.sessions];
      if (opts?.year && opts.year !== "all") v = v.filter((s) => s.year === opts.year);
      if (opts?.status && opts.status !== "all") v = v.filter((s) => s.status === opts.status);
      if (opts?.search) {
        const q = opts.search.toLowerCase();
        v = v.filter((s) => s.title.toLowerCase().includes(q));
      }
      const sort = opts?.sort ?? "newest";
      if (sort === "newest") v.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
      if (sort === "oldest") v.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
      if (sort === "title") v.sort((a, b) => a.title.localeCompare(b.title));
      return wrap("Sessions", v);
    },
    get: (id: string) => store.sessions.find((s) => s.id === id),
    create: (title: string, year: number) => {
      const s: Session = {
        id: `s_${Date.now()}`,
        title,
        year,
        status: "Draft",
        author: "you",
        createdAt: new Date().toISOString(),
      };
      mutate((st) => ({ ...st, sessions: [s, ...st.sessions] }));
      return s;
    },
    remove: (id: string) => {
      mutate((st) => ({
        sessions: st.sessions.filter((s) => s.id !== id),
        positions: st.positions.filter((p) => p.sessionId !== id),
        nominees: st.nominees.filter((n) => !st.positions.find((p) => p.sessionId === id && p.id === n.positionId)),
      }));
    },
    duplicate: (id: string) => {
      const src = store.sessions.find((s) => s.id === id);
      if (!src) return;
      const newId = `s_${Date.now()}`;
      const positions = store.positions.filter((p) => p.sessionId === id);
      const newPositions: Position[] = positions.map((p, i) => ({ ...p, id: `${newId}_p${i}`, sessionId: newId }));
      const nominees: Nominee[] = [];
      positions.forEach((op, i) => {
        const np = newPositions[i];
        store.nominees.filter((n) => n.positionId === op.id).forEach((n, ni) => {
          nominees.push({ ...n, id: `${np.id}_dup_${ni}`, positionId: np.id });
        });
      });
      mutate((st) => ({
        sessions: [{ ...src, id: newId, title: src.title + " (copy)", createdAt: new Date().toISOString() }, ...st.sessions],
        positions: [...st.positions, ...newPositions],
        nominees: [...st.nominees, ...nominees],
      }));
    },
    updateStatus: (id: string, status: SessionStatus) => {
      mutate((st) => ({ ...st, sessions: st.sessions.map((s) => (s.id === id ? { ...s, status } : s)) }));
    },
  },
  Positions: {
    listBySession: (sessionId: string) => {
      const v = store.positions.filter((p) => p.sessionId === sessionId).sort((a, b) => a.order - b.order);
      return wrap("Positions", v);
    },
    remove: (id: string) => {
      mutate((st) => ({
        ...st,
        positions: st.positions.filter((p) => p.id !== id),
        nominees: st.nominees.filter((n) => n.positionId !== id),
      }));
    },
    toggle: (id: string, field: "discussed" | "keyPosition", value: boolean) => {
      mutate((st) => ({
        ...st,
        positions: st.positions.map((p) => (p.id === id ? { ...p, [field]: value } : p)),
      }));
    },
    add: (sessionId: string, title: string, department: string) => {
      const order = store.positions.filter((p) => p.sessionId === sessionId).length;
      const p: Position = {
        id: `${sessionId}_p_${Date.now()}`,
        sessionId,
        title,
        level: 3,
        department,
        incumbent: "—",
        discussed: false,
        keyPosition: false,
        order,
      };
      mutate((st) => ({ ...st, positions: [...st.positions, p] }));
      return p;
    },
  },
  Nominees: {
    listByPosition: (positionId: string) => {
      const v = store.nominees.filter((n) => n.positionId === positionId);
      return wrap("Nominees", v);
    },
    add: (positionId: string, tier: TierId, name: string) => {
      const n: Nominee = {
        id: `n_${Date.now()}`,
        positionId,
        tier,
        name,
        email: emailOf(name),
        tenureYears: 1,
        skills: pickN(RNG(Date.now()), SKILL_POOL, 3),
      };
      mutate((st) => ({ ...st, nominees: [...st.nominees, n] }));
      return n;
    },
    remove: (id: string) => {
      mutate((st) => ({ ...st, nominees: st.nominees.filter((n) => n.id !== id) }));
    },
    move: (nomineeId: string, toPositionId: string, toTier: TierId) => {
      mutate((st) => ({
        ...st,
        nominees: st.nominees.map((n) =>
          n.id === nomineeId ? { ...n, positionId: toPositionId, tier: toTier } : n,
        ),
      }));
    },
  },
};

// ---- React subscription hook ----
export function useOData<T>(selector: () => T): T {
  const cache = useRef<{ version: number; value: T }>();

  const getSnapshot = (): T => {
    const cached = cache.current;
    if (cached !== undefined && cached.version === storeVersion) {
      return cached.value;
    }
    const value = selector();
    cache.current = { version: storeVersion, value };
    return value;
  };

  return useSyncExternalStore(
    (cb) => {
      listeners.add(cb);
      return () => listeners.delete(cb);
    },
    getSnapshot,
    getSnapshot,
  );
}
