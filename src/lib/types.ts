export type SessionStatus = "Draft" | "Active" | "Completed" | "Archived";
export type TierId = "T1" | "T2" | "T3";

export const TIERS: { id: TierId; label: string; range: string }[] = [
  { id: "T1", label: "Tier 1", range: "0-3 Years" },
  { id: "T2", label: "Tier 2", range: "4-6 Years" },
  { id: "T3", label: "Tier 3", range: "7-10 Years" },
];

export type SkillType = "positive" | "warning" | "negative" | "info";
export interface Skill {
  name: string;
  type: SkillType;
}

export interface Nominee {
  id: string;
  positionId: string;
  tier: TierId;
  name: string;
  email: string;
  tenureYears: number;
  skills: Skill[];
}

export interface Position {
  id: string;
  sessionId: string;
  title: string;
  level: number;
  department: string;
  incumbent: string;
  discussed: boolean;
  keyPosition: boolean;
  order: number;
}

export interface Session {
  id: string;
  title: string;
  year: number;
  status: SessionStatus;
  author: string;
  createdAt: string;
}
