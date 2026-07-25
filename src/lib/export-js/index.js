// Barrel — dispatches to the selected layout
// Usage:
//   import { exportToPPTX, exportToPDF } from "./export-js/index.js";
//   const data = { session: ..., positions: ..., nomineesByPosition: ... };
//   await exportToPPTX(data, "2x2");   // or "1x2", "2x1", "columns"
//   await exportToPDF(data, "columns");

import { exportToPPTX as _columnsPPTX, exportToPDF as _columnsPDF } from "./1x4-columns.js";
import { exportToPPTX as _2x2PPTX, exportToPDF as _2x2PDF } from "./2x2-grid.js";
import { exportToPPTX as _1x2PPTX, exportToPDF as _1x2PDF } from "./1x2-side-by-side.js";
import { exportToPPTX as _2x1PPTX, exportToPDF as _2x1PDF } from "./2x1-tier-rows.js";

const RENDERERS = {
  columns: { pptx: _columnsPPTX, pdf: _columnsPDF },
  "2x2": { pptx: _2x2PPTX, pdf: _2x2PDF },
  "1x2": { pptx: _1x2PPTX, pdf: _1x2PDF },
  "2x1": { pptx: _2x1PPTX, pdf: _2x1PDF },
};

export async function exportToPPTX(data, layout = "columns") {
  return RENDERERS[layout].pptx(data);
}

export async function exportToPDF(data, layout = "columns") {
  return RENDERERS[layout].pdf(data);
}

// ---------- Demo ----------
const SAMPLE_DATA = {
  session: { id: "demo-001", title: "Executive Succession Review", year: 2026, status: "Active", author: "HR Team", createdAt: "2026-07-01T00:00:00Z" },
  positions: [
    { id: "pos-1", sessionId: "demo-001", title: "VP Engineering", level: 5, department: "Engineering", incumbent: "Sarah Chen", discussed: true, keyPosition: true, order: 1 },
    { id: "pos-2", sessionId: "demo-001", title: "VP Marketing", level: 5, department: "Marketing", incumbent: "Marcus Johnson", discussed: true, keyPosition: false, order: 2 },
    { id: "pos-3", sessionId: "demo-001", title: "VP Product", level: 5, department: "Product", incumbent: "Emily Rodriguez", discussed: false, keyPosition: true, order: 3 },
    { id: "pos-4", sessionId: "demo-001", title: "Head of Operations", level: 4, department: "Operations", incumbent: "David Kim", discussed: true, keyPosition: false, order: 4 },
  ],
  nomineesByPosition: {
    "pos-1": [
      { id: "nom-1", positionId: "pos-1", tier: "T1", name: "Alex Thompson", email: "alex.t@company.com", tenureYears: 2, skills: [{ name: "Cloud Architecture", type: "positive" }, { name: "Team Leadership", type: "positive" }, { name: "Agile", type: "info" }] },
      { id: "nom-2", positionId: "pos-1", tier: "T1", name: "Priya Patel", email: "priya.p@company.com", tenureYears: 3, skills: [{ name: "AI/ML", type: "positive" }, { name: "Python", type: "info" }, { name: "Research", type: "positive" }] },
      { id: "nom-3", positionId: "pos-1", tier: "T2", name: "James Wilson", email: "james.w@company.com", tenureYears: 5, skills: [{ name: "System Design", type: "positive" }, { name: "Mentoring", type: "positive" }, { name: "TypeScript", type: "info" }, { name: "DevOps", type: "warning" }] },
      { id: "nom-4", positionId: "pos-1", tier: "T2", name: "Lisa Chang", email: "lisa.c@company.com", tenureYears: 4, skills: [{ name: "Product Strategy", type: "positive" }, { name: "Data Analytics", type: "info" }, { name: "Communication", type: "positive" }] },
      { id: "nom-5", positionId: "pos-1", tier: "T3", name: "Robert Garcia", email: "robert.g@company.com", tenureYears: 8, skills: [{ name: "Executive Leadership", type: "positive" }, { name: "Strategic Planning", type: "positive" }, { name: "Board Reporting", type: "info" }] },
    ],
    "pos-2": [
      { id: "nom-6", positionId: "pos-2", tier: "T1", name: "Maya Singh", email: "maya.s@company.com", tenureYears: 2, skills: [{ name: "Digital Marketing", type: "positive" }, { name: "SEO", type: "info" }, { name: "Content Strategy", type: "positive" }] },
      { id: "nom-7", positionId: "pos-2", tier: "T1", name: "Tom Baker", email: "tom.b@company.com", tenureYears: 1, skills: [{ name: "Social Media", type: "warning" }, { name: "Analytics", type: "info" }] },
      { id: "nom-8", positionId: "pos-2", tier: "T2", name: "Olivia Green", email: "olivia.g@company.com", tenureYears: 6, skills: [{ name: "Brand Management", type: "positive" }, { name: "Campaign Management", type: "info" }, { name: "Team Building", type: "positive" }] },
      { id: "nom-9", positionId: "pos-2", tier: "T3", name: "Daniel Lee", email: "daniel.l@company.com", tenureYears: 9, skills: [{ name: "Marketing Strategy", type: "positive" }, { name: "Executive Presence", type: "positive" }, { name: "Budget Management", type: "info" }, { name: "Cross-functional Leadership", type: "warning" }] },
    ],
    "pos-3": [
      { id: "nom-10", positionId: "pos-3", tier: "T1", name: "Sophie Martin", email: "sophie.m@company.com", tenureYears: 3, skills: [{ name: "Product Discovery", type: "positive" }, { name: "User Research", type: "info" }, { name: "UX Design", type: "positive" }] },
      { id: "nom-11", positionId: "pos-3", tier: "T2", name: "Carlos Rivera", email: "carlos.r@company.com", tenureYears: 5, skills: [{ name: "Product Roadmap", type: "positive" }, { name: "Stakeholder Management", type: "warning" }, { name: "Agile", type: "info" }, { name: "Data-driven", type: "positive" }] },
      { id: "nom-12", positionId: "pos-3", tier: "T2", name: "Aisha Johnson", email: "aisha.j@company.com", tenureYears: 4, skills: [{ name: "Growth Strategy", type: "positive" }, { name: "A/B Testing", type: "info" }] },
      { id: "nom-13", positionId: "pos-3", tier: "T3", name: "Michael Brown", email: "michael.b@company.com", tenureYears: 10, skills: [{ name: "Innovation", type: "positive" }, { name: "Strategic Vision", type: "positive" }, { name: "Mentorship", type: "info" }] },
    ],
    "pos-4": [
      { id: "nom-14", positionId: "pos-4", tier: "T1", name: "Emma Davis", email: "emma.d@company.com", tenureYears: 2, skills: [{ name: "Process Optimization", type: "positive" }, { name: "Project Management", type: "info" }, { name: "Lean Six Sigma", type: "positive" }] },
      { id: "nom-15", positionId: "pos-4", tier: "T2", name: "Ryan O'Brien", email: "ryan.o@company.com", tenureYears: 5, skills: [{ name: "Supply Chain", type: "positive" }, { name: "Vendor Management", type: "warning" }, { name: "Negotiation", type: "positive" }] },
      { id: "nom-16", positionId: "pos-4", tier: "T3", name: "Nina Kowalski", email: "nina.k@company.com", tenureYears: 7, skills: [{ name: "Operations Strategy", type: "positive" }, { name: "Change Management", type: "info" }, { name: "Risk Management", type: "positive" }] },
    ],
  },
};

export async function runDemo(layout = "columns") {
  console.log(`Generating PPTX demo: ${layout} layout...`);
  await exportToPPTX(SAMPLE_DATA, layout);
  console.log("Done! File saved as Executive_Succession_Review.pptx");
}

if (typeof process !== "undefined" && process.argv[1]) {
  const __url = new URL(process.argv[1], "file:");
  if (__url.href === import.meta.url) {
    runDemo();
  }
}
