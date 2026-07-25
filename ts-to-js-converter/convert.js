#!/usr/bin/env node
// TS → JS Export Converter
// Converts TypeScript export-utils-*.ts files to standalone JS files
// Usage: node ts-to-js-converter/convert.js
// Reads from src/lib/*.ts and outputs to src/lib/export-js/*.js

import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");
const SRC = path.join(ROOT, "src", "lib");
const OUT = path.join(SRC, "export-js");

const TIERS_IMPORT_CODE = `const TIERS = [
  { id: "T1", label: "Tier 1", range: "0-3 Years" },
  { id: "T2", label: "Tier 2", range: "4-6 Years" },
  { id: "T3", label: "Tier 3", range: "7-10 Years" },
];`;

const BANNER = `// Auto-generated from TS source — do not edit directly
// Source: ../${path.basename}.ts
// Generated: ${new Date().toISOString().split("T")[0]}
`;

const CONFIG = [
  { ts: "export-utils-columns.ts", js: "1x4-columns.js" },
  { ts: "export-utils-2x2.ts", js: "2x2-grid.js" },
  { ts: "export-utils-1x2.ts", js: "1x2-side-by-side.js" },
  { ts: "export-utils-2x1.ts", js: "2x1-tier-rows.js" },
];

function convertTS(content, sourceName) {
  let out = content;

  // Remove TS imports from types
  out = out.replace(/import\s+type\s*\{[^}]*\}\s*from\s+["'].\/types["'];\s*/g, "");
  out = out.replace(/import\s*\{[^}]*\}\s*from\s+["'].\/types["'];\s*/g, "");
  out = out.replace(/import\s+type\s*\{[^}]*\}\s*from\s+["'].*["'];\s*/g, "");

  // Remove ExportData interface
  out = out.replace(/export\s+interface\s+ExportData\s*\{[^}]*\}\s*/g, "");

  // Remove type annotations
  out = out.replace(/:\s*(string|number|boolean|any|void|null|undefined|Nominee\[\]\[\]\[\]|Nominee\[\]\[\]|Nominee\[\]|Nominee|Position\[\]\[\]|Position\[\]|Position|ExportData|Session|Record<string,\s*Nominee\[\]>|Record<string,\s*string>|\[number,\s*number,\s*number\])\s*/g, " ");
  out = out.replace(/as\s+(any|string\[\]|TextProps\[\])\s*/g, "");
  out = out.replace(/<\s*(Nominee|Position|ExportData)\s*>/g, "");

  // Remove TIERS import and inject inline
  if (out.includes("TIERS")) {
    out = TIERS_IMPORT_CODE + "\n\n" + out;
  }

  // Cleanup orphan semicolons and whitespace
  out = out.replace(/;;/g, ";");
  out = out.replace(/\n{3,}/g, "\n\n");

  // Add banner
  out = BANNER + out;

  return out;
}

// Main
fs.mkdirSync(OUT, { recursive: true });

for (const { ts, js } of CONFIG) {
  const tsPath = path.join(SRC, ts);
  const jsPath = path.join(OUT, js);

  if (!fs.existsSync(tsPath)) {
    console.warn(`⚠  Skipping — source not found: ${ts}`);
    continue;
  }

  const tsContent = fs.readFileSync(tsPath, "utf-8");
  const jsContent = convertTS(tsContent, ts);
  fs.writeFileSync(jsPath, jsContent, "utf-8");
  console.log(`✓  Converted ${ts} → ${js}`);
}

// Also generate index.js barrel
const INDEX_PATH = path.join(OUT, "index.js");
const INDEX_CONTENT = `// Barrel — dispatches to the selected layout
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
`;

fs.writeFileSync(INDEX_PATH, INDEX_CONTENT, "utf-8");
console.log(`✓  Generated ${INDEX_PATH}`);

console.log("\nDone — all JS files are up to date.");
