import { exportToPPTX as _columnsPPTX, exportToPDF as _columnsPDF } from "./export-utils-columns";
import { exportToPPTX as _2x2PPTX, exportToPDF as _2x2PDF } from "./export-utils-2x2";
import { exportToPPTX as _1x2PPTX, exportToPDF as _1x2PDF } from "./export-utils-1x2";
import { exportToPPTX as _2x1PPTX, exportToPDF as _2x1PDF } from "./export-utils-2x1";
import type { Session, Position, Nominee } from "./types";

export interface ExportData {
  session: Session;
  positions: Position[];
  nomineesByPosition: Record<string, Nominee[]>;
}

export type Layout = "columns" | "2x2" | "1x2" | "2x1";

const RENDERERS: Record<Layout, { pptx: typeof _columnsPPTX; pdf: typeof _columnsPDF }> = {
  columns: { pptx: _columnsPPTX, pdf: _columnsPDF },
  "2x2": { pptx: _2x2PPTX, pdf: _2x2PDF },
  "1x2": { pptx: _1x2PPTX, pdf: _1x2PDF },
  "2x1": { pptx: _2x1PPTX, pdf: _2x1PDF },
};

export async function exportToPPTX(data: ExportData, layout: Layout = "columns") {
  return RENDERERS[layout].pptx(data);
}

export async function exportToPDF(data: ExportData, layout: Layout = "columns") {
  return RENDERERS[layout].pdf(data);
}
