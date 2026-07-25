import type { Nominee, Position, Session } from "./types";
import { TIERS } from "./types";

const TIER_COLORS: Record<string, string> = {
  T1: "DBEAFE",
  T2: "FED7AA",
  T3: "BBF7D0",
};
const SKILL_COLORS: Record<string, string> = {
  positive: "16A34A",
  warning: "F59E0B",
  negative: "DC2626",
  info: "2563EB",
};
const STATUS_COLORS: Record<string, string> = {
  Draft: "F59E0B",
  Active: "16A34A",
  Completed: "2563EB",
  Archived: "64748B",
};

export interface ExportData {
  session: Session;
  positions: Position[];
  nomineesByPosition: Record<string, Nominee[]>;
}

// ---------- PPTX ----------
export async function exportToPPTX(data: ExportData) {
  const { default: PptxGenJS } = await import("pptxgenjs");
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.title = data.session.title;

  const cover = pptx.addSlide();
  cover.background = { color: "0F172A" };
  cover.addText("SUCCESSION PLANNING", {
    x: 0.6, y: 0.6, w: 12, h: 0.4,
    fontSize: 14, color: "94A3B8", bold: true, charSpacing: 4,
  });
  cover.addText(data.session.title, {
    x: 0.6, y: 1.1, w: 12, h: 1.4,
    fontSize: 54, color: "FFFFFF", bold: true, fontFace: "Calibri",
  });
  cover.addText(`Year ${data.session.year}  •  ${data.session.status}`, {
    x: 0.6, y: 2.5, w: 12, h: 0.5,
    fontSize: 20, color: "CBD5E1",
  });
  cover.addShape("rect", {
    x: 0.6, y: 3.2, w: 1.6, h: 0.05, fill: { color: STATUS_COLORS[data.session.status] || "3B82F6" }, line: { color: STATUS_COLORS[data.session.status] || "3B82F6" },
  });
  const totalNominees = Object.values(data.nomineesByPosition).flat().length;
  const keyCount = data.positions.filter((p) => p.keyPosition).length;
  const discussedCount = data.positions.filter((p) => p.discussed).length;
  const stats = [
    { label: "Positions", value: String(data.positions.length) },
    { label: "Nominees", value: String(totalNominees) },
    { label: "Key Positions", value: String(keyCount) },
    { label: "Discussed", value: String(discussedCount) },
  ];
  stats.forEach((s, i) => {
    const x = 0.6 + i * 3.1;
    cover.addShape("roundRect", { x, y: 4.5, w: 2.8, h: 1.8, fill: { color: "1E293B" }, line: { color: "334155" }, rectRadius: 0.1 });
    cover.addText(s.value, { x, y: 4.7, w: 2.8, h: 0.9, fontSize: 44, color: "FFFFFF", bold: true, align: "center" });
    cover.addText(s.label, { x, y: 5.7, w: 2.8, h: 0.4, fontSize: 14, color: "94A3B8", align: "center", charSpacing: 2 });
  });

  // --- 2x1 layout: 2 positions stacked vertically, tiers are rows with horizontal nominees ---
  const MAX_NOM_PER_PAGE = 5;
  const NOM_CARD_W = 2.6;
  const NOM_CARD_H = 0.78;
  const NOM_GAP = 0.06;
  const TIER_LABEL_W = 0.85;
  const TIER_ROW_H = 0.88;
  const POS_HDR_H = 0.5;
  const POS_GAP = 0.15;

  const posGroups: Position[][] = [];
  for (let i = 0; i < data.positions.length; i += 2)
    posGroups.push(data.positions.slice(i, i + 2));

  let pptSlideNum = 1;
  posGroups.forEach((group) => {
    const batches = group.map(p => {
      const an = data.nomineesByPosition[p.id] || [];
      const tierNoms = TIERS.map(t => an.filter(n => n.tier === t.id));
      const pages: Nominee[][][] = [];
      let page: Nominee[][] = [[], [], []];
      let count = 0;
      for (let ti = 0; ti < TIERS.length; ti++) {
        for (const n of tierNoms[ti]) {
          if (count >= MAX_NOM_PER_PAGE) {
            pages.push(page);
            page = [[], [], []];
            count = 0;
          }
          page[ti].push(n);
          count++;
        }
      }
      if (page.some(t => t.length > 0)) pages.push(page);
      if (pages.length === 0) pages.push([[], [], []]);
      return { pages };
    });

    const grpMaxPg = Math.max(...batches.map(b => b.pages.length));
    for (let pg = 0; pg < grpMaxPg; pg++) {
      const s = pptx.addSlide();
      s.background = { color: "F8FAFC" };
      s.addShape("rect", { x: 0, y: 0, w: 13.333, h: 0.85, fill: { color: "0F172A" } });
      s.addText("SUCCESSION PLANNING", { x: 0.5, y: 0.12, w: 8, h: 0.25, fontSize: 11, color: "94A3B8", bold: true, charSpacing: 3 });
      s.addText(data.session.title, { x: 0.5, y: 0.4, w: 8, h: 0.35, fontSize: 18, bold: true, color: "FFFFFF" });
      s.addShape("roundRect", { x: 11.5, y: 0.25, w: 1.4, h: 0.35, fill: { color: "334155" }, rectRadius: 0.05 });
      s.addText(`Year ${data.session.year}`, { x: 11.5, y: 0.25, w: 1.4, h: 0.35, fontSize: 10, color: "CBD5E1", align: "center", valign: "middle" });

      group.forEach((p, ci) => {
        const py = 1.0 + ci * (POS_HDR_H + 3 * TIER_ROW_H + POS_GAP);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg] : null;

        s.addShape("roundRect", { x: 0.35, y: py, w: 12.633, h: POS_HDR_H, fill: { color: "0F172A" }, rectRadius: 0.04 });
        s.addText(p.title, { x: 0.5, y: py + 0.03, w: 10, h: 0.22, fontSize: 13, bold: true, color: "FFFFFF" });
        s.addText(`L${p.level}  •  ${p.department}  •  ${p.incumbent}`, { x: 0.5, y: py + 0.26, w: 10, h: 0.18, fontSize: 8, color: "94A3B8" });
        let badgeX = 12.633 + 0.35 - 0.1;
        if (p.discussed) {
          badgeX -= 0.48;
          s.addShape("roundRect", { x: badgeX, y: py + 0.06, w: 0.44, h: 0.18, fill: { color: "16A34A" }, rectRadius: 0.03 });
          s.addText("D", { x: badgeX, y: py + 0.06, w: 0.44, h: 0.18, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
          badgeX -= 0.06;
        }
        if (p.keyPosition) {
          badgeX -= 0.46;
          s.addShape("roundRect", { x: badgeX, y: py + 0.06, w: 0.42, h: 0.18, fill: { color: "F59E0B" }, rectRadius: 0.03 });
          s.addText("K", { x: badgeX, y: py + 0.06, w: 0.42, h: 0.18, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
        }

        TIERS.forEach((t, ti) => {
          const ry = py + POS_HDR_H + ti * TIER_ROW_H;
          const batch = pageContent ? pageContent[ti] : [];

          s.addShape("rect", { x: 0.35, y: ry, w: TIER_LABEL_W, h: TIER_ROW_H - 0.03, fill: { color: TIER_COLORS[t.id] } });
          s.addText(t.label.replace("Tier ", "T"), { x: 0.35, y: ry, w: TIER_LABEL_W, h: TIER_ROW_H - 0.03, fontSize: 10, bold: true, color: "0F172A", align: "center", valign: "middle" });

          if (batch.length === 0) {
            s.addText("—", { x: 0.35 + TIER_LABEL_W + 0.08, y: ry, w: 2, h: TIER_ROW_H - 0.03, fontSize: 8, italic: true, color: "94A3B8", valign: "middle" });
          } else {
            let nx = 0.35 + TIER_LABEL_W + 0.08;
            batch.forEach((n) => {
              const cw = Math.min(NOM_CARD_W, (12.633 - TIER_LABEL_W - 0.16) / batch.length);
              if (nx + cw > 0.35 + 12.633) return;
              s.addShape("roundRect", { x: nx, y: ry + 0.04, w: cw - NOM_GAP, h: NOM_CARD_H, fill: { color: "F8FAFC" }, line: { color: "E2E8F0" }, rectRadius: 0.03 });
              s.addText(n.name, { x: nx + 0.06, y: ry + 0.06, w: cw - 0.18, h: 0.18, fontSize: 9, bold: true, color: "0F172A" });
              s.addText(n.email, { x: nx + 0.06, y: ry + 0.22, w: cw - 0.18, h: 0.14, fontSize: 7, color: "64748B" });
              s.addText(`Tenure: ${n.tenureYears} Years`, { x: nx + 0.06, y: ry + 0.36, w: cw - 0.18, h: 0.14, fontSize: 7, color: "2563EB" });
              if (n.skills.length > 0) {
                const badges = n.skills.map(sk => ({
                  text: ` ${sk.name} `,
                  options: { fontSize: 5, color: "FFFFFF", bold: true, highlight: SKILL_COLORS[sk.type] },
                }));
                s.addText(badges as any, { x: nx + 0.06, y: ry + 0.5, w: cw - 0.18, h: 0.22, fontSize: 5, valign: "top" });
              }
              nx += cw + 0.04;
            });
          }
        });
      });
      s.addText(`${data.session.title}  •  Year ${data.session.year}  •  ${pptSlideNum}`, {
        x: 0.5, y: 7.15, w: 12, h: 0.25, fontSize: 9, color: "94A3B8",
      });
      pptSlideNum++;
    }
  });

  await pptx.writeFile({ fileName: `${data.session.title.replace(/\s+/g, "_")}.pptx` });
}

// ---------- PDF ----------
export async function exportToPDF(data: ExportData) {
  const { jsPDF } = await import("jspdf");
  const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();

  doc.setFillColor(15, 23, 42);
  doc.rect(0, 0, pageW, pageH, "F");
  doc.setTextColor(148, 163, 184);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11);
  doc.text("SUCCESSION PLANNING", 40, 60);
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(38);
  doc.text(data.session.title, 40, 130);
  doc.setFontSize(14);
  doc.setTextColor(203, 213, 225);
  doc.setFont("helvetica", "normal");
  doc.text(`Year ${data.session.year}  |  ${data.session.status}`, 40, 160);

  const total = Object.values(data.nomineesByPosition).flat().length;
  const key = data.positions.filter((p) => p.keyPosition).length;
  const disc = data.positions.filter((p) => p.discussed).length;
  const stats = [
    ["Positions", String(data.positions.length)],
    ["Nominees", String(total)],
    ["Key Positions", String(key)],
    ["Discussed", String(disc)],
  ];
  const cardW = (pageW - 80 - 30) / 4;
  stats.forEach(([label, value], i) => {
    const x = 40 + i * (cardW + 10);
    doc.setFillColor(30, 41, 59);
    doc.roundedRect(x, 220, cardW, 110, 8, 8, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(30);
    doc.setFont("helvetica", "bold");
    doc.text(value, x + cardW / 2, 275, { align: "center" });
    doc.setFontSize(10);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(148, 163, 184);
    doc.text(label, x + cardW / 2, 305, { align: "center" });
  });

  // --- 2x1 layout: 2 positions stacked, tiers are rows with horizontal nominees ---
  const PDF_MAX_NOM_PER_PAGE = 5;
  const PDF_TIER_LABEL_W = 50;
  const PDF_TIER_ROW_H = 42;
  const PDF_NOM_CARD_H = 36;
  const PDF_NOM_CARD_W = 130;
  const PDF_NOM_GAP = 4;
  const PDF_POS_HDR_H = 28;
  const PDF_POS_GAP = 10;
  const PDF_HEADER_H = 50;

  const pdfPosGroups: Position[][] = [];
  for (let i = 0; i < data.positions.length; i += 2)
    pdfPosGroups.push(data.positions.slice(i, i + 2));

  let pdfPageNum = 1;
  pdfPosGroups.forEach((group) => {
    const batches = group.map(p => {
      const an = data.nomineesByPosition[p.id] || [];
      const tierNoms = TIERS.map(t => an.filter(n => n.tier === t.id));
      const pages: Nominee[][][] = [];
      let page: Nominee[][] = [[], [], []];
      let count = 0;
      for (let ti = 0; ti < TIERS.length; ti++) {
        for (const n of tierNoms[ti]) {
          if (count >= PDF_MAX_NOM_PER_PAGE) {
            pages.push(page);
            page = [[], [], []];
            count = 0;
          }
          page[ti].push(n);
          count++;
        }
      }
      if (page.some(t => t.length > 0)) pages.push(page);
      if (pages.length === 0) pages.push([[], [], []]);
      return { pages };
    });

    const grpMaxPg = Math.max(...batches.map(b => b.pages.length));
    for (let pg = 0; pg < grpMaxPg; pg++) {
      doc.addPage();
      doc.setFillColor(15, 23, 42);
      doc.rect(0, 0, pageW, PDF_HEADER_H, "F");
      doc.setTextColor(255, 255, 255);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(14);
      doc.text("SUCCESSION PLANNING", 20, 18);
      doc.setFontSize(12);
      doc.text(data.session.title, 20, 38);
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(203, 213, 225);
      doc.text(`Year ${data.session.year}`, pageW - 70, 18);
      doc.text(`${pdfPageNum}`, pageW - 70, 34);

      group.forEach((p, ci) => {
        const py = PDF_HEADER_H + 6 + ci * (PDF_POS_HDR_H + 3 * PDF_TIER_ROW_H + PDF_POS_GAP);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg] : null;

        doc.setFillColor(15, 23, 42);
        doc.roundedRect(20, py, pageW - 40, PDF_POS_HDR_H, 4, 4, "F");
        doc.rect(20, py + PDF_POS_HDR_H / 2, pageW - 40, PDF_POS_HDR_H / 2, "F");
        doc.setTextColor(255, 255, 255);
        doc.setFont("helvetica", "bold");
        doc.setFontSize(11);
        doc.text(p.title, 28, py + 11);
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7);
        doc.setTextColor(203, 213, 225);
        doc.text(`L${p.level} | ${p.department} | ${p.incumbent}`, 28, py + 23);
        let bx = pageW - 25;
        if (p.discussed) {
          bx -= 28;
          doc.setFillColor(22, 163, 74);
          doc.roundedRect(bx, py + 4, 26, 15, 2, 2, "F");
          doc.setTextColor(255, 255, 255);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(7);
          doc.text("D", bx + 13, py + 14, { align: "center" });
          bx -= 4;
        }
        if (p.keyPosition) {
          bx -= 26;
          doc.setFillColor(245, 158, 11);
          doc.roundedRect(bx, py + 4, 24, 15, 2, 2, "F");
          doc.setTextColor(255, 255, 255);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(7);
          doc.text("K", bx + 12, py + 14, { align: "center" });
        }

        TIERS.forEach((t, ti) => {
          const ry = py + PDF_POS_HDR_H + ti * PDF_TIER_ROW_H;
          const batch = pageContent ? pageContent[ti] : [];
          const [tr, tg, tb] = tierRGB(t.id);
          doc.setFillColor(tr, tg, tb);
          doc.roundedRect(20, ry, PDF_TIER_LABEL_W, PDF_TIER_ROW_H - 2, 3, 3, "F");
          doc.rect(20, ry + (PDF_TIER_ROW_H - 2) / 2, PDF_TIER_LABEL_W, (PDF_TIER_ROW_H - 2) / 2, "F");
          doc.setTextColor(15, 23, 42);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(8);
          doc.text(t.label.replace("Tier ", "T"), 20 + PDF_TIER_LABEL_W / 2, ry + (PDF_TIER_ROW_H - 2) / 2 + 3, { align: "center" });

          if (batch.length === 0) {
            doc.setFont("helvetica", "italic");
            doc.setFontSize(6);
            doc.setTextColor(148, 163, 184);
            doc.text("—", 20 + PDF_TIER_LABEL_W + 5, ry + (PDF_TIER_ROW_H - 2) / 2 + 3);
          } else {
            let nx = 20 + PDF_TIER_LABEL_W + 5;
            const avW = pageW - 40 - PDF_TIER_LABEL_W - 10;
            const cw = Math.min(PDF_NOM_CARD_W, avW / batch.length);
            batch.forEach((n) => {
              if (nx + cw > pageW - 25) return;
              doc.setFillColor(248, 250, 252);
              doc.setDrawColor(226, 232, 240);
              doc.roundedRect(nx, ry + 3, cw - PDF_NOM_GAP, PDF_NOM_CARD_H, 3, 3, "FD");
              doc.setFont("helvetica", "bold");
              doc.setFontSize(8);
              doc.setTextColor(15, 23, 42);
              doc.text(n.name, nx + 4, ry + 11);
              doc.setFont("helvetica", "normal");
              doc.setFontSize(6);
              doc.setTextColor(100, 116, 139);
              doc.text(n.email, nx + 4, ry + 19);
              doc.setFontSize(6);
              doc.setTextColor(37, 99, 235);
              doc.text(`Tenure: ${n.tenureYears} Years`, nx + 4, ry + 27);
              if (n.skills.length > 0) {
                let sx = nx + 4;
                const sy2 = ry + 30;
                n.skills.forEach((sk) => {
                  const [r2, g2, b2] = hexToRgb(SKILL_COLORS[sk.type]);
                  const sw = doc.getTextWidth(sk.name) + 5;
                  if (sx + sw > nx + cw - 4) return;
                  doc.setFillColor(r2, g2, b2);
                  doc.roundedRect(sx, sy2, sw, 7, 2, 2, "F");
                  doc.setTextColor(255, 255, 255);
                  doc.setFont("helvetica", "bold");
                  doc.setFontSize(4.5);
                  doc.text(sk.name, sx + sw / 2, sy2 + 5, { align: "center" });
                  sx += sw + 2;
                });
              }
              nx += cw + PDF_NOM_GAP;
            });
          }
        });
      });
      doc.setFontSize(7);
      doc.setTextColor(148, 163, 184);
      doc.setFont("helvetica", "normal");
      doc.text(`${data.session.title}  •  Year ${data.session.year}  •  ${pdfPageNum}`, 20, pageH - 8);
      pdfPageNum++;
    }
  });

  doc.save(`${data.session.title.replace(/\s+/g, "_")}.pdf`);
}

function tierRGB(id: string): [number, number, number] {
  const hex = TIER_COLORS[id] || "E2E8F0";
  return hexToRgb(hex);
}
function hexToRgb(hex: string): [number, number, number] {
  const n = parseInt(hex, 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}
