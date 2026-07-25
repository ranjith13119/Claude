import type { Nominee, Position, Session } from "./types";
import { TIERS } from "./types";

const TIER_COLORS: Record<string, string> = {
  T1: "DBEAFE", // blue-100
  T2: "FED7AA", // orange-100
  T3: "BBF7D0", // green-100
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
  pptx.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pptx.title = data.session.title;

  // --- Cover slide ---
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
  // Summary stats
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

  // --- Comparative layout: positions in columns, paginated ---
  const MAX_NOM_PER_PAGE = 5;
  const NOM_H = 0.78;
  const NOM_GAP = 0.04;
  const TIER_HDR = 0.25;
  const POS_HDR = 0.6;
  const PPT_COL_W = (13.333 - 0.7) / 4;
  const PPT_COL_GAP = 0.07;
  const PPT_COL_OX = 0.3;

  const posGroups: Position[][] = [];
  for (let i = 0; i < data.positions.length; i += 4)
    posGroups.push(data.positions.slice(i, i + 4));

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
        const cx = PPT_COL_OX + ci * (PPT_COL_W + PPT_COL_GAP);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg] : null;
        let cy = 1.0;

        s.addShape("roundRect", { x: cx, y: cy, w: PPT_COL_W, h: POS_HDR, fill: { color: "0F172A" }, rectRadius: 0.04 });
        s.addText(p.title, { x: cx + 0.08, y: cy + 0.03, w: PPT_COL_W - 0.16, h: 0.24, fontSize: 12, bold: true, color: "FFFFFF" });
        s.addText(`L${p.level}  •  ${p.department}`, { x: cx + 0.08, y: cy + 0.23, w: PPT_COL_W - 0.16, h: 0.18, fontSize: 8, color: "94A3B8" });
        s.addText(p.incumbent, { x: cx + 0.08, y: cy + 0.41, w: PPT_COL_W - 0.16, h: 0.18, fontSize: 8, color: "94A3B8" });
        let badgeX = cx + PPT_COL_W - 0.08;
        if (p.discussed) {
          badgeX -= 0.45;
          s.addShape("roundRect", { x: badgeX, y: cy + 0.08, w: 0.4, h: 0.16, fill: { color: "16A34A" }, rectRadius: 0.03 });
          s.addText("D", { x: badgeX, y: cy + 0.08, w: 0.4, h: 0.16, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
          badgeX -= 0.06;
        }
        if (p.keyPosition) {
          badgeX -= 0.42;
          s.addShape("roundRect", { x: badgeX, y: cy + 0.08, w: 0.38, h: 0.16, fill: { color: "F59E0B" }, rectRadius: 0.03 });
          s.addText("K", { x: badgeX, y: cy + 0.08, w: 0.38, h: 0.16, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
        }
        cy += POS_HDR + 0.05;

        TIERS.forEach((t) => {
          const batch = pageContent ? pageContent[TIERS.indexOf(t)] : [];
          s.addShape("rect", { x: cx, y: cy, w: PPT_COL_W, h: TIER_HDR, fill: { color: TIER_COLORS[t.id] } });
          s.addText(`${t.label.replace("Tier ", "T")}`, { x: cx + 0.06, y: cy, w: PPT_COL_W - 0.12, h: TIER_HDR, fontSize: 9, bold: true, color: "0F172A", valign: "middle" });
          cy += TIER_HDR + 0.03;

          if (batch.length === 0) {
            s.addText("—", { x: cx + 0.06, y: cy, w: PPT_COL_W - 0.12, h: 0.25, fontSize: 8, italic: true, color: "94A3B8" });
            cy += 0.28;
          } else {
            batch.forEach((n) => {
              s.addShape("roundRect", { x: cx + 0.04, y: cy, w: PPT_COL_W - 0.08, h: NOM_H, fill: { color: "F8FAFC" }, line: { color: "E2E8F0" }, rectRadius: 0.03 });
              s.addText(n.name, { x: cx + 0.08, y: cy + 0.03, w: PPT_COL_W - 0.2, h: 0.16, fontSize: 10, bold: true, color: "0F172A" });
              s.addText(n.email, { x: cx + 0.08, y: cy + 0.18, w: PPT_COL_W - 0.2, h: 0.14, fontSize: 7.5, color: "64748B" });
              s.addText(`Tenure: ${n.tenureYears} Years`, { x: cx + 0.08, y: cy + 0.31, w: PPT_COL_W - 0.2, h: 0.14, fontSize: 7.5, color: "2563EB" });
              if (n.skills.length > 0) {
                const badges = n.skills.map(sk => ({
                  text: ` ${sk.name} `,
                  options: { fontSize: 5, color: "FFFFFF", bold: true, highlight: SKILL_COLORS[sk.type] },
                }));
                s.addText(badges as any, { x: cx + 0.08, y: cy + 0.45, w: PPT_COL_W - 0.2, h: 0.28, fontSize: 5, valign: "top" });
              }
              cy += NOM_H + NOM_GAP;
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

  // Cover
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

  // --- Comparative layout: positions in columns, paginated ---
  const PDF_MAX_NOM_PER_PAGE = 5;
  const PDF_NOM_H = 38;
  const PDF_NOM_GAP = 5;
  const PDF_TIER_HDR = 16;
  const PDF_POS_HDR = 34;
  const PDF_HEADER_H = 50;
  const PDF_COL_W = (pageW - 30 - 6 * 3) / 4;
  const PDF_COL_OX = 15;

  const pdfPosGroups: Position[][] = [];
  for (let i = 0; i < data.positions.length; i += 4)
    pdfPosGroups.push(data.positions.slice(i, i + 4));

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
      doc.text("SUCCESSION PLANNING", PDF_COL_OX, 18);
      doc.setFontSize(12);
      doc.text(data.session.title, PDF_COL_OX, 38);
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(203, 213, 225);
      doc.text(`Year ${data.session.year}`, pageW - PDF_COL_OX - 50, 18);
      doc.text(`${pdfPageNum}`, pageW - PDF_COL_OX - 50, 34);

      group.forEach((p, ci) => {
        const cx = PDF_COL_OX + ci * (PDF_COL_W + 6);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg] : null;
        let cy = PDF_HEADER_H + 5;

        doc.setFillColor(15, 23, 42);
        doc.roundedRect(cx, cy, PDF_COL_W, PDF_POS_HDR, 4, 4, "F");
        doc.rect(cx, cy + PDF_POS_HDR / 2, PDF_COL_W, PDF_POS_HDR / 2, "F");
        doc.setTextColor(255, 255, 255);
        doc.setFont("helvetica", "bold");
        doc.setFontSize(10);
        doc.text(p.title, cx + 5, cy + 11);
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7);
        doc.setTextColor(203, 213, 225);
        doc.text(`L${p.level} | ${p.department}`, cx + 5, cy + 24);
        doc.text(p.incumbent, cx + 5, cy + 31);
        let bx = cx + PDF_COL_W - 4;
        if (p.discussed) {
          bx -= 24;
          doc.setFillColor(22, 163, 74);
          doc.roundedRect(bx, cy + 4, 22, 15, 2, 2, "F");
          doc.setTextColor(255, 255, 255);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(7);
          doc.text("D", bx + 11, cy + 14, { align: "center" });
          bx -= 4;
        }
        if (p.keyPosition) {
          bx -= 22;
          doc.setFillColor(245, 158, 11);
          doc.roundedRect(bx, cy + 4, 20, 15, 2, 2, "F");
          doc.setTextColor(255, 255, 255);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(7);
          doc.text("K", bx + 10, cy + 14, { align: "center" });
        }
        cy += PDF_POS_HDR + 5;

        TIERS.forEach((t) => {
          const batch = pageContent ? pageContent[TIERS.indexOf(t)] : [];
          const [tr, tg, tb] = tierRGB(t.id);
          doc.setFillColor(tr, tg, tb);
          doc.rect(cx + 2, cy, PDF_COL_W - 4, PDF_TIER_HDR, "F");
          doc.setTextColor(15, 23, 42);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(8);
          doc.text(t.label.replace("Tier ", "T"), cx + 5, cy + 11);
          cy += PDF_TIER_HDR + 2;

          if (batch.length === 0) {
            doc.setFont("helvetica", "italic");
            doc.setFontSize(7);
            doc.setTextColor(148, 163, 184);
            doc.text("—", cx + PDF_COL_W / 2, cy + 9, { align: "center" });
            cy += 18;
          } else {
            batch.forEach((n) => {
              doc.setFillColor(248, 250, 252);
              doc.setDrawColor(226, 232, 240);
              doc.roundedRect(cx + 3, cy, PDF_COL_W - 6, PDF_NOM_H, 3, 3, "FD");
              doc.setFont("helvetica", "bold");
              doc.setFontSize(8);
              doc.setTextColor(15, 23, 42);
              doc.text(n.name, cx + 6, cy + 8);
              doc.setFont("helvetica", "normal");
              doc.setFontSize(6.5);
              doc.setTextColor(100, 116, 139);
              doc.text(n.email, cx + 6, cy + 17);
              doc.setFontSize(6.5);
              doc.setTextColor(37, 99, 235);
              doc.text(`Tenure: ${n.tenureYears} Years`, cx + 6, cy + 25);
              if (n.skills.length > 0) {
                let sx = cx + 6;
                const sy2 = cy + 27;
                n.skills.forEach((sk) => {
                  const [r2, g2, b2] = hexToRgb(SKILL_COLORS[sk.type]);
                  const sw = doc.getTextWidth(sk.name) + 6;
                  if (sx + sw > cx + PDF_COL_W - 6) return;
                  doc.setFillColor(r2, g2, b2);
                  doc.roundedRect(sx, sy2, sw, 9, 2, 2, "F");
                  doc.setTextColor(255, 255, 255);
                  doc.setFont("helvetica", "bold");
                  doc.setFontSize(5);
                  doc.text(sk.name, sx + sw / 2, sy2 + 6, { align: "center" });
                  sx += sw + 2;
                });
              }
              cy += PDF_NOM_H + PDF_NOM_GAP;
            });
          }
        });
      });
      doc.setFontSize(7);
      doc.setTextColor(148, 163, 184);
      doc.setFont("helvetica", "normal");
      doc.text(`${data.session.title}  •  Year ${data.session.year}  •  ${pdfPageNum}`, PDF_COL_OX, pageH - 8);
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
