// Auto-generated from TS source — do not edit directly
// Source: ../basename(path, suffix) {
    if (suffix !== undefined)
      validateString(suffix, 'suffix');
    validateString(path, 'path');
    let start = 0;
    let end = -1;
    let matchedSlash = true;

    // Check for a drive letter prefix so as not to mistake the following
    // path separator as an extra separator at the end of the path that can be
    // disregarded
    if (path.length >= 2 &&
        isWindowsDeviceRoot(StringPrototypeCharCodeAt(path, 0)) &&
        StringPrototypeCharCodeAt(path, 1) === CHAR_COLON) {
      start = 2;
    }

    if (suffix !== undefined && suffix.length > 0 && suffix.length <= path.length) {
      if (suffix === path)
        return '';
      let extIdx = suffix.length - 1;
      let firstNonSlashEnd = -1;
      for (let i = path.length - 1; i >= start; --i) {
        const code = StringPrototypeCharCodeAt(path, i);
        if (isPathSeparator(code)) {
          // If we reached a path separator that was not part of a set of path
          // separators at the end of the string, stop now
          if (!matchedSlash) {
            start = i + 1;
            break;
          }
        } else {
          if (firstNonSlashEnd === -1) {
            // We saw the first non-path separator, remember this index in case
            // we need it if the extension ends up not matching
            matchedSlash = false;
            firstNonSlashEnd = i + 1;
          }
          if (extIdx >= 0) {
            // Try to match the explicit extension
            if (code === StringPrototypeCharCodeAt(suffix, extIdx)) {
              if (--extIdx === -1) {
                // We matched the extension, so mark this as the end of our path
                // component
                end = i;
              }
            } else {
              // Extension does not match, so our result is the entire path
              // component
              extIdx = -1;
              end = firstNonSlashEnd;
            }
          }
        }
      }

      if (start === end)
        end = firstNonSlashEnd;
      else if (end === -1)
        end = path.length;
      return StringPrototypeSlice(path, start, end);
    }
    for (let i = path.length - 1; i >= start; --i) {
      if (isPathSeparator(StringPrototypeCharCodeAt(path, i))) {
        // If we reached a path separator that was not part of a set of path
        // separators at the end of the string, stop now
        if (!matchedSlash) {
          start = i + 1;
          break;
        }
      } else if (end === -1) {
        // We saw the first non-path separator, mark this as the end of our
        // path component
        matchedSlash = false;
        end = i + 1;
      }
    }

    if (end === -1)
      return '';
    return StringPrototypeSlice(path, start, end);
  }.ts
// Generated: 2026-07-21
const TIERS = [
  { id: "T1", label: "Tier 1", range: "0-3 Years" },
  { id: "T2", label: "Tier 2", range: "4-6 Years" },
  { id: "T3", label: "Tier 3", range: "7-10 Years" },
];

const TIER_COLORS = {
  T1: "DBEAFE",
  T2: "FED7AA",
  T3: "BBF7D0",
};
const SKILL_COLORS = {
  positive: "16A34A",
  warning: "F59E0B",
  negative: "DC2626",
  info: "2563EB",
};
const STATUS_COLORS = {
  Draft: "F59E0B",
  Active: "16A34A",
  Completed: "2563EB",
  Archived: "64748B",
};

// ---------- PPTX ----------
export async function exportToPPTX(data ) {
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

  const NOM_H = 0.65;
  const NOM_GAP = 0.04;
  const TIER_HDR = 0.25;
  const POS_HDR = 0.5;
  const CELL_W = 6.2;
  const CELL_H = 3.0;
  const MAX_PER_TIER = Math.floor((CELL_H - POS_HDR - 0.04 - TIER_HDR - 0.06) / (NOM_H + NOM_GAP));

  const posGroups = [];
  for (let i = 0; i < data.positions.length; i += 4)
    posGroups.push(data.positions.slice(i, i + 4));

  let pptSlideNum = 1;
  posGroups.forEach((group) => {
    const batches = group.map(p => {
      const an = data.nomineesByPosition[p.id] || [];
      const tierChunks = TIERS.map(t => {
        const noms = an.filter(n => n.tier === t.id);
        const chunks = [];
        for (let i = 0; i < noms.length; i += MAX_PER_TIER)
          chunks.push(noms.slice(i, i + MAX_PER_TIER));
        return chunks;
      });
      const numPages = Math.max(...tierChunks.map(c => c.length), 1);
      const pages = [];
      for (let pg = 0; pg < numPages; pg++) {
        pages.push(tierChunks.map(c => (pg < c.length ? c[pg] : [])));
      }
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
        const col = ci % 2;
        const row = Math.floor(ci / 2);
        const cx = 0.35 + col * (CELL_W + 0.2);
        const cy = 1.1 + row * (CELL_H + 0.2);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg]  ;

        s.addShape("roundRect", { x: cx, y: cy, w: CELL_W, h: CELL_H, fill: { color: "FFFFFF" }, line: { color: "E2E8F0" }, rectRadius: 0.06 });

        s.addShape("rect", { x: cx, y: cy, w: CELL_W, h: POS_HDR, fill: { color: "0F172A" } });
        s.addText(p.title, { x: cx + 0.1, y: cy + 0.03, w: CELL_W - 1.6, h: 0.22, fontSize: 12, bold: true, color: "FFFFFF" });
        s.addText(`L${p.level}  •  ${p.department}  •  ${p.incumbent}`, { x: cx + 0.1, y: cy + 0.26, w: CELL_W - 1.6, h: 0.18, fontSize: 8, color: "CBD5E1" });
        let badgeX = cx + CELL_W - 0.1;
        if (p.discussed) {
          badgeX -= 0.45;
          s.addShape("roundRect", { x: badgeX, y: cy + 0.06, w: 0.4, h: 0.18, fill: { color: "16A34A" }, rectRadius: 0.03 });
          s.addText("D", { x: badgeX, y: cy + 0.06, w: 0.4, h: 0.18, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
          badgeX -= 0.06;
        }
        if (p.keyPosition) {
          badgeX -= 0.42;
          s.addShape("roundRect", { x: badgeX, y: cy + 0.06, w: 0.38, h: 0.18, fill: { color: "F59E0B" }, rectRadius: 0.03 });
          s.addText("K", { x: badgeX, y: cy + 0.06, w: 0.38, h: 0.18, fontSize: 7, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
        }

        const tierW = (CELL_W - 0.24) / TIERS.length;
        const tierY = cy + POS_HDR + 0.04;

        TIERS.forEach((t, ti) => {
          const tx = cx + 0.08 + ti * tierW;
          const batch = pageContent ? pageContent[ti] : [];

          s.addShape("rect", { x: tx, y: tierY, w: tierW - 0.08, h: TIER_HDR, fill: { color: TIER_COLORS[t.id] } });
          s.addText(t.label.replace("Tier ", "T"), { x: tx + 0.03, y: tierY, w: tierW - 0.14, h: TIER_HDR, fontSize: 8, bold: true, color: "0F172A", valign: "middle" });

          let ny = tierY + TIER_HDR + 0.02;
          if (batch.length === 0) {
            s.addText("—", { x: tx + 0.03, y: ny, w: tierW - 0.14, h: 0.2, fontSize: 7, italic: true, color: "94A3B8" });
          } else {
            batch.forEach((n) => {
              if (ny + NOM_H > cy + CELL_H - 0.04) return;
              s.addShape("roundRect", { x: tx + 0.03, y: ny, w: tierW - 0.14, h: NOM_H, fill: { color: "F8FAFC" }, line: { color: "E2E8F0" }, rectRadius: 0.03 });
              s.addText(n.name, { x: tx + 0.06, y: ny + 0.02, w: tierW - 0.26, h: 0.14, fontSize: 8, bold: true, color: "0F172A" });
              s.addText(n.email, { x: tx + 0.06, y: ny + 0.15, w: tierW - 0.26, h: 0.12, fontSize: 6, color: "64748B" });
              s.addText(`Tenure: ${n.tenureYears} Years`, { x: tx + 0.06, y: ny + 0.26, w: tierW - 0.26, h: 0.12, fontSize: 6, color: "2563EB" });
              if (n.skills.length > 0) {
                const badges = n.skills.map(sk => ({
                  text: ` ${sk.name} `,
                  options: { fontSize: 4, color: "FFFFFF", bold: true, highlight: SKILL_COLORS[sk.type] },
                }));
                s.addText(badges , { x: tx + 0.06, y: ny + 0.38, w: tierW - 0.26, h: 0.22, fontSize: 4, valign: "top" });
              }
              ny += NOM_H + NOM_GAP;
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
export async function exportToPDF(data ) {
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

  const PDF_NOM_H = 32;
  const PDF_NOM_GAP = 4;
  const PDF_TIER_HDR = 16;
  const PDF_POS_HDR = 30;
  const PDF_HEADER_H = 50;
  const PDF_CELL_W = (pageW - 30 - 12) / 2;
  const PDF_CELL_H = (pageH - PDF_HEADER_H - 20 - 12) / 2;
  const PDF_CELL_GAP = 12;
  const PDF_GRID_OX = 15;
  const PDF_GRID_OY = PDF_HEADER_H + 5;
  const PDF_MAX_PER_TIER = Math.floor((PDF_CELL_H - PDF_POS_HDR - 4 - PDF_TIER_HDR - 2 - 4) / (PDF_NOM_H + PDF_NOM_GAP));

  const pdfPosGroups = [];
  for (let i = 0; i < data.positions.length; i += 4)
    pdfPosGroups.push(data.positions.slice(i, i + 4));

  let pdfPageNum = 1;
  pdfPosGroups.forEach((group) => {
    const batches = group.map(p => {
      const an = data.nomineesByPosition[p.id] || [];
      const tierChunks = TIERS.map(t => {
        const noms = an.filter(n => n.tier === t.id);
        const chunks = [];
        for (let i = 0; i < noms.length; i += PDF_MAX_PER_TIER)
          chunks.push(noms.slice(i, i + PDF_MAX_PER_TIER));
        return chunks;
      });
      const numPages = Math.max(...tierChunks.map(c => c.length), 1);
      const pages = [];
      for (let pg = 0; pg < numPages; pg++) {
        pages.push(tierChunks.map(c => (pg < c.length ? c[pg] : [])));
      }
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
      doc.text("SUCCESSION PLANNING", PDF_GRID_OX, 18);
      doc.setFontSize(12);
      doc.text(data.session.title, PDF_GRID_OX, 38);
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(203, 213, 225);
      doc.text(`Year ${data.session.year}`, pageW - PDF_GRID_OX - 50, 18);
      doc.text(`${pdfPageNum}`, pageW - PDF_GRID_OX - 50, 34);

      group.forEach((p, ci) => {
        const col = ci % 2;
        const row = Math.floor(ci / 2);
        const cx = PDF_GRID_OX + col * (PDF_CELL_W + PDF_CELL_GAP);
        const cy = PDF_GRID_OY + row * (PDF_CELL_H + PDF_CELL_GAP);
        const pageContent = pg < batches[ci].pages.length ? batches[ci].pages[pg]  ;

        doc.setDrawColor(226, 232, 240);
        doc.setFillColor(255, 255, 255);
        doc.roundedRect(cx, cy, PDF_CELL_W, PDF_CELL_H, 5, 5, "FD");

        doc.setFillColor(15, 23, 42);
        doc.roundedRect(cx, cy, PDF_CELL_W, PDF_POS_HDR, 5, 5, "F");
        doc.rect(cx, cy + PDF_POS_HDR / 2, PDF_CELL_W, PDF_POS_HDR / 2, "F");
        doc.setTextColor(255, 255, 255);
        doc.setFont("helvetica", "bold");
        doc.setFontSize(10);
        doc.text(p.title, cx + 8, cy + 10);
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7);
        doc.setTextColor(203, 213, 225);
        doc.text(`L${p.level} | ${p.department} | ${p.incumbent}`, cx + 8, cy + 24);

        let bx = cx + PDF_CELL_W - 5;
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

        const tierW = (PDF_CELL_W - 12) / TIERS.length;
        const tierY = cy + PDF_POS_HDR + 4;

        TIERS.forEach((t, ti) => {
          const tx = cx + 5 + ti * tierW;
          const batch = pageContent ? pageContent[ti] : [];
          const [tr, tg, tb] = tierRGB(t.id);
          doc.setFillColor(tr, tg, tb);
          doc.roundedRect(tx, tierY, tierW - 3, PDF_TIER_HDR, 3, 3, "F");
          doc.rect(tx, tierY + PDF_TIER_HDR / 2, tierW - 3, PDF_TIER_HDR / 2, "F");
          doc.setTextColor(15, 23, 42);
          doc.setFont("helvetica", "bold");
          doc.setFontSize(7);
          doc.text(t.label.replace("Tier ", "T"), tx + 3, tierY + 11);

          let ny = tierY + PDF_TIER_HDR + 2;
          if (batch.length === 0) {
            doc.setFont("helvetica", "italic");
            doc.setFontSize(6);
            doc.setTextColor(148, 163, 184);
            doc.text("—", tx + 3, ny + 6);
          } else {
            batch.forEach((n) => {
              if (ny + PDF_NOM_H > cy + PDF_CELL_H - 4) return;
              doc.setFillColor(248, 250, 252);
              doc.setDrawColor(226, 232, 240);
              doc.roundedRect(tx + 2, ny, tierW - 7, PDF_NOM_H, 3, 3, "FD");
              doc.setFont("helvetica", "bold");
              doc.setFontSize(7);
              doc.setTextColor(15, 23, 42);
              doc.text(n.name, tx + 5, ny + 7);
              doc.setFont("helvetica", "normal");
              doc.setFontSize(5.5);
              doc.setTextColor(100, 116, 139);
              doc.text(n.email, tx + 5, ny + 15);
              doc.setFontSize(5.5);
              doc.setTextColor(37, 99, 235);
              doc.text(`Tenure: ${n.tenureYears} Years`, tx + 5, ny + 22);
              if (n.skills.length > 0) {
                let sx = tx + 5;
                const sy2 = ny + 24;
                n.skills.forEach((sk) => {
                  const [r2, g2, b2] = hexToRgb(SKILL_COLORS[sk.type]);
                  const sw = doc.getTextWidth(sk.name) + 5;
                  if (sx + sw > tx + tierW - 6) return;
                  doc.setFillColor(r2, g2, b2);
                  doc.roundedRect(sx, sy2, sw, 7, 2, 2, "F");
                  doc.setTextColor(255, 255, 255);
                  doc.setFont("helvetica", "bold");
                  doc.setFontSize(4);
                  doc.text(sk.name, sx + sw / 2, sy2 + 5, { align: "center" });
                  sx += sw + 2;
                });
              }
              ny += PDF_NOM_H + PDF_NOM_GAP;
            });
          }
        });
      });

      doc.setFontSize(7);
      doc.setTextColor(148, 163, 184);
      doc.setFont("helvetica", "normal");
      doc.text(`${data.session.title}  •  Year ${data.session.year}  •  ${pdfPageNum}`, PDF_GRID_OX, pageH - 8);
      pdfPageNum++;
    }
  });

  doc.save(`${data.session.title.replace(/\s+/g, "_")}.pdf`);
}

function tierRGB(id ) {
  const hex = TIER_COLORS[id] || "E2E8F0";
  return hexToRgb(hex);
}
function hexToRgb(hex ) {
  const n = parseInt(hex, 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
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

export async function runDemo() {
  console.log("Generating PPTX demo: 2x2 grid layout...");
  await exportToPPTX(SAMPLE_DATA);
  console.log("Done! File saved as Executive_Succession_Review.pptx");
}

if (typeof process !== "undefined" && process.argv[1]) {
  const __url = new URL(process.argv[1], "file:");
  if (__url.href === import.meta.url) {
    runDemo();
  }
}
