/*
 * Tredence — US Payments Industry Deep Research Report
 * Comprehensive 25-page analysis with quarterly data, AI deployment,
 * and FY26-FY27 forecasts.
 */

const docx = require("docx");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  Header, Footer, PageNumber, BorderStyle, ShadingType,
  Table, TableRow, TableCell, WidthType, TableLayoutType,
  PageOrientation, ImageRun,
} = docx;

const COLORS = {
  navy: "0E2A4E", navyLt: "1B4F8C", gold: "B8893A", goldLt: "F2E2C0",
  ink: "1F2937", grey: "475569", greyLt: "94A3B8",
  iceLt: "E8EFFC", ice: "CADCFC", white: "FFFFFF",
  divider: "C8CFE0", green: "10B981", amber: "F59E0B", red: "DC2626",
};
const FONT = "Calibri";

const tr = (text, opts = {}) => new TextRun({ text, font: FONT, ...opts });
const spacer = (h = 100) => new Paragraph({ children: [tr("")], spacing: { before: h, after: 0 } });

function h1(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 30, color: COLORS.navy })],
    spacing: { before: 360, after: 120 },
    border: { bottom: { color: COLORS.gold, size: 8, style: BorderStyle.SINGLE, space: 4 } },
  });
}
function h2(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 25, color: COLORS.navy })],
    spacing: { before: 280, after: 100 },
  });
}
function h3(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 22, color: COLORS.navyLt })],
    spacing: { before: 200, after: 80 },
  });
}
function h4(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 20, color: COLORS.navy })],
    spacing: { before: 140, after: 60 },
  });
}
function body(text) {
  return new Paragraph({
    children: [tr(text, { size: 20, color: COLORS.ink })],
    spacing: { before: 60, after: 60, line: 290 },
    alignment: AlignmentType.JUSTIFIED,
  });
}
function bullet(text, level = 0) {
  return new Paragraph({
    children: [tr(text, { size: 20, color: COLORS.ink })],
    spacing: { before: 40, after: 40, line: 280 },
    bullet: { level },
    indent: { left: 360 + level * 360, hanging: 200 },
  });
}
function bulletRuns(runs, level = 0) {
  return new Paragraph({
    children: runs,
    spacing: { before: 40, after: 40, line: 280 },
    bullet: { level },
    indent: { left: 360 + level * 360, hanging: 200 },
  });
}

function callout(textBlocks, fill = COLORS.iceLt, accent = COLORS.navy) {
  return new Table({
    rows: [new TableRow({ children: [new TableCell({
      width: { size: 9360, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: accent },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: accent },
        right: { style: BorderStyle.SINGLE, size: 4, color: accent },
        left: { style: BorderStyle.SINGLE, size: 18, color: accent },
      },
      margins: { top: 160, bottom: 160, left: 240, right: 240 },
      children: textBlocks.map(r => new Paragraph({
        children: Array.isArray(r) ? r : [tr(r, { size: 20, color: COLORS.ink })],
        spacing: { before: 40, after: 40, line: 280 },
      })),
    })] })],
    layout: TableLayoutType.FIXED,
    width: { size: 9360, type: WidthType.DXA },
  });
}

function dataTable(headerCells, rows, colWidths) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  const headerRow = new TableRow({
    tableHeader: true,
    children: headerCells.map((h, i) => new TableCell({
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: COLORS.navy },
      margins: { top: 100, bottom: 100, left: 120, right: 120 },
      children: [new Paragraph({
        children: [tr(h, { bold: true, size: 17, color: COLORS.white })],
        spacing: { before: 0, after: 0 },
      })],
    })),
  });
  const bodyRows = rows.map((row, ri) => new TableRow({
    children: row.map((cell, ci) => new TableCell({
      width: { size: colWidths[ci], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: ri % 2 === 0 ? COLORS.white : COLORS.iceLt },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        bottom: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        left: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
        right: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
      },
      children: [new Paragraph({
        children: [tr(String(cell), { size: 16, color: ci === 0 ? COLORS.navy : COLORS.ink, bold: ci === 0 })],
        spacing: { before: 0, after: 0, line: 240 },
      })],
    })),
  }));
  return new Table({
    rows: [headerRow, ...bodyRows],
    layout: TableLayoutType.FIXED,
    width: { size: totalW, type: WidthType.DXA },
  });
}

function image(filepath, widthPx = 700, heightPx = 350) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 60 },
    children: [new ImageRun({
      data: fs.readFileSync(filepath),
      transformation: { width: widthPx, height: heightPx },
    })],
  });
}
function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [tr(text, { size: 16, italic: true, color: COLORS.grey })],
    spacing: { before: 20, after: 120 },
  });
}
function pageBreak() { return new Paragraph({ children: [tr("")], pageBreakBefore: true }); }

// =============================================================
// BUILD CONTENT
// =============================================================
const content = [];

// COVER
content.push(new Paragraph({
  children: [tr("DEEP RESEARCH REPORT", { bold: true, size: 18, color: COLORS.gold, characterSpacing: 60 })],
  spacing: { before: 1800, after: 80 },
}));
content.push(new Paragraph({
  children: [tr("US Payments Industry", { bold: true, size: 60, color: COLORS.navy })],
  spacing: { before: 200, after: 0 },
}));
content.push(new Paragraph({
  children: [tr("Quarterly performance, AI deployment and FY26–FY27 forecasts", { italic: true, size: 26, color: COLORS.grey })],
  spacing: { before: 100, after: 600 },
}));
content.push(new Paragraph({
  children: [tr("")],
  border: { bottom: { color: COLORS.gold, size: 16, style: BorderStyle.SINGLE, space: 4 } },
  spacing: { before: 0, after: 200 },
}));
content.push(callout([
  "A 14-quarter, three-company synthesis covering Visa, Mastercard and Fiserv from Q1 FY2023 through the most recently reported quarter (Visa Q2 FY2026; Mastercard Q1 2026; Fiserv Q4 2025). Includes a forecast model with three independent methods ensembled, month-by-month industry timeline, and a deep AI-usage analysis structured for an AI-engineering audience.",
  "",
  "How to read: sections 1–2 are the executive synthesis; section 3 is macro market; sections 4–6 are per-company deep-dives; section 7 is AI deployment; section 8 is forecast methodology; sections 9–10 are sources and methodology.",
], COLORS.iceLt, COLORS.navy));
content.push(new Paragraph({
  children: [
    tr("Prepared by  ", { size: 18, color: COLORS.grey }),
    tr("Tredence AI Engineering", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 800, after: 40 },
}));
content.push(new Paragraph({
  children: [
    tr("Data through  ", { size: 18, color: COLORS.grey }),
    tr("Visa Q2 FY26 (Mar 2026)  ·  Mastercard Q1 2026 (Mar 2026)  ·  Fiserv Q4 2025 (Dec 2025)", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 0, after: 40 },
}));
content.push(pageBreak());

// Module exports for parts 2 and 3 to consume
module.exports = { content, tr, h1, h2, h3, h4, body, bullet, bulletRuns, callout, dataTable, image, caption, pageBreak, spacer, COLORS, FONT };
