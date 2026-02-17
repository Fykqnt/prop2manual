#!/usr/bin/env node
/**
 * prop2manual.js - Unified pipeline: PDF proposal → PPTX operational manual.
 *
 * Usage:
 *   node scripts/prop2manual.js <input.pdf> [output.pptx]
 *   Default output: ./tmp/<basename>_運営マニュアル.pptx
 *
 * Combines PDF text extraction (pdf-parse) and PPTX generation (pptxgenjs)
 * into a single script with a centralized LAYOUT system that prevents
 * coordinate misalignment across slides.
 */

const fs = require("fs");
const path = require("path");
const pdfParse = require("pdf-parse");
const pptxgen = require("pptxgenjs");

// ============================================================
// SLIDE DIMENSIONS & LAYOUT SYSTEM
// ============================================================
// All positioning derives from this single config.
// No raw coordinate numbers should appear outside LAYOUT.

const SLIDE = { w: 10, h: 5.625 };

const LAYOUT = {
  margin: { left: 0.5, right: 0.5, top: 0.1, bottom: 0.4 },

  header: {
    x: 0, y: 0, w: SLIDE.w, h: 0.9,
    textX: 0.5, textY: 0.1, textW: 9.0, textH: 0.7,
  },

  content: {
    x: 0.5, y: 1.1, w: 9.0, h: 4.1,
  },

  pageNum: {
    x: 9.0, y: 5.2, w: 0.8, h: 0.3,
  },

  columns: {
    left:  { x: 0.5, w: 4.3 },
    right: { x: 5.2, w: 4.3 },
    gap: 0.4,
  },

  footer: {
    x: 0.5, y: 4.9, w: 9.0, h: 0.4,
  },

  table: {
    x: 0.5, y: 1.2, w: 9.0,
  },
};

// ============================================================
// COLOR PALETTE
// ============================================================
const COLORS = {
  navy: "1A2744",
  darkNavy: "0F1A2E",
  white: "FFFFFF",
  offWhite: "F5F6FA",
  lightGray: "E8EBF0",
  medGray: "8E99A9",
  darkGray: "4A5568",
  red: "C0392B",
  lightRed: "FADBD8",
  blue: "2980B9",
  lightBlue: "D6EAF8",
  green: "27AE60",
  lightGreen: "D5F5E3",
  yellow: "F39C12",
  lightYellow: "FEF9E7",
  orange: "E67E22",
};

// ============================================================
// TYPOGRAPHY
// ============================================================
const FONTS = {
  title: "Arial Black",
  header: "Arial",
  body: "Meiryo",
  mono: "Consolas",
};

// ============================================================
// PDF EXTRACTION (ported from extract_proposal.py)
// ============================================================

/**
 * Extract full text from a PDF file using pdf-parse.
 * @param {string} pdfPath - Path to PDF file
 * @returns {Promise<string>} Extracted text
 */
async function extractText(pdfPath) {
  const dataBuffer = fs.readFileSync(pdfPath);
  const data = await pdfParse(dataBuffer);
  return data.text || "";
}

/**
 * Extract key event information from combined text.
 * Port of Python extract_event_info().
 */
function extractEventInfo(text) {
  const info = {};

  // Event name
  const namePatterns = [
    /(?:名\s*称|イベント名)\s*[：:]\s*(.+)/,
    /((?:The\s+)?KENDRIX\s+\w+)/,
    /(The\s+\w+\s+EXPERIENCE)/,
  ];
  for (const pat of namePatterns) {
    const m = text.match(pat);
    if (m) {
      let name = m[1].trim().replace(/\n/g, " ");
      // Remove duplicate consecutive words (PDF extraction artifact)
      const words = name.split(/\s+/);
      const cleaned = [];
      for (const w of words) {
        if (cleaned.length === 0 || w !== cleaned[cleaned.length - 1]) {
          cleaned.push(w);
        }
      }
      info.event_name = cleaned.join(" ");
      break;
    }
  }

  // Date
  const datePatterns = [
    /(?:開催日|日\s*程)\s*[：:]\s*(.+?)(?:\n|$)/,
    /(\d{4}年\d{1,2}月\d{1,2}日[（(][^)）]+[)）])/,
  ];
  for (const pat of datePatterns) {
    const m = text.match(pat);
    if (m) { info.date = m[1].trim(); break; }
  }

  // Venue
  const venuePatterns = [
    /(?:開催場所|場\s*所)\s*[：:]\s*(.+?)(?:\n|$)/,
    /会場\s+(\S+\s*[（(][^)）]+[)）])/,
    /(〒\d{3}-\d{4}\s*東京都.+?)(?:\n|$)/,
  ];
  for (const pat of venuePatterns) {
    const m = text.match(pat);
    if (m) {
      const venueText = m[1].trim();
      if (/\d+\/\d+/.test(venueText)) continue; // skip past-event refs
      info.venue = venueText;
      break;
    }
  }

  // Capacity
  const capPatterns = [
    /(?:参加者数|集客見込み)\s*[：:]\s*(.+?)(?:\n|$)/,
    /(\d+[~～]\d+名)/,
  ];
  for (const pat of capPatterns) {
    const m = text.match(pat);
    if (m) { info.capacity = m[1].trim(); break; }
  }

  // Organizer
  const orgPatterns = [
    /(?:主\s*催)\s*[：:]\s*(.+?)(?:\n|$)/,
    /(一般社団法人\s*.+?)(?:\n|$)/,
  ];
  for (const pat of orgPatterns) {
    const m = text.match(pat);
    if (m) { info.organizer = m[1].trim(); break; }
  }

  // Format
  const fmtPatterns = [
    /(?:開催方式)\s*[：:]\s*(.+?)(?:\n|$)/,
  ];
  for (const pat of fmtPatterns) {
    const m = text.match(pat);
    if (m) { info.format = m[1].trim(); break; }
  }

  return info;
}

/**
 * Extract performer names and descriptions.
 * Port of Python extract_performers().
 */
function extractPerformers(text) {
  const performers = [];
  const pat = /([^\n]+?)(?:さん|様)\n([^\n]*(?:作[編詞]曲|シンガー|バンド|プロデューサー|DJ|トラックメイカー)[^\n]*)/g;
  let m;
  while ((m = pat.exec(text)) !== null) {
    performers.push({
      name: m[1].trim() + "さん",
      description: m[2].trim(),
    });
  }
  return performers;
}

/**
 * Extract venue space information.
 * Port of Python extract_venue_spaces().
 */
function extractVenueSpaces(text) {
  const spaces = [];
  const patterns = [
    /(?:SPACE\s*[A-Z]|Space\s*[A-Z])\s*[（(]([^)）]+)[)）]/g,
    /(STUDIO|CAFE|カフェ|スタジオ)\s*[会場]/g,
  ];
  for (const pat of patterns) {
    let m;
    while ((m = pat.exec(text)) !== null) {
      const name = m[0].trim();
      if (!spaces.some(s => s.name === name)) {
        spaces.push({ name });
      }
    }
  }
  // Always include at least one default space
  if (spaces.length === 0) {
    spaces.push({ name: "メイン会場" });
  }
  return spaces;
}

// ============================================================
// SLIDE BUILDER INFRASTRUCTURE
// ============================================================

/**
 * Add page number to a slide using LAYOUT coordinates.
 */
function addPageNumber(slide, num) {
  slide.addText(`${num}`, {
    x: LAYOUT.pageNum.x, y: LAYOUT.pageNum.y,
    w: LAYOUT.pageNum.w, h: LAYOUT.pageNum.h,
    fontSize: 9, color: COLORS.medGray,
    fontFace: FONTS.header, align: "right",
  });
}

/**
 * Add a title bar to a slide using LAYOUT coordinates.
 */
function addTitleBar(pres, slide, title, headerColor) {
  const bgColor = headerColor || COLORS.navy;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: LAYOUT.header.x, y: LAYOUT.header.y,
    w: LAYOUT.header.w, h: LAYOUT.header.h,
    fill: { color: bgColor },
  });
  slide.addText(title, {
    x: LAYOUT.header.textX, y: LAYOUT.header.textY,
    w: LAYOUT.header.textW, h: LAYOUT.header.textH,
    fontSize: 22, fontFace: FONTS.body, color: COLORS.white,
    bold: true, align: "left", valign: "middle", margin: 0,
  });
}

/**
 * Build a standard slide with title bar and page number.
 * Returns { slide, content, footer } coordinate areas.
 */
function buildSlide(pres, title, page, opts = {}) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.white };
  addTitleBar(pres, slide, title, opts.headerColor);
  addPageNumber(slide, page);
  return {
    slide,
    content: { ...LAYOUT.content },
    footer: { ...LAYOUT.footer },
  };
}

/**
 * Build a two-column slide with title bar and page number.
 * Returns { slide, left, right, footer }.
 */
function buildTwoColSlide(pres, title, page, opts = {}) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.white };
  addTitleBar(pres, slide, title, opts.headerColor);
  addPageNumber(slide, page);
  return {
    slide,
    left: {
      x: LAYOUT.columns.left.x,
      y: LAYOUT.content.y,
      w: LAYOUT.columns.left.w,
      h: LAYOUT.content.h,
    },
    right: {
      x: LAYOUT.columns.right.x,
      y: LAYOUT.content.y,
      w: LAYOUT.columns.right.w,
      h: LAYOUT.content.h,
    },
    footer: { ...LAYOUT.footer },
  };
}

/**
 * Build a table slide with title bar, styled table, and page number.
 * Returns { slide, footer }.
 */
function buildTableSlide(pres, title, page, headers, rows, opts = {}) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.white };
  addTitleBar(pres, slide, title, opts.headerColor);
  addPageNumber(slide, page);
  addStyledTable(slide, headers, rows, {
    x: LAYOUT.table.x,
    y: LAYOUT.table.y,
    w: LAYOUT.table.w,
    ...opts,
  });
  return {
    slide,
    footer: { ...LAYOUT.footer },
  };
}

/**
 * Build a section divider slide (full-color background).
 */
function buildSectionDivider(pres, title, page) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.navy };
  slide.addText(title, {
    x: 0.8, y: 1.8, w: 8.4, h: 2.0,
    fontSize: 36, fontFace: FONTS.body, color: COLORS.white,
    bold: true, align: "left", valign: "middle",
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 3.9, w: 2.0, h: 0.06,
    fill: { color: COLORS.blue },
  });
  addPageNumber(slide, page);
  return { slide };
}

// ============================================================
// SHARED HELPERS
// ============================================================

/**
 * Add a styled table with navy headers and alternating row colors.
 */
function addStyledTable(slide, headers, rows, options = {}) {
  const tableData = [];

  // Header row
  tableData.push(headers.map(h => ({
    text: h,
    options: {
      bold: true, color: COLORS.white, fontSize: 11,
      fill: { color: COLORS.navy }, fontFace: FONTS.body,
      align: "center", valign: "middle",
    },
  })));

  // Data rows with alternating colors
  rows.forEach((row, idx) => {
    const fillColor = idx % 2 === 0 ? COLORS.white : COLORS.offWhite;
    tableData.push(row.map(cell => ({
      text: String(cell),
      options: {
        fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
        fill: { color: fillColor }, valign: "middle",
      },
    })));
  });

  slide.addTable(tableData, {
    x: options.x || LAYOUT.table.x,
    y: options.y || LAYOUT.table.y,
    w: options.w || LAYOUT.table.w,
    border: { pt: 0.5, color: COLORS.lightGray },
    colW: options.colW || undefined,
    autoPage: true,
    autoPageRepeatHeader: true,
  });
}

/**
 * Add a legend row of colored squares with labels.
 */
function addLegend(slide, items, y) {
  const startX = LAYOUT.content.x + 0.3;
  const spacing = 2.2;
  items.forEach((item, idx) => {
    const lx = startX + idx * spacing;
    slide.addShape("rect", {
      x: lx, y, w: 0.25, h: 0.25,
      fill: { color: item.color },
    });
    slide.addText(item.label, {
      x: lx + 0.35, y, w: 1.5, h: 0.25,
      fontSize: 9, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "middle", margin: 0,
    });
  });
}

/**
 * Add a vertical flow of rounded-rect steps with arrows.
 */
function addFlowSteps(pres, slide, steps, startY, opts = {}) {
  const stepH = opts.stepH || 0.5;
  const gap = opts.gap || 0.15;
  const x = opts.x || 1.5;
  const w = opts.w || 7.0;

  steps.forEach((step, idx) => {
    const yPos = startY + idx * (stepH + gap);
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x, y: yPos, w, h: stepH,
      fill: { color: step.bg }, rectRadius: 0.05,
    });
    slide.addText(step.text, {
      x, y: yPos, w, h: stepH,
      fontSize: 12, fontFace: FONTS.body, color: step.fg,
      bold: true, align: "center", valign: "middle",
    });
    if (idx < steps.length - 1) {
      slide.addText("\u25BC", {
        x: x + w / 2 - 0.5, y: yPos + stepH - 0.02, w: 1.0, h: gap + 0.04,
        fontSize: 10, color: COLORS.red, align: "center", valign: "middle",
      });
    }
  });
}

/**
 * Add a dashed placeholder rectangle with centered text.
 */
function addPlaceholder(pres, slide, area, text) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x: area.x, y: area.y, w: area.w, h: area.h,
    fill: { color: COLORS.offWhite },
    line: { color: COLORS.lightGray, width: 1, dashType: "dash" },
  });
  slide.addText(text, {
    x: area.x, y: area.y + area.h / 2 - 0.25,
    w: area.w, h: 0.5,
    fontSize: 12, fontFace: FONTS.body, color: COLORS.medGray,
    align: "center", valign: "middle",
  });
}

// ============================================================
// SECTION BUILDERS (all 18 sections from manual_structure.md)
// ============================================================

/** Section 1: Cover slide */
function buildCover(pres, info) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.darkNavy };

  slide.addText("\u904b\u55b6\u30de\u30cb\u30e5\u30a2\u30eb", {
    x: 0.8, y: 1.0, w: 8.4, h: 1.0,
    fontSize: 40, fontFace: FONTS.body, color: COLORS.white,
    bold: true, align: "center", valign: "middle",
  });

  slide.addText("\u517c \u4f1a\u5834\u5165\u308a\u30fb\u642c\u5165\u30fb\u99d0\u8eca\u5834\u30fb\u63a7\u5ba4\u7b49\u306e\u3054\u6848\u5185", {
    x: 0.8, y: 2.1, w: 8.4, h: 0.5,
    fontSize: 14, fontFace: FONTS.body, color: COLORS.medGray,
    align: "center",
  });

  slide.addText(info.event_name || "\u3010\u30a4\u30d9\u30f3\u30c8\u540d\u3011", {
    x: 0.8, y: 2.9, w: 8.4, h: 0.7,
    fontSize: 24, fontFace: FONTS.body, color: COLORS.blue,
    bold: true, align: "center",
  });

  // Version badge
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 3.5, y: 3.8, w: 3.0, h: 0.5,
    fill: { color: COLORS.navy }, rectRadius: 0.05,
  });
  slide.addText("\u300a\u7b2c 1 \u7a3f\u300b", {
    x: 3.5, y: 3.8, w: 3.0, h: 0.5,
    fontSize: 14, fontFace: FONTS.body, color: COLORS.white,
    align: "center", valign: "middle",
  });

  // Name field
  slide.addText([
    { text: "\u540d\u524d", options: { fontSize: 12, bold: true } },
    { text: "\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f\uff3f", options: { fontSize: 12 } },
  ], {
    x: 3.0, y: 4.6, w: 4.0, h: 0.4,
    fontFace: FONTS.body, color: COLORS.white, align: "center",
  });

  slide.addText("\u7d42\u4e86\u5f8c\u8fd4\u5374\u4e0b\u3055\u3044", {
    x: 3.0, y: 5.0, w: 4.0, h: 0.3,
    fontSize: 10, fontFace: FONTS.body, color: COLORS.medGray,
    align: "center",
  });

  return 1; // slides produced
}

/** Section 2: Table of Contents */
function buildTOC(pres, tocItems) {
  const { slide } = buildSlide(pres, "\u76ee\u6b21", 2);

  tocItems.forEach((item, idx) => {
    const yPos = LAYOUT.content.y + 0.1 + idx * 0.28;
    slide.addText(`\u25a0 ${item[0]}`, {
      x: 1.0, y: yPos, w: 6.5, h: 0.26,
      fontSize: 11, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "middle", margin: 0,
    });
    slide.addText(item[1], {
      x: 7.5, y: yPos, w: 1.5, h: 0.26,
      fontSize: 11, fontFace: FONTS.body, color: COLORS.medGray,
      align: "right", valign: "middle", margin: 0,
    });
  });

  return 1;
}

/** Section 3: Event Overview (開催概要) */
function buildOverview(pres, info, page) {
  const { slide, content } = buildSlide(pres, "\u958b\u50ac\u6982\u8981", page);

  const items = [
    ["\u540d \u79f0", info.event_name || "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u4e3b \u50ac", info.organizer || "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u65e5 \u7a0b", info.date || "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u958b\u50ac\u5834\u6240", info.venue || "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u53c2\u52a0\u8005\u6570", info.capacity || "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u53c2\u52a0\u8cbb", "\u7121\u6599 \u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u5fdc\u52df\u65b9\u6cd5", "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u914d \u4fe1", "YouTube\u914d\u4fe1 \u3010\u8981\u78ba\u8a8d\u3011"],
  ];

  items.forEach((item, idx) => {
    const yPos = content.y + 0.1 + idx * 0.5;
    slide.addText(item[0], {
      x: content.x + 0.3, y: yPos, w: 1.8, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", valign: "top", margin: 0,
    });
    slide.addText("\uff1a", {
      x: content.x + 2.1, y: yPos, w: 0.3, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
      align: "center", valign: "top", margin: 0,
    });
    slide.addText(item[1], {
      x: content.x + 2.4, y: yPos, w: 6.3, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "top", margin: 0,
    });
  });

  return 1;
}

/** Section 4: Venue Location (会場所在地・外観) */
function buildVenueLocation(pres, info, page) {
  const { slide, left, right, footer } = buildTwoColSlide(pres, "\u4f1a\u5834\u6240\u5728\u5730\u30fb\u5916\u89b3", page);

  // Left: photo/map placeholder
  addPlaceholder(pres, slide,
    { x: left.x, y: left.y, w: left.w, h: 3.0 },
    "\u3010\u4f1a\u5834\u5916\u89b3\u5199\u771f\u30fb\u5730\u56f3\u3092\u633f\u5165\u3011"
  );

  // Right: venue info
  slide.addText("\u4f1a\u5834\u60c5\u5831", {
    x: right.x, y: right.y, w: right.w, h: 0.35,
    fontSize: 14, fontFace: FONTS.body, color: COLORS.navy,
    bold: true, align: "left", margin: 0,
  });

  const venueDetails = [
    `\u4f1a\u5834\u540d\uff1a${info.venue || "\u3010\u8981\u78ba\u8a8d\u3011"}`,
    `\u4f4f \u6240\uff1a\u3010\u8981\u78ba\u8a8d\u3011`,
    `TEL\uff1a\u3010\u8981\u78ba\u8a8d\u3011`,
    `\u30a2\u30af\u30bb\u30b9\uff1a\u3010\u8981\u78ba\u8a8d\u3011`,
  ];
  venueDetails.forEach((line, idx) => {
    slide.addText(line, {
      x: right.x, y: right.y + 0.5 + idx * 0.4, w: right.w, h: 0.35,
      fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "middle", margin: 0,
    });
  });

  // Footer warning
  slide.addText(
    "\u203b\u516c\u9053\u3067\u306e\u30b9\u30bf\u30c3\u30d5\u30fb\u30aa\u30fc\u30c7\u30a3\u30a8\u30f3\u30b9\u306e\u6eef\u7559\u306fNG\uff08\u8fd1\u96a3\u4f4f\u6c11\u3078\u306e\u914d\u616e\uff09",
    {
      x: footer.x, y: footer.y, w: footer.w, h: footer.h,
      fontSize: 10, fontFace: FONTS.body, color: COLORS.red,
      align: "left", valign: "middle",
    }
  );

  return 1;
}

/** Section 5: Organization Chart (実施運営組織図) */
function buildOrgChart(pres, info, page) {
  const { slide, content, footer } = buildSlide(pres, "\u5b9f\u65bd\u904b\u55b6\u7d44\u7e54\u56f3", page);

  const boxW = 3.0;
  const boxH = 0.45;
  const centerX = (SLIDE.w - boxW) / 2;

  // Top box: organizer
  slide.addShape(pres.shapes.RECTANGLE, {
    x: centerX, y: content.y + 0.05, w: boxW, h: boxH,
    fill: { color: COLORS.navy },
  });
  slide.addText("\u4e3b\u50ac\n" + (info.organizer || "\u3010\u8981\u78ba\u8a8d\u3011"), {
    x: centerX, y: content.y + 0.05, w: boxW, h: boxH,
    fontSize: 9, fontFace: FONTS.body, color: COLORS.white,
    bold: true, align: "center", valign: "middle",
  });

  // Vertical line from top box
  const lineX = SLIDE.w / 2;
  slide.addShape(pres.shapes.LINE, {
    x: lineX, y: content.y + 0.05 + boxH, w: 0, h: 0.35,
    line: { color: COLORS.navy, width: 1 },
  });

  // Second level boxes
  const level2Y = content.y + 0.85;
  const subBoxes = [
    { label: "\u7d71\u62ec\u8cac\u4efb\u8005\n\u3010\u8981\u78ba\u8a8d\u3011", x: content.x },
    { label: "\u904b\u55b6\u7d71\u62ec\n\u3010\u8981\u78ba\u8a8d\u3011", x: centerX },
    { label: "\u4f1a\u5834\n\u3010\u8981\u78ba\u8a8d\u3011", x: content.x + content.w - boxW },
  ];

  // Horizontal connector line
  slide.addShape(pres.shapes.LINE, {
    x: subBoxes[0].x + boxW / 2, y: level2Y,
    w: subBoxes[2].x + boxW / 2 - (subBoxes[0].x + boxW / 2), h: 0,
    line: { color: COLORS.navy, width: 1 },
  });

  subBoxes.forEach(box => {
    // Vertical connector
    slide.addShape(pres.shapes.LINE, {
      x: box.x + boxW / 2, y: level2Y, w: 0, h: 0.1,
      line: { color: COLORS.navy, width: 1 },
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: box.x, y: level2Y + 0.1, w: boxW, h: boxH,
      fill: { color: COLORS.blue },
    });
    slide.addText(box.label, {
      x: box.x, y: level2Y + 0.1, w: boxW, h: boxH,
      fontSize: 8, fontFace: FONTS.body, color: COLORS.white,
      bold: true, align: "center", valign: "middle",
    });
  });

  // Third level under each second-level box
  const level3Y = level2Y + 0.1 + boxH + 0.35;
  const level3Boxes = [
    { label: "\u5168\u4f53\u30c7\u30a3\u30ec\u30af\u30bf\u30fc\n\u3010\u8981\u78ba\u8a8d\u3011", x: content.x },
    { label: "\u53d7\u4ed8\u30fb\u8a98\u5c0e\u62c5\u5f53\n\u3010\u8981\u78ba\u8a8d\u3011", x: centerX },
    { label: "\u6620\u50cf\u30fb\u97f3\u97ff\n\u3010\u8981\u78ba\u8a8d\u3011", x: content.x + content.w - boxW },
  ];

  level3Boxes.forEach((box, idx) => {
    const parentX = subBoxes[idx].x + boxW / 2;
    slide.addShape(pres.shapes.LINE, {
      x: parentX, y: level2Y + 0.1 + boxH, w: 0, h: 0.35,
      line: { color: COLORS.medGray, width: 1 },
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: box.x, y: level3Y, w: boxW, h: boxH,
      fill: { color: COLORS.lightBlue },
    });
    slide.addText(box.label, {
      x: box.x, y: level3Y, w: boxW, h: boxH,
      fontSize: 8, fontFace: FONTS.body, color: COLORS.darkGray,
      bold: true, align: "center", valign: "middle",
    });
  });

  slide.addText("\u3010\u7d44\u7e54\u56f3\u306e\u8a73\u7d30\u306f\u8981\u78ba\u8a8d\u30fb\u66f4\u65b0\u3057\u3066\u304f\u3060\u3055\u3044\u3011", {
    x: footer.x, y: footer.y, w: footer.w, h: footer.h,
    fontSize: 10, fontFace: FONTS.body, color: COLORS.red,
    align: "center",
  });

  return 1;
}

/** Section 6: Transceiver Allocation (シーバー割り振り表) */
function buildTransceiver(pres, page) {
  const { slide, footer } = buildTableSlide(pres, "\u30b7\u30fc\u30d0\u30fc\u5272\u308a\u632f\u308a\u8868", page,
    ["\u6240\u6301\u8005\u540d", "\u30c8\u30e9\u30f3\u30b7\u30fc\u30d0\u30fc\n\uff08\u5168\u4f53\u7528\uff09", "\u30af\u30ea\u30a2\u30ab\u30e0\n\uff08\u9032\u884c\u7528\uff09"],
    [
      ["\u3010\u8981\u78ba\u8a8d\u3011", "\u25cf", ""],
      ["\u3010\u8981\u78ba\u8a8d\u3011", "\u25cf", "\u25cf"],
      ["\u3010\u8981\u78ba\u8a8d\u3011", "\u25cf", ""],
      ["\u3010\u8981\u78ba\u8a8d\u3011", "", "\u25cf"],
      ["\u5408\u8a08", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"],
    ],
    { colW: [4.0, 2.5, 2.5] }
  );

  slide.addText("\u25a0\u30bb\u30c3\u30c6\u30a3\u30f3\u30b0\u30fb\u914d\u5e03\u62c5\u5f53\uff1a\u3010\u8981\u78ba\u8a8d\u3011\n\u25a0\u5145\u96fb\u5668\u8a2d\u7f6e\u5834\u6240\uff1a\u3010\u8981\u78ba\u8a8d\u3011", {
    x: footer.x, y: footer.y - 0.3, w: footer.w, h: 0.6,
    fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
  });

  return 1;
}

/** Section 7: Reception Layout (受付レイアウト) */
function buildReceptionLayout(pres, page) {
  const { slide, left, right, footer } = buildTwoColSlide(pres, "\u53d7\u4ed8\u30ec\u30a4\u30a2\u30a6\u30c8", page);

  // Left: layout placeholder
  addPlaceholder(pres, slide,
    { x: left.x, y: left.y, w: left.w, h: 3.0 },
    "\u3010\u53d7\u4ed8\u30ec\u30a4\u30a2\u30a6\u30c8\u56f3\u3011"
  );

  // Right: reception procedure
  slide.addText("\u3010\u53d7\u4ed8\u5bfe\u5fdc\u30d5\u30ed\u30fc\u3011", {
    x: right.x, y: right.y, w: right.w, h: 0.3,
    fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
    bold: true, align: "left", margin: 0,
  });

  const steps = [
    "\u2460\u6765\u5834\u8005\u306eID\u30fb\u62db\u5f85\u30e1\u30fc\u30eb\u78ba\u8a8d",
    "\u2461\u53c2\u52a0\u8005\u30ea\u30b9\u30c8\u304b\u3089\u6c0f\u540d\u78ba\u8a8d",
    "\u2462\u30cd\u30fc\u30e0\u30ab\u30fc\u30c9\u3092\u6e21\u3059",
    "\u2463\u30af\u30ed\u30fc\u30af\u4f7f\u7528\u78ba\u8a8d",
    "\u2464\u8377\u7269\u9810\u304b\u308a\u2192\u756a\u53f7\u672d\u6e21\u3057",
    "\u2465\u4f1a\u5834\u3078\u3054\u6848\u5185",
  ];
  steps.forEach((step, idx) => {
    slide.addText(step, {
      x: right.x, y: right.y + 0.4 + idx * 0.35, w: right.w, h: 0.3,
      fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "middle", margin: 0,
    });
  });

  slide.addText(
    "\uff0a\u6f14\u8005\u306e\u65b9\u304c\u3044\u3089\u3063\u3057\u3083\u3063\u305f\u5834\u5408\u306f\u30b7\u30fc\u30d0\u30fc\u767a\u5831\u3057\u6f14\u8005\u62c5\u5f53\u306b\u5f15\u304d\u6e21\u3057",
    {
      x: footer.x, y: footer.y, w: footer.w, h: footer.h,
      fontSize: 9, fontFace: FONTS.body, color: COLORS.red,
      align: "left",
    }
  );

  return 1;
}

/** Section 8: Venue Layouts (各会場レイアウト) - one slide per space */
function buildVenueLayouts(pres, spaces, startPage) {
  let count = 0;
  spaces.forEach((space, idx) => {
    const page = startPage + idx;
    const { slide, content } = buildSlide(pres, `\u4f1a\u5834\u30ec\u30a4\u30a2\u30a6\u30c8\uff08${space.name}\uff09`, page);

    // Floor plan placeholder
    addPlaceholder(pres, slide,
      { x: content.x, y: content.y, w: content.w, h: 3.5 },
      "\u3010\u30d5\u30ed\u30a2\u56f3\u3092\u633f\u5165 - \u5ea7\u5e2d\u914d\u7f6e\u30fb\u30b9\u30c6\u30fc\u30b8\u30fb\u6a5f\u6750\u4f4d\u7f6e\u3092\u542b\u3080\u3011"
    );

    // Legend
    addLegend(slide, [
      { color: COLORS.red, label: "\u30b9\u30c6\u30fc\u30b8" },
      { color: COLORS.blue, label: "\u5ea7\u5e2d\u30a8\u30ea\u30a2" },
      { color: COLORS.green, label: "\u30b9\u30bf\u30c3\u30d5\u914d\u7f6e" },
      { color: COLORS.yellow, label: "\u6a5f\u6750" },
    ], LAYOUT.footer.y);

    count++;
  });
  return count;
}

/** Section 9: Performer Handling (演者対応) */
function buildPerformerHandling(pres, performers, page) {
  const { slide, content, footer } = buildSlide(pres, "\u6f14\u8005\u5bfe\u5fdc", page);

  // Arrival flow
  slide.addText("\u3010\u5230\u7740\u6642\u306e\u6d41\u308c\u3011", {
    x: content.x, y: content.y, w: content.w, h: 0.3,
    fontSize: 14, fontFace: FONTS.body, color: COLORS.navy,
    bold: true, align: "left", margin: 0,
  });

  const flowText = [
    "\u2460 \u53d7\u4ed8\u5230\u7740 \u2192 \u30b7\u30fc\u30d0\u30fc\u767a\u5831\u300c\u25cb\u25cb\u69d8\u3054\u5230\u7740\u300d",
    "\u2461 \u6f14\u8005\u62c5\u5f53\u304c\u53d7\u4ed8\u3067\u304a\u8fce\u3048",
    "\u2462 \u63a7\u5ba4\u3078\u3054\u6848\u5185",
    "\u2463 \u30aa\u30ea\u30a8\u30f3\u30c6\u30fc\u30b7\u30e7\u30f3\uff08\u672c\u756a\u6642\u9593\u30fb\u5f85\u6a5f\u6642\u9593\u30fb\u52d5\u7dda\u30fb\u8377\u7269\u7ba1\u7406\uff09",
    "\u2464 \u30ea\u30cf\u30fc\u30b5\u30eb\u6642\u9593\u306b\u30b9\u30c6\u30fc\u30b8\u3078\u30a8\u30b9\u30b3\u30fc\u30c8",
    "\u2465 \u672c\u756a\u5f8c\u3001\u63a7\u5ba4\u3078\u304a\u623b\u308a\u30fb\u304a\u898b\u9001\u308a",
  ];
  flowText.forEach((line, idx) => {
    slide.addText(line, {
      x: content.x + 0.3, y: content.y + 0.4 + idx * 0.32, w: content.w - 0.3, h: 0.3,
      fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "middle", margin: 0,
    });
  });

  // Performer list
  if (performers.length > 0) {
    slide.addText("\u3010\u51fa\u6f14\u8005\u4e00\u89a7\u3011", {
      x: content.x, y: content.y + 2.5, w: content.w, h: 0.3,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", margin: 0,
    });
    performers.forEach((p, idx) => {
      if (idx < 5) { // limit to prevent overflow
        slide.addText(`- ${p.name}\uff08${p.description}\uff09`, {
          x: content.x + 0.3, y: content.y + 2.9 + idx * 0.25, w: content.w - 0.3, h: 0.25,
          fontSize: 9, fontFace: FONTS.body, color: COLORS.darkGray,
          align: "left", valign: "middle", margin: 0,
        });
      }
    });
  }

  slide.addText("\u6f14\u8005\u62c5\u5f53\u9023\u7d61\u5148\uff1a\u3010\u8981\u78ba\u8a8d\u3011", {
    x: footer.x, y: footer.y, w: footer.w, h: footer.h,
    fontSize: 10, fontFace: FONTS.body, color: COLORS.red,
    align: "left",
  });

  return 1;
}

/** Section 10: Technical Info (レイアウト・演者回線情報) */
function buildTechInfo(pres, page) {
  const { slide, content, footer } = buildSlide(pres, "\u30ec\u30a4\u30a2\u30a6\u30c8\u30fb\u6f14\u8005\u56de\u7dda\u60c5\u5831", page);

  // Stage layout placeholder
  addPlaceholder(pres, slide,
    { x: content.x, y: content.y, w: content.w, h: 2.0 },
    "\u3010\u30b9\u30c6\u30fc\u30b8\u30ec\u30a4\u30a2\u30a6\u30c8\u56f3\u3092\u633f\u5165\u3011"
  );

  // Technical details table
  const techY = content.y + 2.2;
  addStyledTable(slide,
    ["\u9805\u76ee", "\u5185\u5bb9", "\u5099\u8003"],
    [
      ["\u30de\u30a4\u30af", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
      ["\u30e2\u30cb\u30bf\u30fc", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
      ["\u6620\u50cf\u51fa\u529b", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
      ["\u7279\u6b8a\u6a5f\u6750", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
    ],
    { x: content.x, y: techY, w: content.w, colW: [2.0, 4.5, 2.5] }
  );

  return 1;
}

/** Section 11: Staff Placement (スタッフ配置図) — 2 slides */
function buildStaffPlacement(pres, startPage) {
  // Slide 1: Overall placement map
  {
    const { slide, content, footer } = buildSlide(pres, "\u30b9\u30bf\u30c3\u30d5\u914d\u7f6e\u56f3\uff08\u5168\u4f53\uff09", startPage);

    addPlaceholder(pres, slide,
      { x: content.x, y: content.y, w: content.w, h: 2.5 },
      "\u3010\u30b9\u30bf\u30c3\u30d5\u914d\u7f6e\u30de\u30c3\u30d7\u3092\u633f\u5165\u3011"
    );

    // Staff scripts
    slide.addText("\u3010\u30b9\u30bf\u30c3\u30d5\u58f0\u304b\u3051\u4f8b\u3011", {
      x: content.x, y: content.y + 2.7, w: content.w, h: 0.3,
      fontSize: 11, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", margin: 0,
    });

    const scripts = [
      "\u53d7\u4ed8\uff1a\u300c\u25cb\u25cb\u30a8\u30af\u30b9\u30d4\u30ea\u30a8\u30f3\u30b9\u306e\u53d7\u4ed8\u306f\u3053\u3061\u3089\u3067\u3054\u3056\u3044\u307e\u3059\u300d",
      "\u4ea4\u901a\u6574\u7406\uff1a\u300c\u516c\u9053\u306b\u7559\u307e\u308b\u3053\u3068\u306f\u3067\u304d\u307e\u305b\u3093\u306e\u3067...\u300d",
      "\u516c\u6f14\u4e2d\uff1a\u300c\u305f\u3060\u3044\u307e\u968e\u6bb5\u304c\u5927\u5909\u6df7\u307f\u5408\u3063\u3066\u304a\u308a\u307e\u3059\u306e\u3067...\u300d",
    ];
    scripts.forEach((s, idx) => {
      slide.addText(s, {
        x: content.x + 0.3, y: content.y + 3.05 + idx * 0.28, w: content.w - 0.3, h: 0.26,
        fontSize: 9, fontFace: FONTS.body, color: COLORS.darkGray,
        align: "left", valign: "middle", margin: 0,
      });
    });
  }

  // Slide 2: Area-specific placement
  {
    const { slide, content } = buildSlide(pres, "\u30b9\u30bf\u30c3\u30d5\u914d\u7f6e\u56f3\uff08\u30a8\u30ea\u30a2\u5225\uff09", startPage + 1);

    addStyledTable(slide,
      ["\u30a8\u30ea\u30a2", "\u62c5\u5f53\u8005", "\u4e3b\u306a\u696d\u52d9", "\u6ce8\u610f\u4e8b\u9805"],
      [
        ["\u53d7\u4ed8", "\u3010\u8981\u78ba\u8a8d\u3011", "ID\u78ba\u8a8d\u30fb\u30cd\u30fc\u30e0\u30ab\u30fc\u30c9\u914d\u5e03", "\u6f14\u8005\u5230\u7740\u6642\u306f\u30b7\u30fc\u30d0\u30fc\u767a\u5831"],
        ["\u30e1\u30a4\u30f3\u4f1a\u5834", "\u3010\u8981\u78ba\u8a8d\u3011", "\u5ba2\u5e2d\u8a98\u5c0e\u30fb\u5b89\u5168\u7ba1\u7406", "\u5b9a\u54e1\u7ba1\u7406"],
        ["\u30ab\u30d5\u30a7\u30a8\u30ea\u30a2", "\u3010\u8981\u78ba\u8a8d\u3011", "\u98f2\u98df\u63d0\u4f9b\u30fb\u30d6\u30fc\u30b9\u904b\u55b6", "\u98df\u54c1\u885b\u751f\u6ce8\u610f"],
        ["\u30d0\u30c3\u30af\u30b9\u30c6\u30fc\u30b8", "\u3010\u8981\u78ba\u8a8d\u3011", "\u6f14\u8005\u5bfe\u5fdc\u30fb\u63a7\u5ba4\u7ba1\u7406", "\u95a2\u4fc2\u8005\u4ee5\u5916\u7acb\u5165\u7981\u6b62"],
      ],
      { x: content.x, y: content.y, w: content.w, colW: [1.5, 2.0, 3.0, 2.5] }
    );
  }

  return 2;
}

/** Section 12: Full Schedule (全体スケジュール) */
function buildSchedule(pres, page) {
  const { slide, content } = buildSlide(pres, "\u5168\u4f53\u30b9\u30b1\u30b8\u30e5\u30fc\u30eb", page);

  addStyledTable(slide,
    ["\u6642\u9593", "\u30e1\u30a4\u30f3\u4f1a\u5834", "\u30ab\u30d5\u30a7\u30a8\u30ea\u30a2", "\u5099\u8003"],
    [
      ["09:00", "\u642c\u5165\u958b\u59cb", "\u642c\u5165\u958b\u59cb", ""],
      ["10:00", "\u30bb\u30c3\u30c6\u30a3\u30f3\u30b0", "\u30bb\u30c3\u30c6\u30a3\u30f3\u30b0", ""],
      ["12:00", "\u30ea\u30cf\u30fc\u30b5\u30eb", "-", ""],
      ["13:00", "\u30b9\u30bf\u30c3\u30d5\u96c6\u5408", "\u30b9\u30bf\u30c3\u30d5\u96c6\u5408", "\u5168\u4f53\u30d6\u30ea\u30fc\u30d5\u30a3\u30f3\u30b0"],
      ["14:00", "\u958b\u5834", "\u958b\u5834", ""],
      ["14:30", "\u672c\u756a\u958b\u59cb \u3010\u8981\u78ba\u8a8d\u3011", "\u904b\u55b6\u958b\u59cb", ""],
      ["17:00", "\u7d42\u6f14 \u3010\u8981\u78ba\u8a8d\u3011", "\u7d42\u4e86", ""],
      ["17:30", "\u64a4\u53ce", "\u64a4\u53ce", ""],
      ["19:00", "\u5b8c\u5168\u64a4\u53ce", "\u5b8c\u5168\u64a4\u53ce", ""],
    ],
    { x: content.x, y: content.y, w: content.w, colW: [1.2, 3.0, 3.0, 1.8] }
  );

  return 1;
}

/** Section 13: Performer Movement Schedule (演者様の動き) */
function buildPerformerMovement(pres, performers, page) {
  const headers = ["\u6f14\u8005\u540d", "\u4f1a\u5834\u5165\u308a", "\u30ea\u30cf", "VIP\u5165\u308a", "\u672c\u756a"];

  const rows = performers.length > 0
    ? performers.map(p => [p.name, "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"])
    : [
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"],
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"],
      ];

  buildTableSlide(pres, "\u6f14\u8005\u69d8\u306e\u52d5\u304d", page, headers, rows, {
    colW: [2.5, 1.5, 1.5, 2.0, 1.5],
  });

  return 1;
}

/** Section 14: Emergency Flow (避難動線等/緊急対応フロー) — 2 slides */
function buildEmergency(pres, startPage) {
  // Slide 1: Emergency flow chart
  {
    const { slide, footer } = buildSlide(pres, "\u907f\u96e3\u52d5\u7dda\u7b49/\u7dca\u6025\u5bfe\u5fdc\u30d5\u30ed\u30fc", startPage, { headerColor: COLORS.red });

    const steps = [
      { text: "\u5730\u9707\u30fb\u707d\u5bb3\u7b49\u767a\u751f", bg: COLORS.red, fg: COLORS.white },
      { text: "\u904b\u55b6\u4e8b\u52d9\u5c40 \u2192 \u4e3b\u50ac\u8005\u5831\u544a", bg: COLORS.lightRed, fg: COLORS.darkGray },
      { text: "\u9928\u5185\u653e\u9001 / \u8b66\u5bdf\u30fb\u6d88\u9632\u3078\u9023\u7d61", bg: COLORS.lightRed, fg: COLORS.darkGray },
      { text: "\u50ac\u4e8b\u306e\u4e2d\u6b62\u7b49\u5224\u65ad", bg: COLORS.lightRed, fg: COLORS.darkGray },
      { text: "\u907f\u96e3\u8a98\u5c0e \u2192 \u5b89\u5168\u78ba\u4fdd", bg: COLORS.red, fg: COLORS.white },
    ];

    addFlowSteps(pres, slide, steps, LAYOUT.content.y);

    slide.addText([
      { text: "\u27a4 ", options: { bold: true } },
      { text: "\u4f1a\u5834\u30fb\u4e3b\u50ac\u7b49\u306b\u76f8\u4e92\u306b\u9023\u643a\u3092\u5b9f\u65bd\u3057\u3001\u901f\u3084\u304b\u306b\u5224\u65ad\u3092\u884c\u3044\u306a\u304c\u3089\u3001\u53c2\u52a0\u8005\u30fb\u4e3b\u50ac\u8005\u542b\u3081\u3001\u5168\u3066\u306e\u4eba\u54e1\u306e\u5b89\u5168\u78ba\u4fdd\u3092\u6700\u512a\u5148\u306b\u5bfe\u5fdc\u3059\u308b", options: {} },
    ], {
      x: footer.x, y: footer.y, w: footer.w, h: footer.h,
      fontSize: 9, fontFace: FONTS.body, color: COLORS.darkGray,
    });
  }

  // Slide 2: Emergency details (sub-sections)
  {
    const { slide, content } = buildSlide(pres, "\u7dca\u6025\u5bfe\u5fdc\u8a73\u7d30", startPage + 1, { headerColor: COLORS.red });

    const subsections = [
      {
        title: "\u25a0 \u50b7\u75c5\u5bfe\u5fdc",
        items: [
          "\u30fb\u6551\u8b77\u5ba4\u4f4d\u7f6e\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
          "\u30fb\u6700\u5bc4\u308a\u75c5\u9662\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
          "\u30fb\u6551\u6025\u8eca\u547c\u3073\u51fa\u3057\u306f\u904b\u55b6\u7d71\u62ec\u3078\u9023\u7d61",
        ],
      },
      {
        title: "\u25a0 \u907a\u5931\u7269\u30fb\u62fe\u5f97\u7269\u7b49\u306e\u53d6\u6271\u3044",
        items: [
          "\u30fb\u4fdd\u7ba1\u5834\u6240\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
          "\u30fb\u30a4\u30d9\u30f3\u30c8\u5f8c\u306f\u4f1a\u5834\u306b\u5f15\u304d\u6e21\u3057",
        ],
      },
      {
        title: "\u25a0 \u8ff7\u60d1\u884c\u70ba\u30fb\u4e0d\u5be9\u8005\u5bfe\u5fdc",
        items: [
          "\u30fb\u8907\u6570\u540d\u3067\u5bfe\u5fdc\u3001\u904b\u55b6\u7d71\u62ec\u3078\u901f\u5831",
          "\u30fb\u5371\u967a\u6027\u304c\u3042\u308b\u5834\u5408\u306f110\u756a\u901a\u5831",
        ],
      },
      {
        title: "\u25a0 \u611f\u67d3\u75c7\u5bfe\u5fdc",
        items: [
          "\u30fb\u30b9\u30bf\u30c3\u30d5\u306f\u5f53\u65e5\u691c\u6e29\u5b9f\u65bd",
          "\u30fb\u30a2\u30eb\u30b3\u30fc\u30eb\u6d88\u6bd2\u6db2\u8a2d\u7f6e\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
        ],
      },
    ];

    let yPos = content.y;
    subsections.forEach(sub => {
      slide.addText(sub.title, {
        x: content.x, y: yPos, w: content.w, h: 0.3,
        fontSize: 11, fontFace: FONTS.body, color: COLORS.navy,
        bold: true, align: "left", margin: 0,
      });
      yPos += 0.3;
      sub.items.forEach(item => {
        slide.addText(item, {
          x: content.x + 0.3, y: yPos, w: content.w - 0.3, h: 0.25,
          fontSize: 9, fontFace: FONTS.body, color: COLORS.darkGray,
          align: "left", valign: "middle", margin: 0,
        });
        yPos += 0.25;
      });
      yPos += 0.1;
    });
  }

  return 2;
}

/** Section 15: Loading/Unloading (搬入搬出情報) — 2 slides */
function buildLoading(pres, startPage) {
  // Slide 1: Map and routes
  {
    const { slide, left, right, footer } = buildTwoColSlide(pres, "\u642c\u5165\u642c\u51fa\u60c5\u5831", startPage);

    addPlaceholder(pres, slide,
      { x: left.x, y: left.y, w: left.w, h: 3.0 },
      "\u3010\u642c\u5165\u30eb\u30fc\u30c8\u5730\u56f3\u3092\u633f\u5165\u3011"
    );

    slide.addText("\u642c\u5165\u60c5\u5831", {
      x: right.x, y: right.y, w: right.w, h: 0.35,
      fontSize: 14, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", margin: 0,
    });

    const loadingInfo = [
      "\u642c\u5165\u53e3\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u642c\u5165\u53ef\u80fd\u6642\u9593\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u8eca\u4e21\u5236\u9650\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u8377\u4e0b\u308d\u3057\u5f8c\u306e\u99d0\u8eca\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u7d0d\u54c1\u5148\u4f4f\u6240\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
    ];
    loadingInfo.forEach((line, idx) => {
      slide.addText(line, {
        x: right.x, y: right.y + 0.5 + idx * 0.35, w: right.w, h: 0.3,
        fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
        align: "left", valign: "middle", margin: 0,
      });
    });
  }

  // Slide 2: Time windows table
  {
    buildTableSlide(pres, "\u642c\u5165\u642c\u51fa\u30b9\u30b1\u30b8\u30e5\u30fc\u30eb", startPage + 1,
      ["\u6642\u9593", "\u30a8\u30ea\u30a2", "\u5185\u5bb9", "\u8eca\u4e21"],
      [
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u30e1\u30a4\u30f3", "\u6a5f\u6750\u642c\u5165", "\u3010\u8981\u78ba\u8a8d\u3011"],
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u30ab\u30d5\u30a7", "\u98f2\u98df\u642c\u5165", "\u3010\u8981\u78ba\u8a8d\u3011"],
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u30e1\u30a4\u30f3", "\u6a5f\u6750\u642c\u51fa", "\u3010\u8981\u78ba\u8a8d\u3011"],
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u30ab\u30d5\u30a7", "\u98f2\u98df\u642c\u51fa", "\u3010\u8981\u78ba\u8a8d\u3011"],
      ],
      { colW: [2.0, 2.0, 3.0, 2.0] }
    );
  }

  return 2;
}

/** Section 16: Parking (駐車場) — 2 slides */
function buildParking(pres, startPage) {
  // Slide 1: Map and directions
  {
    const { slide, left, right } = buildTwoColSlide(pres, "\u99d0\u8eca\u5834", startPage);

    addPlaceholder(pres, slide,
      { x: left.x, y: left.y, w: left.w, h: 3.0 },
      "\u3010\u99d0\u8eca\u5834\u5730\u56f3\u30fb\u30eb\u30fc\u30c8\u56f3\u3092\u633f\u5165\u3011"
    );

    slide.addText("\u99d0\u8eca\u5834\u60c5\u5831", {
      x: right.x, y: right.y, w: right.w, h: 0.35,
      fontSize: 14, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", margin: 0,
    });

    const parkingInfo = [
      "\u99d0\u8eca\u5834\u540d\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u4f4f\u6240\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u5229\u7528\u53ef\u80fd\u6642\u9593\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u9023\u7d61\u5148\uff1a\u3010\u8981\u78ba\u8a8d\u3011",
      "\u6ce8\u610f\uff1a\u72ed\u3044\u9053\u8def\u3042\u308a \u3010\u8981\u78ba\u8a8d\u3011",
    ];
    parkingInfo.forEach((line, idx) => {
      slide.addText(line, {
        x: right.x, y: right.y + 0.5 + idx * 0.35, w: right.w, h: 0.3,
        fontSize: 10, fontFace: FONTS.body, color: COLORS.darkGray,
        align: "left", valign: "middle", margin: 0,
      });
    });
  }

  // Slide 2: Vehicle assignments
  {
    buildTableSlide(pres, "\u99d0\u8eca\u5834\u5272\u308a\u5f53\u3066", startPage + 1,
      ["\u8eca\u4e21", "\u62c5\u5f53\u8005", "\u99d0\u8eca\u4f4d\u7f6e", "\u6642\u9593"],
      [
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"],
        ["\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011"],
      ],
      { colW: [2.5, 2.5, 2.5, 1.5] }
    );
  }

  return 2;
}

/** Section 17: Green Rooms (控室) */
function buildGreenRooms(pres, page) {
  const { slide, content } = buildSlide(pres, "\u63a7\u5ba4", page);

  // Green room table
  addStyledTable(slide,
    ["\u5834\u6240", "\u4f7f\u7528\u8005", "\u5229\u7528\u53ef\u80fd\u6642\u9593", "\u5099\u8003"],
    [
      ["VIP ROOM", "\u6f14\u8005\u69d8", "\u3010\u8981\u78ba\u8a8d\u3011", "\u30d8\u30a2\u30e1\u30a4\u30af\u5bfe\u5fdc\u53ef"],
      ["\u63a7\u5ba4A", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
      ["\u63a7\u5ba4B", "\u3010\u8981\u78ba\u8a8d\u3011", "\u3010\u8981\u78ba\u8a8d\u3011", ""],
    ],
    { x: content.x, y: content.y, w: content.w, colW: [2.0, 2.5, 2.5, 2.0] }
  );

  // Green room map placeholder
  addPlaceholder(pres, slide,
    { x: content.x, y: content.y + 2.0, w: content.w, h: 1.8 },
    "\u3010\u63a7\u5ba4\u4f4d\u7f6e\u56f3\u3092\u633f\u5165\u3011"
  );

  return 1;
}

/** Section 18: Merchandise Area (物販コーナー) — conditional */
function buildMerchandise(pres, page) {
  const { slide, content } = buildSlide(pres, "\u7269\u8ca9\u30b3\u30fc\u30ca\u30fc", page);

  const merchInfo = [
    ["\u5834 \u6240", "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u904b\u55b6\u62c5\u5f53", "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u55b6\u696d\u6642\u9593", "\u3010\u8981\u78ba\u8a8d\u3011"],
    ["\u4e8b\u524d\u7d0d\u54c1\u5148", "\u3010\u8981\u78ba\u8a8d\u3011"],
  ];

  merchInfo.forEach((item, idx) => {
    const yPos = content.y + 0.1 + idx * 0.5;
    slide.addText(item[0], {
      x: content.x + 0.3, y: yPos, w: 2.0, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
      bold: true, align: "left", valign: "top", margin: 0,
    });
    slide.addText("\uff1a", {
      x: content.x + 2.3, y: yPos, w: 0.3, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.navy,
      align: "center", valign: "top", margin: 0,
    });
    slide.addText(item[1], {
      x: content.x + 2.6, y: yPos, w: 6.1, h: 0.4,
      fontSize: 12, fontFace: FONTS.body, color: COLORS.darkGray,
      align: "left", valign: "top", margin: 0,
    });
  });

  addPlaceholder(pres, slide,
    { x: content.x, y: content.y + 2.3, w: content.w, h: 1.5 },
    "\u3010\u7269\u8ca9\u30b3\u30fc\u30ca\u30fc\u30ec\u30a4\u30a2\u30a6\u30c8\u56f3\u3011"
  );

  return 1;
}

// ============================================================
// TOC COMPUTATION
// ============================================================

/**
 * Pre-compute page numbers for each section based on slide counts.
 * Returns an array of [sectionName, pageString] pairs for the TOC.
 */
function computeTOC(spacesCount) {
  // Section slide counts (order matches manual_structure.md)
  // Cover=1, TOC=1, then content sections:
  let page = 3; // first content page after Cover(1) + TOC(2)
  const sections = [];

  // 3: Overview — 1 slide
  sections.push(["\u958b\u50ac\u6982\u8981", `${page}`]);
  page += 1;

  // 4: Venue Location — 1 slide
  sections.push(["\u4f1a\u5834\u6240\u5728\u5730\u30fb\u5916\u89b3", `${page}`]);
  page += 1;

  // 5: Org Chart — 1 slide
  sections.push(["\u5b9f\u65bd\u904b\u55b6\u7d44\u7e54\u56f3", `${page}`]);
  page += 1;

  // 6: Transceiver — 1 slide
  sections.push(["\u30b7\u30fc\u30d0\u30fc\u5272\u308a\u632f\u308a\u8868", `${page}`]);
  page += 1;

  // 7: Reception Layout — 1 slide
  sections.push(["\u53d7\u4ed8\u30ec\u30a4\u30a2\u30a6\u30c8", `${page}`]);
  page += 1;

  // 8: Venue Layouts — spacesCount slides
  const layoutStart = page;
  const layoutEnd = page + spacesCount - 1;
  sections.push(["\u4f1a\u5834\u30ec\u30a4\u30a2\u30a6\u30c8", layoutEnd > layoutStart ? `${layoutStart}-${layoutEnd}` : `${layoutStart}`]);
  page += spacesCount;

  // 9: Performer Handling — 1 slide
  sections.push(["\u6f14\u8005\u5bfe\u5fdc", `${page}`]);
  page += 1;

  // 10: Tech Info — 1 slide
  sections.push(["\u30ec\u30a4\u30a2\u30a6\u30c8\u30fb\u6f14\u8005\u56de\u7dda\u60c5\u5831", `${page}`]);
  page += 1;

  // 11: Staff Placement — 2 slides
  const staffStart = page;
  sections.push(["\u30b9\u30bf\u30c3\u30d5\u914d\u7f6e\u56f3", `${staffStart}-${staffStart + 1}`]);
  page += 2;

  // 12: Schedule — 1 slide
  sections.push(["\u5168\u4f53\u30b9\u30b1\u30b8\u30e5\u30fc\u30eb", `${page}`]);
  page += 1;

  // 13: Performer Movement — 1 slide
  sections.push(["\u6f14\u8005\u69d8\u306e\u52d5\u304d", `${page}`]);
  page += 1;

  // 14: Emergency — 2 slides
  const emStart = page;
  sections.push(["\u907f\u96e3\u52d5\u7dda\u7b49/\u7dca\u6025\u5bfe\u5fdc\u30d5\u30ed\u30fc", `${emStart}-${emStart + 1}`]);
  page += 2;

  // 15: Loading — 2 slides
  const loadStart = page;
  sections.push(["\u642c\u5165\u642c\u51fa\u60c5\u5831", `${loadStart}-${loadStart + 1}`]);
  page += 2;

  // 16: Parking — 2 slides
  const parkStart = page;
  sections.push(["\u99d0\u8eca\u5834", `${parkStart}-${parkStart + 1}`]);
  page += 2;

  // 17: Green Rooms — 1 slide
  sections.push(["\u63a7\u5ba4", `${page}`]);
  page += 1;

  // 18: Merchandise — 1 slide
  sections.push(["\u7269\u8ca9\u30b3\u30fc\u30ca\u30fc", `${page}`]);
  page += 1;

  return { tocItems: sections, totalPages: page - 1 };
}

// ============================================================
// MAIN PIPELINE
// ============================================================

async function main() {
  const args = process.argv.slice(2);

  if (args.length < 1) {
    console.error("Usage: node scripts/prop2manual.js <input.pdf> [output.pptx]");
    console.error("  Default output: ./tmp/<basename>_\u904b\u55b6\u30de\u30cb\u30e5\u30a2\u30eb.pptx");
    process.exit(1);
  }

  const inputPdf = args[0];
  if (!fs.existsSync(inputPdf)) {
    console.error(`Error: File not found: ${inputPdf}`);
    process.exit(1);
  }

  // Determine output path
  const basename = path.basename(inputPdf, path.extname(inputPdf));
  const outputDir = path.resolve("./tmp");
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }
  const outputPath = args[1] || path.join(outputDir, `${basename}_\u904b\u55b6\u30de\u30cb\u30e5\u30a2\u30eb.pptx`);

  // --- Step 1: Extract PDF text ---
  console.log(`Extracting text from: ${inputPdf}`);
  const fullText = await extractText(inputPdf);
  console.log(`  Extracted ${fullText.length} characters`);

  const info = extractEventInfo(fullText);
  const performers = extractPerformers(fullText);
  const spaces = extractVenueSpaces(fullText);

  console.log(`  Event: ${info.event_name || "(not found)"}`);
  console.log(`  Date: ${info.date || "(not found)"}`);
  console.log(`  Venue: ${info.venue || "(not found)"}`);
  console.log(`  Performers: ${performers.length}`);
  console.log(`  Venue spaces: ${spaces.length}`);

  // --- Step 2: Compute TOC ---
  const { tocItems, totalPages } = computeTOC(spaces.length);
  console.log(`\nManual structure: ${tocItems.length} sections, ${totalPages} pages`);

  // --- Step 3: Generate PPTX ---
  console.log(`\nGenerating PPTX...`);
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "\u904b\u55b6\u4e8b\u52d9\u5c40";
  pres.title = `${info.event_name || "\u30a4\u30d9\u30f3\u30c8"} \u904b\u55b6\u30de\u30cb\u30e5\u30a2\u30eb`;

  // Track current page as we build slides
  let page = 1;

  // Section 1: Cover (page 1, no page number shown)
  buildCover(pres, info);
  page += 1;

  // Section 2: TOC (page 2)
  buildTOC(pres, tocItems);
  page += 1;

  // Section 3: Overview
  buildOverview(pres, info, page);
  page += 1;

  // Section 4: Venue Location
  buildVenueLocation(pres, info, page);
  page += 1;

  // Section 5: Org Chart
  buildOrgChart(pres, info, page);
  page += 1;

  // Section 6: Transceiver
  buildTransceiver(pres, page);
  page += 1;

  // Section 7: Reception Layout
  buildReceptionLayout(pres, page);
  page += 1;

  // Section 8: Venue Layouts (variable count)
  const layoutCount = buildVenueLayouts(pres, spaces, page);
  page += layoutCount;

  // Section 9: Performer Handling
  buildPerformerHandling(pres, performers, page);
  page += 1;

  // Section 10: Tech Info
  buildTechInfo(pres, page);
  page += 1;

  // Section 11: Staff Placement (2 slides)
  buildStaffPlacement(pres, page);
  page += 2;

  // Section 12: Schedule
  buildSchedule(pres, page);
  page += 1;

  // Section 13: Performer Movement
  buildPerformerMovement(pres, performers, page);
  page += 1;

  // Section 14: Emergency (2 slides)
  buildEmergency(pres, page);
  page += 2;

  // Section 15: Loading (2 slides)
  buildLoading(pres, page);
  page += 2;

  // Section 16: Parking (2 slides)
  buildParking(pres, page);
  page += 2;

  // Section 17: Green Rooms
  buildGreenRooms(pres, page);
  page += 1;

  // Section 18: Merchandise
  buildMerchandise(pres, page);
  page += 1;

  // --- Step 4: Write file ---
  await pres.writeFile({ fileName: outputPath });
  console.log(`\nManual generated: ${outputPath}`);
  console.log(`Total slides: ${page - 1}`);
}

// ============================================================
// CLI ENTRY POINT
// ============================================================
main().catch(err => {
  console.error("Fatal error:", err);
  process.exit(1);
});
