#!/usr/bin/env node
"use strict";
/**
 * Rich Slide Builder -- generates .pptx files using pptxgenjs.
 *
 * Reads a JSON spec from --spec file and writes .pptx to --output path.
 * Called by the Python google_workspace.py `slides build-rich` command.
 *
 * Critical pptxgenjs patterns:
 *   - NEVER use "#" in hex colors (corrupts file)
 *   - NEVER encode opacity in hex (use opacity property)
 *   - NEVER reuse option objects (pptxgenjs mutates in-place -- use factory fns)
 *   - Use bullet:true, not unicode bullets
 *   - Use breakLine:true between array text items
 *   - Use charSpacing not letterSpacing
 *   - Shadow offset must be non-negative
 *   - Shadow color must be 6-char hex
 */

const fs = require("fs");
const path = require("path");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const PptxGenJS = require("pptxgenjs");

// ── Slide geometry (10" x 7.5" widescreen) ──────────────────────────
const SLIDE_W = 13.3; // inches — MUST match pptx.layout LAYOUT_WIDE (13.3 x 7.5)
const SLIDE_H = 7.5;  // inches
const MARGIN  = 0.6;  // inches
const CONTENT_W = SLIDE_W - 2 * MARGIN;

// ── Shadow factory (NEVER reuse shadow objects -- pptxgenjs mutates) ─
function makeShadow(blur, offset, opacity) {
  return {
    type: "outer",
    color: "000000",
    blur: blur !== undefined ? blur : 4,
    offset: offset !== undefined ? offset : 1,
    angle: 135,
    opacity: opacity !== undefined ? opacity : 0.10,
  };
}

function makeCardShadow() { return makeShadow(6, 2, 0.12); }
function makeLightShadow() { return makeShadow(3, 1, 0.08); }

// ── Color helpers ─────────────────────────────────────────────────────
function clean(hex) {
  if (!hex) return "000000";
  const val = String(hex).replace(/^#/, "");
  if (!/^[0-9A-Fa-f]{6}$/.test(val)) {
    process.stderr.write("WARNING: Invalid hex '" + hex + "', using 000000\n");
    return "000000";
  }
  return val.toUpperCase();
}

function hexToRgb(hex) {
  const h = clean(hex);
  return {
    r: parseInt(h.slice(0, 2), 16),
    g: parseInt(h.slice(2, 4), 16),
    b: parseInt(h.slice(4, 6), 16),
  };
}

function luminance(hex) {
  const { r, g, b } = hexToRgb(hex);
  const toLinear = (v) => {
    const f = v / 255;
    return f <= 0.03928 ? f / 12.92 : Math.pow((f + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * toLinear(r) + 0.7152 * toLinear(g) + 0.0722 * toLinear(b);
}

function contrastColor(bg) {
  return luminance(bg) > 0.35 ? "1A1A2E" : "FFFFFF";
}

// ── Theme system ──────────────────────────────────────────────────────
// Named palettes shared with the Sheets/Docs builders (themes/*.json).
// All fonts must exist in Google's font set so pptx→Slides conversion
// never silently substitutes. BANNED: Calibri, Aptos, Segoe UI.
const NAMED_PALETTES = {
  midnight: {
    primary: "0F172A", accent: "6366F1", accent2: "22D3EE",
    bg: "FFFFFF", surface: "F3F4F8", surface2: "E5E7F0",
    text: "111827", muted: "6B7280", border: "D1D5DB",
    good: "047857", bad: "BE123C", warn: "B45309",
    chartSeries: ["6366F1", "0891B2", "A78BFA", "F59E0B", "34D399", "FB7185"],
    headingFont: "Montserrat", bodyFont: "Inter",
  },
  clean: {
    primary: "1E3A5F", accent: "2563EB", accent2: "0EA5E9",
    bg: "FFFFFF", surface: "F1F5F9", surface2: "E2E8F0",
    text: "0F172A", muted: "64748B", border: "CBD5E1",
    good: "15803D", bad: "B91C1C", warn: "B45309",
    chartSeries: ["2563EB", "0EA5E9", "8B5CF6", "F59E0B", "10B981", "EF4444"],
    headingFont: "Montserrat", bodyFont: "Inter",
  },
  boardroom: {
    primary: "1C1917", accent: "B45309", accent2: "A16207",
    bg: "FFFFFF", surface: "FAFAF9", surface2: "F5F5F4",
    text: "1C1917", muted: "78716C", border: "D6D3D1",
    good: "166534", bad: "991B1B", warn: "92400E",
    chartSeries: ["B45309", "1C1917", "A16207", "57534E", "166534", "991B1B"],
    headingFont: "Playfair Display", bodyFont: "Source Sans Pro",
  },
  forest: {
    primary: "14532D", accent: "16A34A", accent2: "65A30D",
    bg: "FFFFFF", surface: "F0FDF4", surface2: "DCFCE7",
    text: "14261B", muted: "5B7266", border: "BBF7D0",
    good: "15803D", bad: "B91C1C", warn: "A16207",
    chartSeries: ["16A34A", "65A30D", "0D9488", "CA8A04", "4F46E5", "DC2626"],
    headingFont: "Lexend", bodyFont: "Open Sans",
  },
  ember: {
    primary: "7C2D12", accent: "EA580C", accent2: "F97316",
    bg: "FFFFFF", surface: "FFF7ED", surface2: "FFEDD5",
    text: "1C1917", muted: "78716C", border: "FED7AA",
    good: "15803D", bad: "B91C1C", warn: "B45309",
    chartSeries: ["EA580C", "7C2D12", "F59E0B", "0D9488", "4F46E5", "DC2626"],
    headingFont: "Montserrat", bodyFont: "Roboto",
  },
};

// Fonts that do NOT exist in Google Slides — conversion silently substitutes them.
const FONT_REPLACEMENTS = {
  "calibri": "Inter", "aptos": "Inter", "aptos display": "Montserrat",
  "segoe ui": "Inter", "helvetica neue": "Inter", "san francisco": "Inter",
};

function safeFont(name, fallback) {
  if (!name) return fallback;
  const repl = FONT_REPLACEMENTS[String(name).trim().toLowerCase()];
  if (repl) {
    process.stderr.write(`WARNING: font "${name}" is not available in Google Slides; using "${repl}"\n`);
    return repl;
  }
  return name;
}

function loadSharedPalette(name) {
  // themes/*.json live at the skill root, shared with the Sheets builder
  try {
    const p = path.join(__dirname, "..", "..", "themes", `${name}.json`);
    if (fs.existsSync(p)) {
      const t = JSON.parse(fs.readFileSync(p, "utf8"));
      const pal = t.palette || {};
      const flat = {};
      for (const [k, v] of Object.entries(pal)) {
        flat[k] = Array.isArray(v) ? v.map(clean) : clean(String(v));
      }
      if (t.fonts) {
        flat.headingFont = t.fonts.heading;
        flat.bodyFont = t.fonts.body;
      }
      return flat;
    }
  } catch (e) { /* fall through to built-ins */ }
  return null;
}

function paletteToColors(p) {
  // Map semantic palette onto the legacy color keys every layout uses.
  return {
    dark:      p.primary,
    accent:    p.accent,
    white:     p.bg,
    offWhite:  p.surface,
    lightGray: p.surface2 || p.border,
    medGray:   p.muted,
    green:     p.good,
    yellow:    p.warn,
    red:       p.bad,
    teal:      p.accent2,
    gold:      p.warn,
    cardBg:    p.bg,
    textDark:  p.text,
    textMed:   p.muted,
    textLight: p.muted,
    surface:   p.surface,
    surface2:  p.surface2 || p.border,
    border:    p.border || p.surface2,
  };
}

const DEFAULT_PALETTE = NAMED_PALETTES.midnight;
const DEFAULT_COLORS = paletteToColors(DEFAULT_PALETTE);

function buildTheme(spec) {
  // spec.theme may be: a named string ("midnight"), an object with a base
  // name + overrides, a nested {colors:{...}} object, or a flat color map.
  let base = DEFAULT_PALETTE;
  let raw = {};
  const t = spec.theme;

  if (typeof t === "string") {
    base = loadSharedPalette(t) || NAMED_PALETTES[t.toLowerCase()] || DEFAULT_PALETTE;
  } else if (t) {
    if (t.name) {
      base = loadSharedPalette(t.name) || NAMED_PALETTES[String(t.name).toLowerCase()] || DEFAULT_PALETTE;
    }
    if (t.colors && Object.keys(t.colors).length > 0) {
      raw = t.colors;
    } else {
      const nonColorKeys = new Set(["headingFont", "bodyFont", "name", "fonts", "typography", "spacing", "chartSeries"]);
      for (const key of Object.keys(t)) {
        if (!nonColorKeys.has(key)) raw[key] = t[key];
      }
    }
  }

  const semantic = { ...base };
  // Alias mapping: legacy flat specs use dark/white/bg/background/primary
  const aliases = {
    dark: "primary", white: "bg", background: "bg", bg: "bg",
    offWhite: "surface", lightGray: "surface2", medGray: "muted",
    green: "good", yellow: "warn", red: "bad", teal: "accent2",
    textDark: "text", textMed: "muted", textLight: "muted",
  };
  for (const [key, val] of Object.entries(raw)) {
    const canonical = aliases[key] || key;
    semantic[canonical] = Array.isArray(val) ? val.map(clean) : clean(String(val));
  }

  const c = paletteToColors(semantic);
  // Preserve any extra custom color keys verbatim
  for (const key of Object.keys(raw)) {
    if (!c[key] && !Array.isArray(raw[key])) c[key] = clean(String(raw[key]));
  }

  const headingFont = safeFont(
    (t && (t.headingFont || (t.fonts && t.fonts.heading))) || semantic.headingFont,
    "Montserrat");
  const bodyFont = safeFont(
    (t && (t.bodyFont || (t.fonts && t.fonts.body))) || semantic.bodyFont,
    "Inter");

  return {
    colors: c,
    chartSeries: (raw.chartSeries || semantic.chartSeries || DEFAULT_PALETTE.chartSeries).map(clean),
    headingFont,
    bodyFont,
  };
}

// ── Icon system ───────────────────────────────────────────────────────
const FA_ICONS = require("react-icons/fa");

async function iconToBase64Png(iconName, color, size) {
  size = size || 256;
  const IconComponent = FA_ICONS[iconName];
  if (!IconComponent) {
    process.stderr.write("WARNING: Unknown icon '" + iconName + "'\n");
    return null;
  }
  const svgStr = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color: "#" + clean(color), size: String(size) })
  );
  const pngBuf = await sharp(Buffer.from(svgStr)).png().toBuffer();
  return "image/png;base64," + pngBuf.toString("base64");
}

// ── Text helpers ──────────────────────────────────────────────────────
function headingOpts(theme, color) {
  return {
    fontFace: theme.headingFont,
    fontSize: 11,
    bold: true,
    color: color || theme.colors.textDark,
    charSpacing: 2,
  };
}

function bodyOpts(theme, color) {
  return {
    fontFace: theme.bodyFont,
    fontSize: 10,
    color: color || theme.colors.textDark,
  };
}

function labelOpts(theme, color) {
  return {
    fontFace: theme.headingFont,
    fontSize: 8,
    bold: true,
    color: color || theme.colors.textLight,
    charSpacing: 1.5,
  };
}

// ── Slide background helper ───────────────────────────────────────────
function setBg(slide, color) {
  slide.background = { color: clean(color) };
}

// ── Accent bar ────────────────────────────────────────────────────────
function addAccentBar(slide, theme, position) {
  const color = theme.colors.accent;
  if (position === "top") {
    slide.addShape("rect", { x: 0, y: 0, w: SLIDE_W, h: 0.06, fill: { color } });
  } else {
    slide.addShape("rect", { x: 0, y: SLIDE_H - 0.06, w: SLIDE_W, h: 0.06, fill: { color } });
  }
}

// ── Slide header (title + optional icon) ─────────────────────────────
function addSlideHeader(slide, theme, title, icon, iconColor, y) {
  y = y !== undefined ? y : 0.18;
  const textOpts = {
    x: MARGIN,
    y: y,
    w: CONTENT_W - (icon ? 0.5 : 0),
    h: 0.4,
    fontFace: theme.headingFont,
    fontSize: 14,
    bold: true,
    color: theme.colors.textDark,
    charSpacing: 1,
    valign: "middle",
  };
  slide.addText(title, textOpts);

  if (icon) {
    // Default icon color to theme accent when not explicitly provided
    const resolvedIconColor = iconColor || theme.colors.accent;
    return iconToBase64Png(icon, resolvedIconColor, 128).then((b64) => {
      if (b64) {
        slide.addImage({ data: b64, x: SLIDE_W - MARGIN - 0.38, y: y + 0.01, w: 0.36, h: 0.36 });
      }
    });
  }
  return Promise.resolve();
}

// ── KPI card ──────────────────────────────────────────────────────────
// Returns a Promise that resolves when all async icon rendering is done.
function addKpiCard(slide, theme, kpi, x, y, w, h) {
  const bgColor = clean(kpi.color || theme.colors.cardBg);
  const textColor = contrastColor(bgColor) === "FFFFFF" ? "FFFFFF" : theme.colors.textDark;
  const subColor  = contrastColor(bgColor) === "FFFFFF" ? "CCCCCC" : theme.colors.textLight;
  // Default icon color to theme accent when not explicitly provided
  const iconColor = clean(kpi.iconColor || theme.colors.accent);

  slide.addShape("roundRect", {
    x, y, w, h,
    rectRadius: 0.08,
    fill: { color: bgColor },
    shadow: makeCardShadow(),
  });

  const pad = 0.15;
  const iconSize = 0.28;
  const hasIcon = !!kpi.icon;

  // Value (leave room on right if icon is present)
  const valueW = hasIcon ? w - 2 * pad - iconSize - 0.06 : w - 2 * pad;
  // Scale type to card size so tall dashboard cards don't look empty
  const valueFontSize = Math.min(30, Math.max(18, w * 9 * (h >= 2 ? 1.15 : 1)));
  const labelFontSize = Math.min(11, Math.max(8, w * 3.2));
  slide.addText(kpi.value || "-", {
    x: x + pad, y: y + pad,
    w: valueW, h: h * 0.48,
    fontFace: theme.headingFont,
    fontSize: valueFontSize,
    bold: true,
    color: textColor,
    valign: "bottom",
  });
  // Label
  slide.addText((kpi.label || "").toUpperCase(), {
    x: x + pad, y: y + h * 0.52,
    w: w - 2 * pad, h: h * 0.25,
    fontFace: theme.headingFont,
    fontSize: labelFontSize,
    bold: true,
    color: subColor,
    charSpacing: 1,
    valign: "top",
  });
  // Sub label
  if (kpi.sub) {
    slide.addText(kpi.sub, {
      x: x + pad, y: y + h * 0.75,
      w: w - 2 * pad, h: h * 0.2,
      fontFace: theme.bodyFont,
      fontSize: 8,
      color: subColor,
      valign: "top",
    });
  }
  const change = kpi.change || kpi.delta;  // spec docs say "delta"; accept both
  if (change) {
    const isPos = String(change).startsWith("+");
    const goodIsUp = kpi.goodIsUp !== false;
    const changeColor = (isPos === goodIsUp) ? theme.colors.green : theme.colors.red;
    const arrow = isPos ? "▲ " : (String(change).startsWith("-") ? "▼ " : "");
    slide.addText(arrow + String(change).replace(/^[+-]/, ""), {
      x: x + w - pad - 0.9, y: y + h - pad - 0.28,
      w: 0.9, h: 0.28,
      fontFace: theme.bodyFont,
      fontSize: 10,
      bold: true,
      color: changeColor,
      align: "right",
    });
  }

  // Icon badge: top-right corner inside the card
  if (hasIcon) {
    return iconToBase64Png(kpi.icon, iconColor, 64).then(function(b64) {
      if (b64) {
        slide.addImage({
          data: b64,
          x: x + w - pad - iconSize,
          y: y + pad,
          w: iconSize,
          h: iconSize,
        });
      }
    });
  }
  return Promise.resolve();
}

// ── Alert bar ─────────────────────────────────────────────────────────
async function addAlertBar(slide, theme, alert, x, y, w) {
  const color = clean(alert.color || theme.colors.red);
  slide.addShape("rect", {
    x, y, w, h: 0.38,
    fill: { color: "FFF5F5" },
    line: { color, width: 1 },
  });

  let textX = x + 0.1;
  const textW = w - (alert.icon ? 0.5 : 0.2);

  if (alert.icon) {
    const b64 = await iconToBase64Png(alert.icon, color, 64);
    if (b64) {
      slide.addImage({ data: b64, x: x + 0.08, y: y + 0.07, w: 0.24, h: 0.24 });
    }
    textX = x + 0.38;
  }

  slide.addText(alert.text || "", {
    x: textX, y, w: textW, h: 0.38,
    fontFace: theme.bodyFont,
    fontSize: 9,
    color: color,
    bold: true,
    valign: "middle",
  });
}

// ── Insight box ───────────────────────────────────────────────────────
function addInsightBox(slide, theme, insight, x, y, w) {
  if (typeof insight === "string") insight = { text: insight };
  slide.addShape("rect", {
    x, y, w, h: 0.62,
    fill: { color: theme.colors.offWhite },
    line: { type: "none" },
  });
  slide.addShape("rect", {
    x, y, w: 0.05, h: 0.62,
    fill: { color: theme.colors.accent }, line: { type: "none" },
  });
  const label = (insight.label || "KEY INSIGHT").toUpperCase();
  slide.addText([
    { text: label + "   ", options: { bold: true, color: theme.colors.accent, fontSize: 10, charSpacing: 1.5, fontFace: theme.headingFont } },
    { text: insight.text || "", options: { color: theme.colors.textDark, fontSize: 11.5, fontFace: theme.bodyFont } },
  ], {
    x: x + 0.22, y, w: w - 0.44, h: 0.62,
    valign: "middle",
    margin: 0,
  });
}

// ── Rich table ────────────────────────────────────────────────────────
function tableCellNumeric(val) {
  return /^[+\-]?[$€£]?\s?\d[\d,]*(\.\d+)?\s?(%|x|X|K|M|B)?$/.test(String(val).trim());
}

function addRichTable(slide, theme, headers, rows, colWidths, x, y, opts) {
  opts = opts || {};
  const headerBg    = clean(opts.headerBg || theme.colors.dark);
  const headerText  = contrastColor(headerBg) === "FFFFFF" ? "FFFFFF" : theme.colors.textDark;
  const altRow      = opts.altRow !== false;
  const altColor    = opts.altColor || "F4F5F8";
  const borderColor = opts.borderColor || theme.colors.lightGray;
  const fontSize    = opts.fontSize || 12;
  // Column alignment from first data row: numbers right, text left
  const firstCells = rows.length ? (Array.isArray(rows[0]) ? rows[0] : (rows[0].cells || [])) : [];
  const colAlign = headers.map((h, i) =>
    i === 0 ? "left" : (tableCellNumeric(firstCells[i]) ? "right" : "left"));

  // Build table rows
  const tableRows = [];

  // Header row
  const hRow = headers.map((h, i) => ({
    text: String(h).toUpperCase(),
    options: {
      bold: true,
      color: headerText,
      fontFace: theme.headingFont,
      fontSize: fontSize - 1.5,
      charSpacing: 1,
      align: colAlign[i],
      valign: "middle",
      fill: { color: headerBg },
      margin: [8, 12, 8, 12],
      border: [
        { pt: 0, color: headerBg },
        { pt: 0, color: headerBg },
        { pt: 0.5, color: borderColor },
        { pt: 0, color: headerBg },
      ],
    },
  }));
  tableRows.push(hRow);

  // Data rows
  rows.forEach((row, ridx) => {
    const cells = Array.isArray(row) ? row : (row.cells || []);
    const highlight = !Array.isArray(row) ? row.highlight : null;
    const rowBg = altRow && ridx % 2 === 1 ? altColor : "FFFFFF";

    const tRow = cells.map((cell, cidx) => {
      let cellBg = rowBg;
      let cellText = clean(opts.textColor || theme.colors.textDark);
      let cellBold = false;

      // Highlight last column for specific markers
      if (highlight === "deadline" && cidx === cells.length - 1) {
        cellBg = "FFF3CD";
        cellText = clean(theme.colors.yellow);
        cellBold = true;
      }
      if (highlight === "roas") {
        const val = String(cell);
        if (parseFloat(val) >= 1.0) { cellBg = "D4EDDA"; cellText = clean(theme.colors.green); cellBold = true; }
        else if (parseFloat(val) < 0.8) { cellBg = "F8D7DA"; cellText = clean(theme.colors.red); cellBold = true; }
      }

      return {
        text: String(cell !== null && cell !== undefined ? cell : ""),
        options: {
          color: cellText,
          fontFace: cidx === 0 ? theme.headingFont : theme.bodyFont,
          fontSize: fontSize,
          bold: cidx === 0 || cellBold,
          align: colAlign[cidx] || (tableCellNumeric(cell) ? "right" : "left"),
          valign: "middle",
          fill: { color: cellBg },
          border: [
            { pt: 0, color: rowBg },
            { pt: 0, color: rowBg },
            { pt: 0.5, color: borderColor },
            { pt: 0, color: rowBg },
          ],
          margin: [8, 12, 8, 12],
        },
      };
    });
    tableRows.push(tRow);
  });

  const totalW = colWidths ? colWidths.reduce((a, b) => a + b, 0) : CONTENT_W;
  const rowH = opts.rowH || 0.5;
  const totalH = rowH * (rows.length + 1);

  const tableOpts = {
    x: x !== undefined ? x : MARGIN,
    y: y !== undefined ? y : 0.65,
    w: totalW,
    h: Math.min(totalH, SLIDE_H - (y || 0.65) - 0.15),
    rowH: rowH,
  };
  if (colWidths && colWidths.length === (headers.length || tableRows[0].length)) {
    tableOpts.colW = colWidths;
  }

  slide.addTable(tableRows, tableOpts);
}

// ── Mini bar chart (pptxgenjs native) ────────────────────────────────
function addMiniChart(slide, chart, x, y, w, h, theme) {
  const labels = chart.labels || [];
  const values = chart.values || [];
  const colors = (chart.chartColors || []).map(clean);
  if (!colors.length) colors.push(theme.colors.accent);

  const chartData = [{
    name: chart.seriesName || "Value",
    labels,
    values,
  }];

  const chartType = (chart.type || "bar").toUpperCase();
  const pptType = chartType === "LINE" ? "line" : chartType === "PIE" ? "pie" : "bar";

  slide.addChart(pptType, chartData, {
    x, y, w, h,
    chartColors: colors,
    showLegend: false,
    showTitle: false,
    showValue: true,
    dataLabelFontSize: 8,
    dataLabelColor: theme.colors.textDark,
    valAxisLabelFontSize: 7,
    catAxisLabelFontSize: 7,
  });
}

// ── Layout builders ───────────────────────────────────────────────────

async function buildTitleSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.dark);
  addAccentBar(slide, theme, "top");
  addAccentBar(slide, theme, "bottom");

  // Brand label
  if (data.brand) {
    slide.addText(data.brand.toUpperCase(), {
      x: MARGIN, y: 0.3, w: CONTENT_W, h: 0.3,
      fontFace: theme.headingFont,
      fontSize: 9,
      bold: true,
      color: theme.colors.accent,
      charSpacing: 4,
      align: "center",
    });
  }

  // Main title
  const title = data.title || "";
  slide.addText(title, {
    x: MARGIN, y: 2.0, w: CONTENT_W, h: 1.7,
    fontFace: theme.headingFont,
    fontSize: 40,
    bold: true,
    color: "FFFFFF",
    align: "center",
    valign: "middle",
    charSpacing: 1,
  });

  // Subtitle
  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: MARGIN, y: 3.8, w: CONTENT_W, h: 0.4,
      fontFace: theme.bodyFont,
      fontSize: 13,
      color: "AAAACC",
      align: "center",
    });
  }

  // Horizontal rule
  slide.addShape("rect", {
    x: SLIDE_W / 2 - 1.2, y: 4.32, w: 2.4, h: 0.03,
    fill: { color: theme.colors.accent },
  });

  // Footer
  if (data.footer) {
    slide.addText(data.footer, {
      x: MARGIN, y: SLIDE_H - 0.45, w: CONTENT_W, h: 0.3,
      fontFace: theme.bodyFont,
      fontSize: 8,
      color: "666688",
      align: "center",
    });
  }
}

async function buildSectionSlide(pptx, slide, theme, data) {
  // Oversized index number (e.g. "02") when provided
  if (data.number || data.index) {
    slide.addText(String(data.number || data.index).padStart(2, "0"), {
      x: MARGIN, y: 0.7, w: 2.4, h: 1.6,
      fontFace: theme.headingFont, fontSize: 80, bold: true,
      color: theme.colors.accent, transparency: 40,
    });
  }
  setBg(slide, theme.colors.dark);
  addAccentBar(slide, theme, "bottom");

  slide.addShape("rect", {
    x: MARGIN, y: SLIDE_H / 2 - 0.03, w: 0.5, h: 0.06,
    fill: { color: theme.colors.accent },
  });

  slide.addText(data.title || "", {
    x: MARGIN, y: SLIDE_H / 2 - 0.8, w: CONTENT_W, h: 0.9,
    fontFace: theme.headingFont,
    fontSize: 28,
    bold: true,
    color: "FFFFFF",
    valign: "bottom",
  });

  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: MARGIN, y: SLIDE_H / 2 + 0.15, w: CONTENT_W, h: 0.4,
      fontFace: theme.bodyFont,
      fontSize: 13,
      color: "AAAACC",
    });
  }
}

async function buildKpiSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.offWhite);
  addAccentBar(slide, theme, "top");

  const iconPromise = addSlideHeader(slide, theme, data.title || "KEY METRICS", data.icon, data.iconColor);

  let yOffset = 0.75;

  if (data.alert) {
    await addAlertBar(slide, theme, data.alert, MARGIN, yOffset, CONTENT_W);
    yOffset += 0.48;
  }

  // KPI cards — when the slide is only KPIs, use tall cards vertically centered
  const kpis = data.kpis || [];
  if (kpis.length > 0) {
    const n = Math.min(kpis.length, 5);
    const gap = 0.25;
    const kpisOnly = !data.alert && !data.insight && !data.body;
    const cardW = (CONTENT_W - gap * (n - 1)) / n;
    const cardH = kpisOnly ? 2.3 : 1.5;
    if (kpisOnly) {
      yOffset = (SLIDE_H - cardH) / 2 - 0.15;
    }
    const kpiPromises = [];
    for (let i = 0; i < n; i++) {
      kpiPromises.push(addKpiCard(slide, theme, kpis[i], MARGIN + i * (cardW + gap), yOffset, cardW, cardH));
    }
    await Promise.all(kpiPromises);
    yOffset += cardH + 0.18;
  }

  if (data.insight) {
    addInsightBox(slide, theme, data.insight, MARGIN, yOffset, CONTENT_W);
    yOffset += 0.62;
  }

  // Additional text rows
  if (data.body) {
    slide.addText(data.body, {
      x: MARGIN, y: yOffset, w: CONTENT_W, h: SLIDE_H - yOffset - 0.15,
      fontFace: theme.bodyFont,
      fontSize: 9,
      color: theme.colors.textMed,
    });
  }

  await iconPromise;
}

async function buildContentSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  // Optional side image narrows the text area
  const hasSideImage = !!(data.imagePath || data.imageUrl);
  const imgW = hasSideImage ? CONTENT_W * 0.42 : 0;
  const textW = hasSideImage ? CONTENT_W - imgW - 0.2 : CONTENT_W;

  let y = 0.72;

  if (data.content || data.body) {
    const text = data.content || data.body || "";
    slide.addText(text, {
      x: MARGIN, y, w: textW, h: 0.8,
      fontFace: theme.bodyFont,
      fontSize: 10,
      color: theme.colors.textDark,
    });
    y += 0.85;
  }

  if (data.bullets && data.bullets.length) {
    const items = data.bullets.map((b) => ({ text: b, options: { bullet: true, indentLevel: 0 } }));
    slide.addText(items, {
      x: MARGIN, y, w: textW, h: SLIDE_H - y - 0.15,
      fontFace: theme.bodyFont,
      fontSize: 10,
      color: theme.colors.textDark,
      paraSpaceBefore: 4,
    });
  }

  if (hasSideImage) {
    const imgX = MARGIN + textW + 0.2;
    const imgOpts = {
      x: imgX, y: 0.72, w: imgW, h: SLIDE_H - 0.87,
      sizing: { type: data.imageSizing || "contain" },
    };
    if (data.imagePath && fs.existsSync(data.imagePath)) {
      imgOpts.path = data.imagePath;
      slide.addImage(imgOpts);
    } else if (data.imageUrl) {
      imgOpts.path = data.imageUrl;
      slide.addImage(imgOpts);
    }
  }
}

async function buildTwoColumnSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  const colW = (CONTENT_W - 0.3) / 2;
  const y = 0.72;
  const h = SLIDE_H - y - 0.2;

  // Left column
  if (data.leftTitle) {
    slide.addText(data.leftTitle.toUpperCase(), {
      x: MARGIN, y, w: colW, h: 0.28,
      ...labelOpts(theme),
    });
  }

  if (data.leftImage) {
    const li = data.leftImage;
    const liOpts = {
      x: MARGIN,
      y: y + (data.leftTitle ? 0.3 : 0),
      w: colW,
      h: h - (data.leftTitle ? 0.3 : 0),
      sizing: { type: li.sizing || "contain" },
    };
    if (li.path && fs.existsSync(li.path)) { liOpts.path = li.path; slide.addImage(liOpts); }
    else if (li.url) { liOpts.path = li.url; slide.addImage(liOpts); }
  } else {
    slide.addText(data.body || data.leftBody || "", {
      x: MARGIN, y: y + (data.leftTitle ? 0.3 : 0), w: colW, h: h - (data.leftTitle ? 0.3 : 0),
      fontFace: theme.bodyFont,
      fontSize: 10,
      color: theme.colors.textDark,
    });
  }

  // Divider
  slide.addShape("rect", {
    x: MARGIN + colW + 0.12, y: y, w: 0.02, h: h,
    fill: { color: theme.colors.lightGray },
  });

  // Right column
  if (data.rightTitle) {
    slide.addText(data.rightTitle.toUpperCase(), {
      x: MARGIN + colW + 0.3, y, w: colW, h: 0.28,
      ...labelOpts(theme),
    });
  }

  if (data.rightImage) {
    const ri = data.rightImage;
    const riOpts = {
      x: MARGIN + colW + 0.3,
      y: y + (data.rightTitle ? 0.3 : 0),
      w: colW,
      h: h - (data.rightTitle ? 0.3 : 0),
      sizing: { type: ri.sizing || "contain" },
    };
    if (ri.path && fs.existsSync(ri.path)) { riOpts.path = ri.path; slide.addImage(riOpts); }
    else if (ri.url) { riOpts.path = ri.url; slide.addImage(riOpts); }
  } else {
    slide.addText(data.rightBody || "", {
      x: MARGIN + colW + 0.3, y: y + (data.rightTitle ? 0.3 : 0), w: colW, h: h - (data.rightTitle ? 0.3 : 0),
      fontFace: theme.bodyFont,
      fontSize: 10,
      color: theme.colors.textDark,
    });
  }
}

async function buildTableSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  const hasChart = !!(data.chart && data.chart.labels && data.chart.labels.length);
  const tableW = hasChart ? CONTENT_W * 0.6 : CONTENT_W;
  const headers = data.headers || [];
  const rows = data.rows || [];
  const colWidths = data.colWidths || null;

  const tableY = 1.2;
  addRichTable(slide, theme, headers, rows, colWidths, MARGIN, tableY, { headerBg: theme.colors.dark });

  // Takeaway band: turn rows into a decision
  const takeaway = data.takeaway || data.insight;
  if (takeaway) {
    const bandY = Math.min(SLIDE_H - 1.0, tableY + 0.5 * (rows.length + 1) + 0.35);
    addInsightBox(slide, theme, takeaway, MARGIN, bandY, hasChart ? tableW : CONTENT_W);
  }

  if (hasChart) {
    const chartX = MARGIN + tableW + 0.2;
    const chartW = CONTENT_W - tableW - 0.2;
    addMiniChart(slide, data.chart, chartX, tableY, chartW, SLIDE_H - tableY - 0.4, theme);
  }
}

async function buildDarkTableSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.dark);
  addAccentBar(slide, theme, "top");

  // Header -- skip addSlideHeader (dark bg needs white text, we write it directly)
  // Render icon separately
  const iconP = data.icon
    ? iconToBase64Png(data.icon, data.iconColor || theme.colors.accent, 128).then((b64) => {
        if (b64) slide.addImage({ data: b64, x: SLIDE_W - MARGIN - 0.38, y: 0.19, w: 0.36, h: 0.36 });
      })
    : Promise.resolve();

  slide.addText(data.title || "", {
    x: MARGIN, y: 0.18, w: CONTENT_W, h: 0.4,
    fontFace: theme.headingFont,
    fontSize: 14,
    bold: true,
    color: "FFFFFF",
    charSpacing: 1,
    valign: "middle",
  });

  const headers = data.headers || [];
  const rows = data.rows || [];
  const colWidths = data.colWidths || null;

  addRichTable(slide, theme, headers, rows, colWidths, MARGIN, 0.72, {
    headerBg: theme.colors.dark,
    altColor: "232340",
    textColor: "DDDDEE",
    borderColor: "333355",
  });

  if (data.callout) {
    const callout = data.callout;
    const tableH = 0.32 * (rows.length + 1);
    const y = 0.72 + Math.min(tableH, SLIDE_H - 0.9) + 0.2;
    if (y < SLIDE_H - 0.6) {
      slide.addShape("rect", {
        x: MARGIN, y, w: CONTENT_W, h: 0.3,
        fill: { color: "FFE8E8" },
        line: { color: theme.colors.red, width: 1 },
      });
      const label = (callout.title || "").toUpperCase();
      const items = (callout.items || []).join("  |  ");
      slide.addText(label + "  " + items, {
        x: MARGIN + 0.1, y, w: CONTENT_W - 0.2, h: 0.3,
        fontFace: theme.headingFont,
        fontSize: 8,
        bold: true,
        color: theme.colors.red,
        valign: "middle",
        charSpacing: 0.5,
      });
    }
  }

  await iconP;
}

async function buildCardGridSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.offWhite);
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  const cards = data.cards || [];
  const n = cards.length;
  if (!n) return;

  const cols = n <= 2 ? n : (n === 4 ? 2 : Math.min(n, 3));
  const rows = Math.ceil(n / cols);
  const gap = 0.25;
  const cardW = (CONTENT_W - gap * (cols - 1)) / cols;
  const cardH = Math.min(2.5, (SLIDE_H - 0.78 - 0.15 - gap * (rows - 1)) / rows);
  const gridH = rows * cardH + (rows - 1) * gap;
  const gridTop = Math.max(0.72, 0.72 + (SLIDE_H - 0.87 - gridH) / 2);

  const promises = [];
  for (let i = 0; i < n; i++) {
    const raw = cards[i];
    // Canonicalize the two vocabularies in the wild: docs say {title, body},
    // older specs used {name, metrics, rates, insight}. Accept both.
    const card = Object.assign({}, raw, {
      name: raw.name || raw.title || "",
      metrics: raw.metrics || raw.body || "",
      rates: raw.rates || raw.sub || "",
    });
    const col = i % cols;
    const row = Math.floor(i / cols);
    const cx = MARGIN + col * (cardW + gap);
    const cy = gridTop + row * (cardH + gap);
    const accentColor = clean(card.accentColor || theme.colors.accent);

    slide.addShape("roundRect", {
      x: cx, y: cy, w: cardW, h: cardH,
      rectRadius: 0.07,
      fill: { color: "FFFFFF" },
      shadow: makeCardShadow(),
    });

    // Accent strip on left
    slide.addShape("rect", {
      x: cx, y: cy, w: 0.06, h: cardH,
      fill: { color: accentColor },
    });

    const innerX = cx + 0.22;
    const innerW = cardW - 0.34;
    let ty = cy + 0.18;

    // Card name
    slide.addText(card.name || "", {
      x: innerX, y: ty, w: innerW - 0.35, h: 0.36,
      fontFace: theme.headingFont,
      fontSize: 13.5,
      bold: true,
      color: theme.colors.textDark,
    });
    ty += 0.42;

    // Icon
    if (card.icon) {
      promises.push(
        iconToBase64Png(card.icon, card.iconColor || accentColor, 64).then((b64) => {
          if (b64) slide.addImage({ data: b64, x: cx + cardW - 0.35, y: cy + 0.08, w: 0.24, h: 0.24 });
        })
      );
    }

    if (card.metrics) {
      slide.addText(card.metrics, {
        x: innerX, y: ty, w: innerW, h: 0.75,
        fontFace: theme.bodyFont,
        fontSize: 11,
        color: theme.colors.textMed,
        valign: "top",
      });
      ty += 0.78;
    }

    if (card.rates) {
      slide.addText(card.rates, {
        x: innerX, y: ty, w: innerW, h: 0.3,
        fontFace: theme.bodyFont,
        fontSize: 9.5,
        color: theme.colors.textLight,
      });
      ty += 0.32;
    }

    // Optional thumbnail image at bottom of card
    if (card.imagePath || card.imageUrl) {
      const thumbH = Math.min(0.9, cardH - (ty - cy) - 0.1);
      if (thumbH > 0.2) {
        const thumbOpts = {
          x: innerX, y: ty, w: innerW, h: thumbH,
          sizing: { type: "contain" },
        };
        if (card.imagePath && fs.existsSync(card.imagePath)) {
          thumbOpts.path = card.imagePath;
          slide.addImage(thumbOpts);
        } else if (card.imageUrl) {
          thumbOpts.path = card.imageUrl;
          slide.addImage(thumbOpts);
        }
        ty += thumbH + 0.05;
      }
    }

    if (card.insight) {
      slide.addText(card.insight, {
        x: innerX, y: ty, w: innerW, h: cardH - (ty - cy) - 0.1,
        fontFace: theme.bodyFont,
        fontSize: 8.5,
        color: theme.colors.textDark,
        italic: true,
      });
    }
  }

  await Promise.all(promises);
}

async function buildTwoBoxSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  let y = 0.68;

  // Optional top table
  if (data.table && data.table.headers) {
    addRichTable(slide, theme, data.table.headers, data.table.rows || [], data.table.colWidths || null, MARGIN, y);
    const tableH = 0.32 * ((data.table.rows || []).length + 1);
    y += Math.min(tableH, 2.2) + 0.2;
  }

  // Two boxes side by side
  const boxes = data.boxes || ((data.left || data.right) ? [data.left || {}, data.right || {}] : []);
  const n = Math.min(boxes.length, 3);
  if (!n) return;

  const gap = 0.2;
  const boxW = (CONTENT_W - gap * (n - 1)) / n;
  const boxH = SLIDE_H - y - 0.2;

  for (let i = 0; i < n; i++) {
    const box = boxes[i];
    const bx = MARGIN + i * (boxW + gap);
    const bgColor = clean(box.bgColor || theme.colors.offWhite);
    const accentColor = clean(box.color || theme.colors.accent);

    slide.addShape("roundRect", {
      x: bx, y, w: boxW, h: boxH,
      rectRadius: 0.06,
      fill: { color: bgColor },
      line: { color: accentColor, width: 1.5 },
    });

    let ty = y + 0.12;

    // Box title row (icon + label)
    const titlePromises = [];
    if (box.icon) {
      titlePromises.push(
        iconToBase64Png(box.icon, box.iconColor || accentColor, 64).then((b64) => {
          if (b64) slide.addImage({ data: b64, x: bx + 0.12, y: ty, w: 0.24, h: 0.24 });
        })
      );
    }
    slide.addText((box.title || "").toUpperCase(), {
      x: bx + (box.icon ? 0.42 : 0.15), y: ty, w: boxW - (box.icon ? 0.55 : 0.25), h: 0.28,
      fontFace: theme.headingFont,
      fontSize: 9,
      bold: true,
      color: accentColor,
      charSpacing: 1,
      valign: "middle",
    });
    ty += 0.35;

    // Items
    const items = box.items || [];
    for (const item of items) {
      slide.addText([
        { text: "  ", options: { color: accentColor } },
        { text: String(item), options: { color: theme.colors.textDark } },
      ], {
        x: bx + 0.12, y: ty, w: boxW - 0.24, h: 0.26,
        fontFace: theme.bodyFont,
        fontSize: 9,
        bullet: { type: "bullet", color: accentColor },
        paraSpaceBefore: 2,
      });
      ty += 0.28;
    }

    await Promise.all(titlePromises);
  }
}

async function buildNumberedCardsSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: MARGIN, y: 0.62, w: CONTENT_W, h: 0.24,
      fontFace: theme.bodyFont,
      fontSize: 9.5,
      color: theme.colors.textMed,
      italic: true,
    });
  }

  const items = data.items || data.cards || [];
  const n = items.length;
  if (!n) return;

  const startY = data.subtitle ? 0.92 : 0.72;
  const gap = 0.14;
  const cardH = (SLIDE_H - startY - 0.2 - gap * (n - 1)) / Math.max(n, 1);
  const effectiveCardH = Math.min(cardH, 1.2);

  for (let i = 0; i < n; i++) {
    const item = items[i];
    const cy = startY + i * (effectiveCardH + gap);
    const numStr = String(item.num !== undefined ? item.num : i + 1);

    slide.addShape("roundRect", {
      x: MARGIN, y: cy, w: CONTENT_W, h: effectiveCardH,
      rectRadius: 0.06,
      fill: { color: theme.colors.offWhite },
      shadow: makeLightShadow(),
    });

    // Number badge
    slide.addShape("ellipse", {
      x: MARGIN + 0.12, y: cy + effectiveCardH / 2 - 0.22, w: 0.44, h: 0.44,
      fill: { color: theme.colors.accent },
    });
    slide.addText(numStr, {
      x: MARGIN + 0.12, y: cy + effectiveCardH / 2 - 0.22, w: 0.44, h: 0.44,
      fontFace: theme.headingFont,
      fontSize: 14,
      bold: true,
      color: "FFFFFF",
      align: "center",
      valign: "middle",
    });

    const textX = MARGIN + 0.65;
    const textW = CONTENT_W - 0.65 - (item.tag ? 1.4 : 0.1);

    slide.addText(item.title || "", {
      x: textX, y: cy + 0.1, w: textW, h: 0.3,
      fontFace: theme.headingFont,
      fontSize: 10,
      bold: true,
      color: theme.colors.textDark,
    });

    if (item.description) {
      slide.addText(item.description, {
        x: textX, y: cy + 0.38, w: textW, h: effectiveCardH - 0.5,
        fontFace: theme.bodyFont,
        fontSize: 9,
        color: theme.colors.textMed,
      });
    }

    if (item.tag) {
      slide.addShape("roundRect", {
        x: MARGIN + CONTENT_W - 1.35, y: cy + 0.12, w: 1.3, h: 0.26,
        rectRadius: 0.04,
        fill: { color: theme.colors.dark },
      });
      slide.addText(item.tag, {
        x: MARGIN + CONTENT_W - 1.35, y: cy + 0.12, w: 1.3, h: 0.26,
        fontFace: theme.headingFont,
        fontSize: 7.5,
        bold: true,
        color: "FFFFFF",
        align: "center",
        valign: "middle",
        charSpacing: 0.5,
      });
    }
  }
}

async function buildPriorityListSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  // Docs say "groups"; older specs used "sections". Accept both.
  const sections = data.sections || data.groups || [];
  const n = sections.length;
  if (!n) return;

  const gap = 0.3;
  const startY = 1.35;
  // Box height follows content — no full-slide voids
  const maxItems = Math.max.apply(null, sections.map((s) => (s.items || []).length));
  const itemH = 0.46;
  const availH = Math.min(SLIDE_H - startY - (data.footer ? 0.55 : 0.35),
                          0.75 + maxItems * itemH + 0.2);
  const secW = (CONTENT_W - gap * (n - 1)) / n;
  // Priority color ramp: P1 accent, P2 warn, P3+ muted
  const ramp = [theme.colors.accent, theme.colors.yellow, theme.colors.medGray,
                theme.colors.teal, theme.colors.green];

  for (let i = 0; i < sections.length; i++) {
    const sec = sections[i];
    const sx = MARGIN + i * (secW + gap);
    const bgColor = clean(sec.color || theme.colors.offWhite);
    const labelColor = clean(sec.labelColor || ramp[i % ramp.length]);

    slide.addShape("roundRect", {
      x: sx, y: startY, w: secW, h: availH,
      rectRadius: 0.06,
      fill: { color: bgColor },
      line: { type: "none" },
      shadow: makeLightShadow(),
    });
    // Colored top strip keyed to priority
    slide.addShape("rect", {
      x: sx, y: startY, w: secW, h: 0.07,
      fill: { color: labelColor }, line: { type: "none" },
    });

    slide.addText((sec.label || "").toUpperCase(), {
      x: sx + 0.22, y: startY + 0.2, w: secW - 0.44, h: 0.34,
      fontFace: theme.headingFont,
      fontSize: 11.5,
      bold: true,
      color: labelColor,
      charSpacing: 1.5,
    });

    const items = sec.items || [];
    let ty = startY + 0.68;
    const startNum = sec.startNum || 1;

    for (let j = 0; j < items.length; j++) {
      const numLabel = sec.numbered ? String(startNum + j) + ".  " : "";
      const remaining = availH - (ty - startY) - 0.12;
      if (remaining < 0.3) break;

      slide.addText(numLabel + String(items[j]), {
        x: sx + 0.22, y: ty, w: secW - 0.44, h: Math.min(itemH, remaining),
        fontFace: theme.bodyFont,
        fontSize: 11.5,
        color: theme.colors.textDark,
        bullet: !sec.numbered ? { code: "2022", indent: 10 } : false,
        valign: "top",
      });
      ty += itemH;
    }
  }

  if (data.footer) {
    slide.addText(data.footer, {
      x: MARGIN, y: SLIDE_H - 0.4, w: CONTENT_W, h: 0.28,
      fontFace: theme.bodyFont,
      fontSize: 8,
      color: theme.colors.textLight,
      italic: true,
    });
  }
}

async function buildActionTableSlide(pptx, slide, theme, data) {
  setBg(slide, "FFFFFF");
  addAccentBar(slide, theme, "top");

  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  const headers = data.headers || ["Action", "Owner", "Deadline"];
  const rows = data.rows || [];
  // Give the action column real width instead of equal splits
  let colWidths = data.colWidths || null;
  if (!colWidths && headers.length === 3) {
    colWidths = [CONTENT_W * 0.55, CONTENT_W * 0.23, CONTENT_W * 0.22];
  }

  const tableY = 1.2;
  addRichTable(slide, theme, headers, rows, colWidths, MARGIN, tableY, {
    headerBg: theme.colors.dark,
  });

  const takeaway = data.takeaway || data.insight;
  if (takeaway) {
    const bandY = Math.min(SLIDE_H - 1.0, tableY + 0.5 * (rows.length + 1) + 0.35);
    addInsightBox(slide, theme, takeaway, MARGIN, bandY, CONTENT_W);
  }

  if (data.footer) {
    slide.addText(data.footer, {
      x: MARGIN, y: SLIDE_H - 0.35, w: CONTENT_W, h: 0.25,
      fontFace: theme.bodyFont,
      fontSize: 8,
      color: theme.colors.textLight,
      italic: true,
      align: "right",
    });
  }
}

async function buildImageSlide(pptx, slide, theme, data) {
  const bg = data.background === "light" ? "FFFFFF" : theme.colors.dark;
  setBg(slide, bg);
  addAccentBar(slide, theme, "top");

  const titleColor = data.background === "light" ? theme.colors.dark : "FFFFFF";

  if (data.title) {
    slide.addText(data.title, {
      x: MARGIN, y: 0.18, w: CONTENT_W, h: 0.4,
      fontFace: theme.headingFont,
      fontSize: 14,
      bold: true,
      color: titleColor,
      charSpacing: 1,
    });
  }

  const imgY = data.title ? 0.68 : 0.15;
  const imgH = data.caption ? SLIDE_H - imgY - 0.45 : SLIDE_H - imgY - 0.15;

  // Multi-image layout: data.images array with per-image positioning
  if (Array.isArray(data.images) && data.images.length > 0) {
    for (const img of data.images) {
      const imgOpts = {
        x: img.x !== undefined ? img.x : MARGIN,
        y: img.y !== undefined ? img.y : imgY,
        w: img.w !== undefined ? img.w : CONTENT_W,
        h: img.h !== undefined ? img.h : imgH,
        sizing: { type: img.sizing || "contain" },
      };
      if (img.rounding) imgOpts.rounding = true;
      if (img.path && fs.existsSync(img.path)) {
        imgOpts.path = img.path;
        slide.addImage(imgOpts);
      } else if (img.url) {
        imgOpts.path = img.url;
        slide.addImage(imgOpts);
      } else if (img.data) {
        imgOpts.data = img.data.startsWith("data:") ? img.data : "data:" + img.data;
        slide.addImage(imgOpts);
      }
    }
  } else if (data.videoUrl || data.videoDriveUrl) {
    // Video: thumbnail + hyperlink approach (Drive-compatible -- addMedia not reliable cross-viewer)
    const videoLink = data.videoDriveUrl || data.videoUrl;
    const thumbY = imgY;
    const thumbH = imgH;

    // Dark placeholder background
    slide.addShape("rect", {
      x: MARGIN + 0.5, y: thumbY, w: CONTENT_W - 1, h: thumbH,
      fill: { color: theme.colors.dark },
      shadow: makeCardShadow(),
      hyperlink: { url: videoLink },
    });

    // Overlay thumbnail image if provided
    if (data.thumbnailPath || data.thumbnailUrl) {
      const thumbSrc = data.thumbnailPath || data.thumbnailUrl;
      const thumbOpts = {
        x: MARGIN + 0.5, y: thumbY, w: CONTENT_W - 1, h: thumbH,
        sizing: { type: "cover", w: CONTENT_W - 1, h: thumbH },
        hyperlink: { url: videoLink },
      };
      if (data.thumbnailPath && fs.existsSync(data.thumbnailPath)) {
        thumbOpts.path = data.thumbnailPath;
      } else {
        thumbOpts.path = thumbSrc;
      }
      try { slide.addImage(thumbOpts); } catch (e) {
        process.stderr.write("WARNING: Could not add thumbnail: " + e.message + "\n");
      }
    }

    // Play button icon overlay
    const playIcon = await iconToBase64Png("FaPlayCircle", "FFFFFF", 256);
    if (playIcon) {
      const iconSize = Math.min(1.2, thumbH * 0.3);
      slide.addImage({
        data: playIcon,
        x: MARGIN + 0.5 + (CONTENT_W - 1) / 2 - iconSize / 2,
        y: thumbY + thumbH / 2 - iconSize / 2,
        w: iconSize, h: iconSize,
        hyperlink: { url: videoLink },
      });
    }

    // "Click to play" label
    slide.addText("Click to play video", {
      x: MARGIN + 0.5, y: thumbY + thumbH - 0.35, w: CONTENT_W - 1, h: 0.3,
      fontFace: theme.bodyFont, fontSize: 10, color: "CCCCCC",
      align: "center", italic: true,
    });
  } else {
    // Single-image: imagePath, imageUrl, or imageData
    const sizingType = data.sizing || "contain";
    const imgOpts = {
      x: data.x !== undefined ? data.x : MARGIN,
      y: data.y !== undefined ? data.y : imgY,
      w: data.w !== undefined ? data.w : CONTENT_W,
      h: data.h !== undefined ? data.h : imgH,
      sizing: { type: sizingType },
    };
    if (data.rounding) imgOpts.rounding = true;

    if (data.imagePath && fs.existsSync(data.imagePath)) {
      imgOpts.path = data.imagePath;
      slide.addImage(imgOpts);
    } else if (data.imageUrl) {
      imgOpts.path = data.imageUrl;
      slide.addImage(imgOpts);
    } else if (data.imageData) {
      imgOpts.data = data.imageData.startsWith("data:") ? data.imageData : "data:" + data.imageData;
      slide.addImage(imgOpts);
    }
  }

  if (data.caption) {
    slide.addText(data.caption, {
      x: MARGIN, y: SLIDE_H - 0.38, w: CONTENT_W, h: 0.28,
      fontFace: theme.bodyFont,
      fontSize: 9,
      color: "AAAACC",
      align: "center",
      italic: true,
    });
  }
}

async function buildClosingSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.dark);
  addAccentBar(slide, theme, "top");
  addAccentBar(slide, theme, "bottom");

  slide.addShape("rect", {
    x: SLIDE_W / 2 - 1.5, y: SLIDE_H / 2 - 0.03, w: 3, h: 0.06,
    fill: { color: theme.colors.accent },
  });

  slide.addText(data.title || "Thank You", {
    x: MARGIN, y: SLIDE_H / 2 - 1.1, w: CONTENT_W, h: 0.9,
    fontFace: theme.headingFont,
    fontSize: 38,
    bold: true,
    color: "FFFFFF",
    align: "center",
    valign: "bottom",
  });

  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: MARGIN, y: SLIDE_H / 2 + 0.18, w: CONTENT_W, h: 0.4,
      fontFace: theme.bodyFont,
      fontSize: 14,
      color: "AAAACC",
      align: "center",
    });
  }

  if (data.footer) {
    slide.addText(data.footer, {
      x: MARGIN, y: SLIDE_H - 0.45, w: CONTENT_W, h: 0.28,
      fontFace: theme.bodyFont,
      fontSize: 8,
      color: "666688",
      align: "center",
    });
  }
}

// ── Spec validator ────────────────────────────────────────────────────
function validateSpec(spec) {
  const warnings = [];

  // No theme (a named string theme like "midnight" is fully valid)
  const hasNamedTheme = typeof spec.theme === "string" ||
    (spec.theme && (spec.theme.name || spec.theme.colors || spec.theme.accent || spec.theme.dark || spec.theme.primary));
  if (!hasNamedTheme) {
    warnings.push("No theme specified. Use a named theme (midnight, clean, boardroom, forest, ember) or custom colors.");
  }

  // Check each slide
  const layouts = (spec.slides || []).map(function(s) { return s.layout; });

  // Layout variety
  const uniqueLayouts = new Set(layouts);
  if (uniqueLayouts.size < 3 && layouts.length > 4) {
    warnings.push("Only " + uniqueLayouts.size + " layout types used across " + layouts.length + " slides. Use 3+ for visual variety. Available: title, agenda, section, kpi, chart, content, two-column, table, dark-table, card-grid, two-box, numbered-cards, priority-list, action-table, quote, image, closing");
  }

  // Consecutive same layouts
  for (var i = 2; i < layouts.length; i++) {
    if (layouts[i] === layouts[i-1] && layouts[i] === layouts[i-2]) {
      warnings.push("Slides " + i + "-" + (i+2) + ": three consecutive \"" + layouts[i] + "\" slides. Vary layouts for visual interest.");
    }
  }

  // No title/closing
  if (!layouts.includes("title")) warnings.push("No 'title' slide. Every deck should start with a title.");
  if (!layouts.includes("closing")) warnings.push("No 'closing' slide. Every deck should end with a closing.");

  // Section dividers
  if (layouts.length > 8 && !layouts.includes("section")) {
    warnings.push(layouts.length + " slides with no section dividers. Add 'section' slides for navigation.");
  }

  // Per-slide checks
  (spec.slides || []).forEach(function(slide, idx) {
    var n = idx + 1;
    var d = slide.data || {};

    // Table column count
    if ((slide.layout === "table" || slide.layout === "dark-table" || slide.layout === "action-table") && d.headers && d.headers.length > 5) {
      warnings.push("Slide " + n + ": table has " + d.headers.length + " columns (max 5 recommended). Text will be tiny. Split into multiple slides.");
    }

    // KPI without icons
    if (slide.layout === "kpi" && d.kpis) {
      var noIcon = d.kpis.filter(function(k) { return !k.icon; });
      if (noIcon.length > 0) {
        warnings.push("Slide " + n + ": " + noIcon.length + " KPI cards have no icons. Add icon names (e.g., FaDollarSign, FaChartLine, FaShoppingCart).");
      }
    }

    // Emoji in titles
    var title = d.title || "";
    var emojiRegex = /[\u{1F300}-\u{1F9FF}\u{2600}-\u{26FF}\u{2700}-\u{27BF}\u{FE00}-\u{FE0F}\u{1F000}-\u{1F02F}\u{1F0A0}-\u{1F0FF}]/u;
    var emojiMatch = title.match(emojiRegex);
    if (emojiMatch) {
      warnings.push("Slide " + n + ": title contains emoji \"" + emojiMatch[0] + "\". Use the icon property instead for professional output.");
    }
  });

  if (warnings.length > 0) {
    process.stderr.write("\n[SPEC WARNINGS (" + warnings.length + ")]:\n");
    warnings.forEach(function(w, i) { process.stderr.write("  " + (i+1) + ". " + w + "\n"); });
    process.stderr.write("  Fix these issues for better output quality.\n\n");
  }

  return warnings;
}

// ── Layout dispatch ───────────────────────────────────────────────────
async function buildChartSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.white);
  addAccentBar(slide, theme, "top");
  await addSlideHeader(slide, theme, data.title || "", data.icon, data.iconColor);

  const rawType = (data.chartType || data.chart || "column").toLowerCase();
  const typeMap = { column: "bar", bar: "bar", line: "line", area: "area", pie: "pie", donut: "doughnut", doughnut: "doughnut", scatter: "scatter" };
  const pptType = typeMap[rawType] || "bar";
  const categories = data.categories || [];
  const seriesIn = data.series || [];
  const colors = (data.chartColors || theme.chartSeries).map(clean);

  const hasSide = Array.isArray(data.bullets) && data.bullets.length > 0;
  const chartX = MARGIN;
  const chartY = 1.25;
  const chartW = hasSide ? SLIDE_W * 0.6 : SLIDE_W - MARGIN * 2;
  const chartH = SLIDE_H - chartY - (data.source ? 1.0 : 0.7);

  if (!seriesIn.length || !categories.length) {
    slide.addText("(No chart data provided)", {
      x: chartX, y: chartY + chartH / 2 - 0.3, w: chartW, h: 0.6,
      align: "center", fontFace: theme.bodyFont, fontSize: 12, color: theme.colors.medGray,
    });
  } else if (pptType === "pie" || pptType === "doughnut") {
    slide.addChart(pptType, [{
      name: seriesIn[0].name || "Share", labels: categories, values: seriesIn[0].values || [],
    }], {
      x: chartX, y: chartY, w: chartW, h: chartH,
      chartColors: colors,
      holeSize: pptType === "doughnut" ? 55 : 0,
      showLegend: true, legendPos: "r", legendFontFace: theme.bodyFont,
      legendFontSize: 10, legendColor: theme.colors.textMed,
      showValue: false,
      dataLabelFontFace: theme.bodyFont, dataLabelFontSize: 9,
      dataLabelColor: theme.colors.textDark,
      showPercent: true,
    });
  } else {
    slide.addChart(pptType, seriesIn.map((s) => ({
      name: s.name || "Series", labels: categories, values: s.values || [],
    })), {
      x: chartX, y: chartY, w: chartW, h: chartH,
      chartColors: colors,
      barDir: rawType === "bar" ? "bar" : "col",
      barGrouping: data.stacked ? "stacked" : "clustered",
      barGapWidthPct: 40,
      lineSize: 2.5,
      lineSmooth: !!data.smooth,
      showLegend: seriesIn.length > 1, legendPos: "b",
      legendFontFace: theme.bodyFont, legendFontSize: 10, legendColor: theme.colors.textMed,
      catAxisLabelFontFace: theme.bodyFont, catAxisLabelFontSize: 9,
      catAxisLabelColor: theme.colors.medGray, catAxisLineShow: false,
      valAxisLabelFontFace: theme.bodyFont, valAxisLabelFontSize: 9,
      valAxisLabelColor: theme.colors.medGray, valAxisLineShow: false,
      valGridLine: { style: "solid", color: clean(theme.colors.lightGray), size: 0.5 },
      catGridLine: { style: "none" },
      showValue: !!data.showValues,
      dataLabelFontFace: theme.bodyFont, dataLabelFontSize: 8.5,
      dataLabelColor: theme.colors.textMed,
      valAxisLabelFormatCode: data.valueFormat ||
        (Math.max(...seriesIn.flatMap((s) => s.values || [0])) >= 10000 ? "$#,##0,\"K\"" : "#,##0"),
      valAxisMajorUnit: data.valAxisMajorUnit ||
        (() => {
          const mx = Math.max(...seriesIn.flatMap((s) => s.values || [0]));
          const rough = mx / 4;
          const mag = Math.pow(10, Math.floor(Math.log10(Math.max(rough, 1))));
          return Math.ceil(rough / mag) * mag;
        })(),
      chartArea: { fill: { color: clean(theme.colors.white) }, border: { none: true } },
      plotArea: { fill: { color: clean(theme.colors.white) }, border: { none: true } },
    });
  }

  if (hasSide) {
    const sideX = chartX + chartW + 0.4;
    const sideW = SLIDE_W - sideX - MARGIN;
    const bulletRuns = data.bullets.slice(0, 6).map((b) => ({
      text: String(b),
      options: { bullet: { code: "2022", indent: 12 }, paraSpaceAfter: 10, breakLine: true },
    }));
    if (data.sideTitle) {
      slide.addText(data.sideTitle, {
        x: sideX, y: chartY, w: sideW, h: 0.4,
        fontFace: theme.headingFont, fontSize: 13, bold: true, color: theme.colors.textDark,
      });
    }
    slide.addText(bulletRuns, {
      x: sideX, y: data.sideTitle ? chartY + 0.5 : chartY, w: sideW, h: chartH - 0.5,
      fontFace: theme.bodyFont, fontSize: 12, color: theme.colors.textMed,
      valign: "top",
    });
  }

  if (data.source) {
    slide.addText("Source: " + data.source, {
      x: MARGIN, y: SLIDE_H - 0.65, w: SLIDE_W - MARGIN * 2, h: 0.3,
      fontFace: theme.bodyFont, fontSize: 8.5, italic: true, color: theme.colors.textLight,
    });
  }
}

async function buildAgendaSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.white);
  addAccentBar(slide, theme, "top");
  await addSlideHeader(slide, theme, data.title || "Agenda", data.icon, data.iconColor);

  const items = (data.items || []).slice(0, 8).map((it) =>
    typeof it === "string" ? { title: it } : it);
  const twoCol = items.length > 4;
  const perCol = twoCol ? Math.ceil(items.length / 2) : items.length;
  const colW = twoCol ? (SLIDE_W - MARGIN * 2 - 0.6) / 2 : SLIDE_W - MARGIN * 2;
  const startY = 1.7;
  const rowH = Math.min(1.15, (SLIDE_H - startY - 0.5) / perCol);

  items.forEach((item, i) => {
    const col = twoCol ? Math.floor(i / perCol) : 0;
    const row = twoCol ? i % perCol : i;
    const x = MARGIN + col * (colW + 0.6);
    const y = startY + row * rowH;
    slide.addText(String(i + 1).padStart(2, "0"), {
      x, y, w: 0.85, h: rowH - 0.15,
      fontFace: theme.headingFont, fontSize: 26, bold: true,
      color: theme.colors.accent, valign: "top",
    });
    slide.addText(item.title || "", {
      x: x + 0.95, y: y + 0.03, w: colW - 0.95, h: 0.4,
      fontFace: theme.headingFont, fontSize: 15, bold: true,
      color: theme.colors.textDark, valign: "top",
    });
    if (item.subtitle) {
      slide.addText(item.subtitle, {
        x: x + 0.95, y: y + 0.42, w: colW - 0.95, h: rowH - 0.5,
        fontFace: theme.bodyFont, fontSize: 10.5, color: theme.colors.textMed, valign: "top",
      });
    }
  });
}

async function buildQuoteSlide(pptx, slide, theme, data) {
  setBg(slide, theme.colors.dark);
  slide.addText("“", {
    x: MARGIN, y: 0.5, w: 2.2, h: 2.0,
    fontFace: theme.headingFont, fontSize: 120, bold: true,
    color: theme.colors.accent,
  });
  slide.addText(data.quote || "", {
    x: SLIDE_W * 0.14, y: 2.1, w: SLIDE_W * 0.72, h: 3.0,
    fontFace: theme.headingFont, fontSize: Math.max(18, Math.min(28, 900 / Math.max(1, String(data.quote || "").length / 4))),
    italic: true, color: "FFFFFF", align: "center", valign: "middle",
  });
  const attribution = [data.attribution, data.role].filter(Boolean).join("  ·  ");
  if (attribution) {
    slide.addShape("rect", {
      x: SLIDE_W / 2 - 0.5, y: 5.45, w: 1.0, h: 0.03,
      fill: { color: clean(theme.colors.accent) }, line: { type: "none" },
    });
    slide.addText(attribution, {
      x: SLIDE_W * 0.2, y: 5.6, w: SLIDE_W * 0.6, h: 0.5,
      fontFace: theme.bodyFont, fontSize: 12, color: theme.colors.lightGray, align: "center",
    });
  }
}

const BUILDERS = {
  title:           buildTitleSlide,
  section:         buildSectionSlide,
  kpi:             buildKpiSlide,
  content:         buildContentSlide,
  "two-column":    buildTwoColumnSlide,
  table:           buildTableSlide,
  "dark-table":    buildDarkTableSlide,
  "card-grid":     buildCardGridSlide,
  "two-box":       buildTwoBoxSlide,
  "numbered-cards":buildNumberedCardsSlide,
  "priority-list": buildPriorityListSlide,
  "action-table":  buildActionTableSlide,
  image:           buildImageSlide,
  closing:         buildClosingSlide,
  chart:           buildChartSlide,
  agenda:          buildAgendaSlide,
  quote:           buildQuoteSlide,
};

// ── Main ──────────────────────────────────────────────────────────────
async function main() {
  const args = process.argv.slice(2);
  let specFile = null;
  let outputFile = null;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--spec" && args[i + 1])   { specFile  = args[i + 1]; i++; }
    if (args[i] === "--output" && args[i + 1]) { outputFile = args[i + 1]; i++; }
  }

  if (!specFile || !outputFile) {
    process.stderr.write("Usage: node index.js --spec <spec.json> --output <out.pptx>\n");
    process.exit(1);
  }

  if (!fs.existsSync(specFile)) {
    process.stderr.write("ERROR: Spec file not found: " + specFile + "\n");
    process.exit(1);
  }

  let spec;
  try {
    spec = JSON.parse(fs.readFileSync(specFile, "utf8"));
  } catch (e) {
    process.stderr.write("ERROR: Invalid JSON in spec file: " + e.message + "\n");
    process.exit(1);
  }

  const theme = buildTheme(spec);
  const pptx  = new PptxGenJS();

  pptx.layout = "LAYOUT_WIDE";  // 13.3 x 7.5 inches — keep in sync with SLIDE_W/SLIDE_H
  pptx.theme = { headFontFace: theme.headingFont, bodyFontFace: theme.bodyFont, lang: "en-US" };
  pptx.author  = "Hermes Rich Slide Builder";
  pptx.subject = spec.title || "Presentation";
  pptx.title   = spec.title || "Presentation";

  // Validate spec and emit warnings before building
  const specWarnings = validateSpec(spec);

  const SKIP_SLIDE_NUMBERS = new Set(["title", "section", "closing", "image"]);
  const slideSpecs = spec.slides || [];
  const builtSlides = [];

  for (const slideSpec of slideSpecs) {
    const layout  = (slideSpec.layout || "content").toLowerCase();
    const data    = slideSpec.data || {};
    const builder = BUILDERS[layout] || buildContentSlide;
    const slide   = pptx.addSlide();
    const notes   = slideSpec.notes || data.notes;
    if (notes) slide.addNotes(String(notes));
    builtSlides.push({ slide, layout });

    try {
      await builder(pptx, slide, theme, data);
    } catch (e) {
      process.stderr.write("WARNING: Error building slide '" + layout + "': " + e.message + "\n");
      // Continue with next slide rather than crashing entire build
    }
  }

  // Add subtle slide numbers to numbered slides (not title/section/closing/image)
  const slideNumColor = theme.colors.textLight || theme.colors.medGray;
  let slideNum = 0;
  for (const { slide, layout } of builtSlides) {
    if (!SKIP_SLIDE_NUMBERS.has(layout)) {
      slideNum++;
      slide.addText(String(slideNum), {
        x: SLIDE_W - MARGIN - 0.4,
        y: SLIDE_H - 0.28,
        w: 0.38,
        h: 0.2,
        fontFace: theme.bodyFont,
        fontSize: 7,
        color: slideNumColor,
        align: "right",
        valign: "bottom",
      });
    }
  }

  fs.mkdirSync(path.dirname(path.resolve(outputFile)), { recursive: true });
  await pptx.writeFile({ fileName: outputFile });
  process.stdout.write(JSON.stringify({ success: true, slides: slideSpecs.length, output: outputFile, specWarnings: specWarnings }) + "\n");
}

main().catch((e) => {
  process.stderr.write("FATAL: " + e.message + "\n" + (e.stack || "") + "\n");
  process.exit(1);
});
