/* =============================================================
   MACABACUS-STYLE EXCEL ADD-IN
   commands.js — All feature logic
   ============================================================= */

"use strict";

// ─── STATE ───────────────────────────────────────────────────
let internalClipboard = null;   // for Paste features
let paintbrushStyle   = null;   // for Paintbrush features

// ─── HELPERS ─────────────────────────────────────────────────

/** Wraps every action so errors don't silently swallow. */
function run(fn) {
  return async function (event) {
    try {
      await Excel.run(async (context) => fn(context));
    } catch (e) {
      console.error(e);
    } finally {
      event.completed();
    }
  };
}

/** Cycle to next item in array; wraps around. */
function nextIn(arr, current) {
  const i = arr.indexOf(current);
  return arr[(i < 0 ? 0 : i + 1) % arr.length];
}

// ─────────────────────────────────────────────────────────────
// MODELING
// ─────────────────────────────────────────────────────────────

const errorWrap = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("formulas");
  await ctx.sync();
  range.formulas = range.formulas.map(row =>
    row.map(f => {
      if (typeof f === "string" && f.startsWith("=") && !f.toUpperCase().startsWith("=IFERROR("))
        return `=IFERROR(${f.slice(1)},"")`;
      return f;
    })
  );
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// PASTE  (internal clipboard — works within the workbook)
// ─────────────────────────────────────────────────────────────

const pasteCopy = run(async (ctx) => {           // helper — called before paste actions
  const range = ctx.workbook.getSelectedRange();
  range.load(["values", "formulas", "numberFormat", "rowCount", "columnCount"]);
  await ctx.sync();
  internalClipboard = {
    values:       range.values,
    formulas:     range.formulas,
    numberFormat: range.numberFormat,
    rowCount:     range.rowCount,
    columnCount:  range.columnCount,
  };
});

const pasteInsert = run(async (ctx) => {
  if (!internalClipboard) return;
  const target = ctx.workbook.getSelectedRange();
  target.load(["rowIndex", "columnIndex"]);
  await ctx.sync();
  const dest = ctx.workbook.getActiveWorksheet()
    .getRangeByIndexes(target.rowIndex, target.columnIndex, internalClipboard.rowCount, internalClipboard.columnCount);
  dest.values       = internalClipboard.values;
  dest.numberFormat = internalClipboard.numberFormat;
  await ctx.sync();
});

const pasteDuplicate = run(async (ctx) => {
  if (!internalClipboard) return;
  const target = ctx.workbook.getSelectedRange();
  target.load(["rowIndex", "columnIndex"]);
  await ctx.sync();
  // Duplicate: paste values AND formulas
  const dest = ctx.workbook.getActiveWorksheet()
    .getRangeByIndexes(target.rowIndex, target.columnIndex, internalClipboard.rowCount, internalClipboard.columnCount);
  dest.formulas     = internalClipboard.formulas;
  dest.numberFormat = internalClipboard.numberFormat;
  await ctx.sync();
});

const pasteTranspose = run(async (ctx) => {
  if (!internalClipboard) return;
  const { values, numberFormat, rowCount, columnCount } = internalClipboard;

  const tValues = Array.from({ length: columnCount }, (_, c) =>
    Array.from({ length: rowCount }, (_, r) => values[r][c])
  );
  const tFormat = Array.from({ length: columnCount }, (_, c) =>
    Array.from({ length: rowCount }, (_, r) => numberFormat[r][c])
  );

  const target = ctx.workbook.getSelectedRange();
  target.load(["rowIndex", "columnIndex"]);
  await ctx.sync();
  const dest = ctx.workbook.getActiveWorksheet()
    .getRangeByIndexes(target.rowIndex, target.columnIndex, columnCount, rowCount);
  dest.values       = tValues;
  dest.numberFormat = tFormat;
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// VIEW & NAVIGATE
// ─────────────────────────────────────────────────────────────

const toggleGridlines = run(async (ctx) => {
  const sheet = ctx.workbook.getActiveWorksheet();
  sheet.load("showGridlines");
  await ctx.sync();
  sheet.showGridlines = !sheet.showGridlines;
  await ctx.sync();
});

// Zoom: Office JS exposes sheet view zoom in API set 1.10+
const zoomIn = run(async (ctx) => {
  const sheet = ctx.workbook.getActiveWorksheet();
  const view  = sheet.view;
  view.load("zoom");
  await ctx.sync();
  view.zoom = Math.min(400, (view.zoom || 100) + 10);
  await ctx.sync();
});

const zoomOut = run(async (ctx) => {
  const sheet = ctx.workbook.getActiveWorksheet();
  const view  = sheet.view;
  view.load("zoom");
  await ctx.sync();
  view.zoom = Math.max(10, (view.zoom || 100) - 10);
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// ROWS & COLUMNS
// ─────────────────────────────────────────────────────────────

const ROW_HEIGHTS = [12, 15, 18, 20, 25, 30, 40];
const COL_WIDTHS  = [6, 8, 10, 12, 15, 20, 25, 30];

const rowHeightCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("rowHeight");
  await ctx.sync();
  const next = nextIn(ROW_HEIGHTS, ROW_HEIGHTS.find(h => Math.abs(h - range.rowHeight) < 2) ?? -1);
  range.rowHeight = next || ROW_HEIGHTS[0];
  await ctx.sync();
});

const colWidthCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("columnWidth");
  await ctx.sync();
  const next = nextIn(COL_WIDTHS, COL_WIDTHS.find(w => Math.abs(w - range.columnWidth) < 2) ?? -1);
  range.columnWidth = next || COL_WIDTHS[0];
  await ctx.sync();
});

const groupRow      = run(async (ctx) => { ctx.workbook.getSelectedRange().group(Excel.GroupOption.byRows);    await ctx.sync(); });
const groupColumn   = run(async (ctx) => { ctx.workbook.getSelectedRange().group(Excel.GroupOption.byColumns); await ctx.sync(); });
const ungroupRow    = run(async (ctx) => { ctx.workbook.getSelectedRange().ungroup(Excel.GroupOption.byRows);    await ctx.sync(); });
const ungroupColumn = run(async (ctx) => { ctx.workbook.getSelectedRange().ungroup(Excel.GroupOption.byColumns); await ctx.sync(); });

const expandAllRows     = run(async (ctx) => { ctx.workbook.getActiveWorksheet().showOutlineLevels(8, undefined); await ctx.sync(); });
const collapseAllRows   = run(async (ctx) => { ctx.workbook.getActiveWorksheet().showOutlineLevels(1, undefined); await ctx.sync(); });
const expandAllColumns  = run(async (ctx) => { ctx.workbook.getActiveWorksheet().showOutlineLevels(undefined, 8); await ctx.sync(); });
const collapseAllColumns= run(async (ctx) => { ctx.workbook.getActiveWorksheet().showOutlineLevels(undefined, 1); await ctx.sync(); });

// ─────────────────────────────────────────────────────────────
// NUMBERS — Format cycles
// ─────────────────────────────────────────────────────────────

const FORMATS = {
  general:  ["#,##0", "#,##0.0", "#,##0.00", "#,##0.000"],
  date:     ["d-mmm-yy", "mmm-yy", "dd/mm/yyyy", "mmmm d, yyyy"],
  currency: ["$#,##0", "$#,##0.0", "$#,##0.00", "($#,##0)", "($#,##0.0)"],
  percent:  ["0%", "0.0%", "0.00%"],
  multiple: ['0.0"x"', '0.00"x"', '0.000"x"'],
  binary:   ['"Yes";;"No"', '"✓";;"✗"', '1;;0'],
};

function makeFormatCycler(formats) {
  return run(async (ctx) => {
    const range = ctx.workbook.getSelectedRange();
    range.load("numberFormat");
    await ctx.sync();
    const current = range.numberFormat[0][0];
    const next    = nextIn(formats, current) || formats[0];
    range.numberFormat = range.numberFormat.map(row => row.map(() => next));
    await ctx.sync();
  });
}

const generalNumberCycle = makeFormatCycler(FORMATS.general);
const dateCycle          = makeFormatCycler(FORMATS.date);
const currencyCycle      = makeFormatCycler(FORMATS.currency);
const percentCycle       = makeFormatCycler(FORMATS.percent);
const multipleCycle      = makeFormatCycler(FORMATS.multiple);
const binaryCycle        = makeFormatCycler(FORMATS.binary);

const increaseDecimals = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("numberFormat");
  await ctx.sync();
  range.numberFormat = range.numberFormat.map(row =>
    row.map(f => {
      if (!f || f === "General") return "0.0";
      const m = f.match(/(\.0*)/);
      return m ? f.replace(m[0], m[0] + "0") : f.replace(/(0)(?=[^0]|$)/, "0.0");
    })
  );
  await ctx.sync();
});

const decreaseDecimals = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("numberFormat");
  await ctx.sync();
  range.numberFormat = range.numberFormat.map(row =>
    row.map(f => {
      if (!f || f === "General") return "0";
      return f.replace(/(\.0+)/, m => (m.length > 2 ? m.slice(0, -1) : ""));
    })
  );
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// COLORS
// ─────────────────────────────────────────────────────────────

const FONT_COLORS   = ["#000000", "#0070C0", "#FF0000", "#00B050", "#7030A0", "#FF6600", "#FFFFFF"];
const FILL_COLORS   = ["#FFFFFF", "#F2F2F2", "#DEEAF1", "#BDD7EE", "#9DC3E6", "#2E75B6", "#1F3864", "#000000"];
const BORDER_COLORS = ["#000000", "#0070C0", "#808080", "#BFBFBF", "#FF0000", "#00B050"];

const blueBlackToggle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("color");
  await ctx.sync();
  const c = (range.format.font.color || "").toUpperCase();
  range.format.font.color = (c === "#0070C0" || c === "#0000FF") ? "#000000" : "#0070C0";
  await ctx.sync();
});

const fontColorCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("color");
  await ctx.sync();
  range.format.font.color = nextIn(FONT_COLORS, (range.format.font.color || "#000000").toUpperCase()) || FONT_COLORS[0];
  await ctx.sync();
});

const fillColorCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.fill.load("color");
  await ctx.sync();
  range.format.fill.color = nextIn(FILL_COLORS, (range.format.fill.color || "#FFFFFF").toUpperCase()) || FILL_COLORS[0];
  await ctx.sync();
});

const borderColorCycle = run(async (ctx) => {
  const range  = ctx.workbook.getSelectedRange();
  const edges  = ["edgeTop", "edgeBottom", "edgeLeft", "edgeRight"];
  const borders = edges.map(e => range.format.borders.getItem(Excel.BorderIndex[e]));
  borders.forEach(b => b.load("color"));
  await ctx.sync();
  const next = nextIn(BORDER_COLORS, (borders[0].color || "#000000").toUpperCase()) || BORDER_COLORS[0];
  borders.forEach(b => b.color = next);
  await ctx.sync();
});

// AutoColor: blue = hardcoded value, black = formula, green = cross-sheet link
async function _autoColorRange(range, ctx) {
  range.load(["formulas", "rowCount", "columnCount", "address"]);
  await ctx.sync();
  for (let r = 0; r < range.rowCount; r++) {
    for (let c = 0; c < range.columnCount; c++) {
      const f    = range.formulas[r][c];
      const cell = range.getCell(r, c);
      if (typeof f === "string" && f.startsWith("=")) {
        cell.format.font.color = f.includes("!") ? "#00B050" : "#000000";
      } else {
        cell.format.font.color = "#0070C0";
      }
    }
  }
  await ctx.sync();
}

const autoColorSelection = run(async (ctx) => {
  await _autoColorRange(ctx.workbook.getSelectedRange(), ctx);
});

const autoColorSheet = run(async (ctx) => {
  await _autoColorRange(ctx.workbook.getActiveWorksheet().getUsedRange(), ctx);
});

const autoColorWorkbook = run(async (ctx) => {
  const sheets = ctx.workbook.worksheets;
  sheets.load("items");
  await ctx.sync();
  for (const sheet of sheets.items) {
    await _autoColorRange(sheet.getUsedRange(), ctx);
  }
});

// ─────────────────────────────────────────────────────────────
// ALIGNMENT
// ─────────────────────────────────────────────────────────────

const H_ALIGNMENTS = [
  Excel.HorizontalAlignment.left,
  Excel.HorizontalAlignment.center,
  Excel.HorizontalAlignment.right,
  Excel.HorizontalAlignment.fill,
];

const horizontalCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.load("horizontalAlignment");
  await ctx.sync();
  range.format.horizontalAlignment = nextIn(H_ALIGNMENTS, range.format.horizontalAlignment) || H_ALIGNMENTS[0];
  await ctx.sync();
});

const leftIndentCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.load("indentLevel");
  await ctx.sync();
  range.format.indentLevel = ((range.format.indentLevel || 0) + 1) % 6;
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// BORDERS
// ─────────────────────────────────────────────────────────────

const BORDER_WEIGHTS = [
  Excel.BorderWeight.thin,
  Excel.BorderWeight.medium,
  Excel.BorderWeight.thick,
];

function makeBorderCycler(edge) {
  return run(async (ctx) => {
    const range  = ctx.workbook.getSelectedRange();
    const border = range.format.borders.getItem(edge);
    border.load(["style", "weight"]);
    await ctx.sync();

    if (border.style === Excel.BorderLineStyle.none || !border.style) {
      border.style  = Excel.BorderLineStyle.continuous;
      border.weight = Excel.BorderWeight.thin;
    } else {
      const i = BORDER_WEIGHTS.indexOf(border.weight);
      if (i >= BORDER_WEIGHTS.length - 1) {
        border.style = Excel.BorderLineStyle.none;
      } else {
        border.weight = BORDER_WEIGHTS[i + 1];
      }
    }
    await ctx.sync();
  });
}

const bottomBorderCycle = makeBorderCycler(Excel.BorderIndex.edgeBottom);
const leftBorderCycle   = makeBorderCycler(Excel.BorderIndex.edgeLeft);
const rightBorderCycle  = makeBorderCycler(Excel.BorderIndex.edgeRight);

const outsideBorderCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  const edges = ["edgeTop", "edgeBottom", "edgeLeft", "edgeRight"];
  const borders = edges.map(e => range.format.borders.getItem(Excel.BorderIndex[e]));
  borders.forEach(b => b.load(["style", "weight"]));
  await ctx.sync();

  const first = borders[0];
  borders.forEach(b => {
    if (first.style === Excel.BorderLineStyle.none || !first.style) {
      b.style  = Excel.BorderLineStyle.continuous;
      b.weight = Excel.BorderWeight.thin;
    } else {
      const i = BORDER_WEIGHTS.indexOf(first.weight);
      if (i >= BORDER_WEIGHTS.length - 1) {
        b.style = Excel.BorderLineStyle.none;
      } else {
        b.weight = BORDER_WEIGHTS[i + 1];
      }
    }
  });
  await ctx.sync();
});

const noBorder = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  ["edgeTop", "edgeBottom", "edgeLeft", "edgeRight", "insideHorizontal", "insideVertical"].forEach(e => {
    range.format.borders.getItem(Excel.BorderIndex[e]).style = Excel.BorderLineStyle.none;
  });
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// FONTS
// ─────────────────────────────────────────────────────────────

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

const fontSizeCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("size");
  await ctx.sync();
  const cur  = range.format.font.size || 11;
  const snap = FONT_SIZES.find(s => s >= cur) || FONT_SIZES[0];
  range.format.font.size = nextIn(FONT_SIZES, snap) || FONT_SIZES[0];
  await ctx.sync();
});

const increaseFont = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("size");
  await ctx.sync();
  range.format.font.size = (range.format.font.size || 11) + 1;
  await ctx.sync();
});

const decreaseFont = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("size");
  await ctx.sync();
  range.format.font.size = Math.max(6, (range.format.font.size || 11) - 1);
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// PAINTBRUSH
// ─────────────────────────────────────────────────────────────

const capturePaintbrush = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  const EDGES = ["edgeTop", "edgeBottom", "edgeLeft", "edgeRight"];

  range.format.font.load(["bold","italic","underline","color","size","name","strikethrough"]);
  range.format.fill.load("color");
  range.format.load(["horizontalAlignment","verticalAlignment","wrapText","indentLevel"]);
  range.load("numberFormat");

  const borderObjs = EDGES.map(e => {
    const b = range.format.borders.getItem(Excel.BorderIndex[e]);
    b.load(["style","weight","color"]);
    return b;
  });

  await ctx.sync();

  paintbrushStyle = {
    font: {
      bold:          range.format.font.bold,
      italic:        range.format.font.italic,
      underline:     range.format.font.underline,
      color:         range.format.font.color,
      size:          range.format.font.size,
      name:          range.format.font.name,
      strikethrough: range.format.font.strikethrough,
    },
    fill:        { color: range.format.fill.color },
    alignment: {
      horizontalAlignment: range.format.horizontalAlignment,
      verticalAlignment:   range.format.verticalAlignment,
      wrapText:            range.format.wrapText,
      indentLevel:         range.format.indentLevel,
    },
    numberFormat: range.numberFormat[0][0],
    borders: Object.fromEntries(EDGES.map((e, i) => [e, {
      style:  borderObjs[i].style,
      weight: borderObjs[i].weight,
      color:  borderObjs[i].color,
    }])),
  };
});

const applyPaintbrush = run(async (ctx) => {
  if (!paintbrushStyle) return;
  const range = ctx.workbook.getSelectedRange();
  range.load(["rowCount","columnCount"]);
  await ctx.sync();

  const { font, fill, alignment, numberFormat, borders } = paintbrushStyle;

  Object.assign(range.format.font, font);
  range.format.fill.color = fill.color;
  Object.assign(range.format, alignment);
  range.numberFormat = Array(range.rowCount).fill(Array(range.columnCount).fill(numberFormat));

  Object.entries(borders).forEach(([e, s]) => {
    const b = range.format.borders.getItem(Excel.BorderIndex[e]);
    b.style = s.style;
    if (s.style !== Excel.BorderLineStyle.none) {
      b.weight = s.weight;
      b.color  = s.color;
    }
  });

  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// OTHER FORMATTING
// ─────────────────────────────────────────────────────────────

const UNDERLINE_STYLES = [
  Excel.RangeUnderlineStyle.none,
  Excel.RangeUnderlineStyle.single,
  Excel.RangeUnderlineStyle.double,
  Excel.RangeUnderlineStyle.singleAccountant,
  Excel.RangeUnderlineStyle.doubleAccountant,
];

const underlineCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.font.load("underline");
  await ctx.sync();
  range.format.font.underline = nextIn(UNDERLINE_STYLES, range.format.font.underline) || UNDERLINE_STYLES[1];
  await ctx.sync();
});

const wrapTextToggle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.load("wrapText");
  await ctx.sync();
  range.format.wrapText = !range.format.wrapText;
  await ctx.sync();
});

// Leader dots — classic finance format: right-align text with dot fill
const LEADER_FMT = '_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ ';
const leaderDots = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("numberFormat");
  await ctx.sync();
  const isLeader = range.numberFormat[0][0] === LEADER_FMT;
  range.numberFormat = range.numberFormat.map(row => row.map(() => isLeader ? "General" : LEADER_FMT));
  await ctx.sync();
});

// Footnote cycle: appends (1)…(5) then removes
const footnoteCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("values");
  await ctx.sync();
  range.values = range.values.map(row =>
    row.map(cell => {
      const s  = String(cell);
      const m  = s.match(/ \((\d)\)$/);
      if (!m)  return s + " (1)";
      const n  = parseInt(m[1]);
      return n >= 5 ? s.replace(/ \(\d\)$/, "") : s.replace(/ \(\d\)$/, ` (${n + 1})`);
    })
  );
  await ctx.sync();
});

const footnoteToggle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.load("values");
  await ctx.sync();
  range.values = range.values.map(row =>
    row.map(cell => {
      const s = String(cell);
      return s.match(/ \(\d\)$/) ? s.replace(/ \(\d\)$/, "") : s + " (1)";
    })
  );
  await ctx.sync();
});

// List cycle — indent level used as list depth
const listCycle = run(async (ctx) => {
  const range = ctx.workbook.getSelectedRange();
  range.format.load("indentLevel");
  await ctx.sync();
  range.format.indentLevel = ((range.format.indentLevel || 0) + 1) % 5;
  await ctx.sync();
});

// ─────────────────────────────────────────────────────────────
// OFFICE JS INIT — Register all action IDs
// ─────────────────────────────────────────────────────────────

const ACTION_MAP = {
  errorWrap,
  pasteCopy, pasteInsert, pasteDuplicate, pasteTranspose,
  toggleGridlines, zoomIn, zoomOut,
  rowHeightCycle, colWidthCycle,
  groupRow, groupColumn, ungroupRow, ungroupColumn,
  expandAllRows, collapseAllRows, expandAllColumns, collapseAllColumns,
  generalNumberCycle, dateCycle, currencyCycle, percentCycle, multipleCycle, binaryCycle,
  increaseDecimals, decreaseDecimals,
  blueBlackToggle, fontColorCycle, fillColorCycle, borderColorCycle,
  autoColorSelection, autoColorSheet, autoColorWorkbook,
  horizontalCycle, leftIndentCycle,
  bottomBorderCycle, leftBorderCycle, rightBorderCycle, outsideBorderCycle, noBorder,
  fontSizeCycle, increaseFont, decreaseFont,
  capturePaintbrush, applyPaintbrush,
  underlineCycle, wrapTextToggle, leaderDots,
  footnoteCycle, footnoteToggle, listCycle,
};

Office.onReady(() => {
  Object.entries(ACTION_MAP).forEach(([id, fn]) =>
    Office.actions.associate(id, fn)
  );
});
