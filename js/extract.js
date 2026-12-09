// Tabxel — DOM extraction layer.
//
// Walks an HTMLTableElement into the plain `Sheet` payload the wasm core expects.
// Styling baseline comes from getComputedStyle(); `data-*` attributes override it.
// Nested <table>s are hoisted into their own sheets via the `onNested` callback.

const DEFAULT_FONT_COLOR = '#000000';

/** Convert "rgb(r,g,b)" / "rgba(r,g,b,a)" to "#RRGGBB". Returns null if transparent. */
function rgbToHex(value) {
  if (!value) return null;
  const m = value.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)/i);
  if (!m) return null;
  const a = m[4] === undefined ? 1 : parseFloat(m[4]);
  if (a === 0) return null; // fully transparent — treat as "no fill"
  const hex = (n) => Number(n).toString(16).padStart(2, '0');
  return `#${hex(m[1])}${hex(m[2])}${hex(m[3])}`.toUpperCase();
}

/**
 * Resolve the effective background for a cell. `background-color` does not inherit
 * in CSS, so a fill set on the `<tr>`, section, or `<table>` (e.g.
 * `table.class thead tr { ... }`) leaves the cell itself transparent even though the
 * row color shows through. Walk ancestors up to (and including) the table and return
 * the nearest non-transparent background — matching what the user sees. Stops at the
 * table so the page/body background is never pulled in.
 */
function effectiveBg(cell) {
  let el = cell;
  while (el && el.nodeType === 1 /* Element */) {
    const hex = rgbToHex(getComputedStyle(el).backgroundColor);
    if (hex) return hex;
    if (el.tagName === 'TABLE') break;
    el = el.parentElement;
  }
  return null;
}

/** Approximate Excel column width (character units) from a pixel width. */
function pxToExcelWidth(px) {
  if (!px || px <= 0) return undefined;
  // Calibri 11 ≈ 7px per character + ~5px cell padding.
  return Math.max(1, Math.round(((px - 5) / 7) * 100) / 100);
}

/** Does this computed style describe a visible border on any side? */
function hasBorder(cs) {
  const sides = ['Top', 'Right', 'Bottom', 'Left'];
  return sides.some((s) => {
    const style = cs.getPropertyValue(`border-${s.toLowerCase()}-style`);
    const width = parseFloat(cs.getPropertyValue(`border-${s.toLowerCase()}-width`)) || 0;
    return style && style !== 'none' && width > 0;
  });
}

function normalizeAlign(value) {
  switch ((value || '').toLowerCase()) {
    case 'center':
      return 'center';
    case 'right':
    case 'end':
      return 'right';
    case 'left':
    case 'start':
      return 'left';
    default:
      return undefined;
  }
}

/** Build the Style object for a cell: computed CSS baseline, then data-* overrides. */
function styleFor(cell) {
  const cs = getComputedStyle(cell);
  const style = {};

  const bg = effectiveBg(cell);
  if (bg) style.bg = bg;

  const color = rgbToHex(cs.color);
  if (color && color !== DEFAULT_FONT_COLOR) style.font_color = color;

  const weight = parseInt(cs.fontWeight, 10);
  if (cs.fontWeight === 'bold' || (weight && weight >= 600)) style.bold = true;
  if (cs.fontStyle && cs.fontStyle.includes('italic')) style.italic = true;

  const align = normalizeAlign(cs.textAlign);
  if (align) style.align = align;

  const valign = { top: 'top', middle: 'middle', bottom: 'bottom' }[cs.verticalAlign];
  if (valign) style.valign = valign;

  if (hasBorder(cs)) style.border = true;

  // --- data-* overrides -----------------------------------------------------
  const d = cell.dataset;
  if (d.bg) style.bg = d.bg;
  if (d.color) style.font_color = d.color;
  if (d.bold !== undefined) style.bold = d.bold !== 'false';
  if (d.italic !== undefined) style.italic = d.italic !== 'false';
  if (d.align) style.align = normalizeAlign(d.align) || style.align;
  if (d.numberFormat) style.num_format = d.numberFormat;

  return style;
}

const NUMERIC_RE = /^-?\$?\s*[\d,]*\.?\d+%?$/;

/** Decide the typed CellValue for a cell given its text and data-* hints. */
function valueFor(cell, text) {
  const d = cell.dataset;
  if (d.formula !== undefined) {
    const f = d.formula.startsWith('=') ? d.formula : `=${d.formula}`;
    return { kind: 'formula', v: f };
  }
  const raw = d.value !== undefined ? d.value : text;
  const type = d.type;

  if (type === 'number' || (type === undefined && raw !== '' && NUMERIC_RE.test(raw.trim()))) {
    const n = parseFloat(String(raw).replace(/[$,%\s]/g, ''));
    if (!Number.isNaN(n)) return { kind: 'number', v: n };
  }
  if (type === 'bool') {
    return { kind: 'bool', v: /^(true|yes|1)$/i.test(raw.trim()) };
  }
  if (raw === '' || raw == null) return { kind: 'blank' };
  return { kind: 'text', v: String(raw) };
}

/** Text content of a cell, ignoring any nested <table>. */
function cellText(cell) {
  const nested = cell.querySelector('table');
  if (!nested) return cell.textContent.trim();
  const clone = cell.cloneNode(true);
  clone.querySelectorAll('table').forEach((t) => t.remove());
  return clone.textContent.trim();
}

/** Excel's hard limit on characters in a single cell. */
export const EXCEL_MAX_CELL_CHARS = 32767;

/**
 * Split `text` into chunks of at most `limit` UTF-16 code units, never splitting a
 * surrogate pair (so each chunk is valid Unicode and fits Excel's per-cell limit).
 */
function chunkText(text, limit) {
  const chunks = [];
  let i = 0;
  while (i < text.length) {
    let end = Math.min(i + limit, text.length);
    // Don't cut between a high and low surrogate.
    if (end < text.length && end > i + 1) {
      const code = text.charCodeAt(end - 1);
      if (code >= 0xd800 && code <= 0xdbff) end--;
    }
    chunks.push(text.slice(i, end));
    i = end;
  }
  return chunks;
}

/**
 * Spilling mode: any text cell longer than `threshold` is split into consecutive
 * chunks written into the columns to its right. To make room, extra columns are
 * inserted right after each spilling column and every column to the right of it is
 * shifted over, so no other data is overwritten.
 *
 * - The inserted columns copy the source column's width/number format.
 * - Header cells (and already-merged cells) over a spilled column are widened to
 *   cover the inserted columns, so the header still reads as one column.
 * - Ordinary single data cells in a spilled column stay in its first sub-column
 *   (no extra merges, so sorting/filtering keep working).
 *
 * Mutates and returns `sheet`.
 */
function applySpill(sheet, headerRows, threshold) {
  const limit = Math.max(1, Math.min(EXCEL_MAX_CELL_CHARS, Math.floor(threshold)));

  // Pass 1: how many extra columns does each original column need?
  const extra = new Array(sheet.cols.length).fill(0);
  const chunksOf = new Map();
  for (const cell of sheet.cells) {
    if (cell.value.kind !== 'text' || cell.value.v.length <= limit) continue;
    const chunks = chunkText(cell.value.v, limit);
    chunksOf.set(cell, chunks);
    extra[cell.col] = Math.max(extra[cell.col] || 0, chunks.length - 1);
  }
  if (chunksOf.size === 0) return sheet;

  // newStart[c]: where original column c begins after the shift.
  const newStart = [];
  let offset = 0;
  for (let c = 0; c < extra.length; c++) {
    newStart[c] = c + offset;
    offset += extra[c] || 0;
  }
  const lastOf = (c) => newStart[c] + (extra[c] || 0); // last sub-column of c

  const cells = [];
  for (const cell of sheet.cells) {
    const first = cell.col;
    const last = cell.col + cell.col_span - 1;
    const chunks = chunksOf.get(cell);

    if (chunks) {
      // One chunk per column; the last chunk also covers anything the original
      // cell spanned beyond its first column.
      const start = newStart[first];
      chunks.forEach((v, k) => {
        const col = start + k;
        const end = k === chunks.length - 1 ? Math.max(col, lastOf(last)) : col;
        cells.push({
          ...cell,
          col,
          col_span: end - col + 1,
          value: { kind: 'text', v },
          link: k === 0 ? cell.link : null,
        });
      });
      continue;
    }

    const widen = cell.row < headerRows || cell.col_span > 1;
    const col = newStart[first];
    const end = widen ? lastOf(last) : newStart[last];
    cells.push({ ...cell, col, col_span: end - col + 1 });
  }

  const cols = [];
  sheet.cols.forEach((spec, c) => {
    for (let k = 0; k <= (extra[c] || 0); k++) cols.push({ ...spec });
  });

  sheet.cells = cells;
  sheet.cols = cols;
  if (sheet.autofilter) {
    const [r1, , r2] = sheet.autofilter;
    sheet.autofilter = [r1, 0, r2, cols.length - 1];
  }
  return sheet;
}

/**
 * Extract one table into a sheet payload.
 * @param {HTMLTableElement} table
 * @param {string} sheetName  final (already-unique) sheet name
 * @param {(nestedEl: HTMLTableElement, suggestedName: string) => string} onNested
 *        called for each nested table; returns the internal link target to store.
 * @param {{ spill?: boolean, spillThreshold?: number }} [options]
 */
export function extractTable(table, sheetName, onNested, options = {}) {
  const rows = Array.from(table.rows); // render order across thead/tbody/tfoot
  const occupied = new Set();
  const key = (r, c) => `${r}:${c}`;
  const cells = [];
  let maxCol = 0;
  let nestedCount = 0;

  rows.forEach((tr, r) => {
    let c = 0;
    for (const el of Array.from(tr.cells)) {
      while (occupied.has(key(r, c))) c++;
      const colSpan = el.colSpan || 1;
      const rowSpan = el.rowSpan || 1;

      // Reserve the covered grid region.
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          occupied.add(key(r + dr, c + dc));
        }
      }

      const text = cellText(el);
      const style = styleFor(el);
      let value = valueFor(el, text);
      let link = null;

      const nested = el.querySelector('table');
      if (nested && onNested) {
        const base =
          nested.dataset.sheetName ||
          nested.getAttribute('aria-label') ||
          `${sheetName}_nested${++nestedCount}`;
        link = onNested(nested, base);
        // Visible cell text: existing label text, else a hint pointing at the sheet.
        if (!text) value = { kind: 'text', v: '↗ open sheet' };
        else value = { kind: 'text', v: text };
      }

      cells.push({
        row: r,
        col: c,
        row_span: rowSpan,
        col_span: colSpan,
        value,
        style,
        link,
      });

      c += colSpan;
      if (c > maxCol) maxCol = c;
    }
  });

  const colCount = maxCol;
  const cols = buildCols(table, rows, colCount);
  const headerRows = headerRowCount(table, rows);
  const autofilter = buildAutofilter(table, rows, colCount, headerRows);
  const sheet = { name: sheetName, cols, cells, autofilter };

  const spill = options.spill ?? table.dataset.spill === 'true';
  if (spill) {
    const threshold =
      options.spillThreshold ??
      (table.dataset.spillThreshold !== undefined
        ? parseInt(table.dataset.spillThreshold, 10)
        : EXCEL_MAX_CELL_CHARS);
    applySpill(sheet, headerRows, Number.isFinite(threshold) ? threshold : EXCEL_MAX_CELL_CHARS);
  }
  return sheet;
}

/** Per-column width/format specs (computed first-row width as default; <col> overrides). */
function buildCols(table, rows, colCount) {
  const cols = new Array(colCount).fill(null).map(() => ({}));

  // Default widths from the first row's rendered cell widths.
  if (rows[0]) {
    let c = 0;
    for (const el of Array.from(rows[0].cells)) {
      const w = pxToExcelWidth(el.getBoundingClientRect().width / (el.colSpan || 1));
      for (let dc = 0; dc < (el.colSpan || 1) && c < colCount; dc++, c++) {
        if (w) cols[c].width = w;
      }
    }
  }

  // Explicit <col> overrides.
  const colEls = Array.from(table.querySelectorAll('col'));
  colEls.forEach((colEl, i) => {
    if (i >= colCount) return;
    if (colEl.dataset.width) cols[i].width = parseFloat(colEl.dataset.width);
    if (colEl.dataset.numberFormat) cols[i].num_format = colEl.dataset.numberFormat;
  });

  return cols;
}

/** Number of header rows: data-header-rows, else <thead> rows, else a leading all-<th> row. */
function headerRowCount(table, rows) {
  if (table.dataset.headerRows !== undefined) {
    return parseInt(table.dataset.headerRows, 10) || 0;
  }
  if (table.tHead) return table.tHead.rows.length;
  // Treat a leading all-<th> row as a header.
  const first = rows[0];
  const allTh = first && Array.from(first.cells).every((c) => c.tagName === 'TH');
  return allTh ? 1 : 0;
}

/** Autofilter rectangle over [last header row .. last row], unless disabled. */
function buildAutofilter(table, rows, colCount, headerRows) {
  if (colCount === 0 || rows.length === 0) return null;
  if (table.dataset.autofilter === 'false') return null;

  // Enable by default only when there is a header AND at least one data row.
  if (table.dataset.autofilter === undefined && headerRows === 0) return null;
  if (rows.length <= headerRows) return null;

  const firstRow = Math.max(0, headerRows - 1);
  return [firstRow, 0, rows.length - 1, colCount - 1];
}
