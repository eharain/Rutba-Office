/**
 * Bridge: a real `.xlsx` in, calculated values out, and back again — preserving.
 *
 * This closes the loop that FORMAT-FIDELITY.md listed as the top functional gap.
 * Until now we wrote formulas and asked Excel to recalculate on open
 * (`fullCalcOnLoad`). Now we can evaluate them ourselves, which is what lets a
 * bound sheet be correct *before* anyone opens it — the difference between a
 * report a customer can trust and one whose totals are a day old.
 *
 * The preserving discipline is unchanged. Recalculation writes only cached
 * values (`<v>`) into cells that already hold formulas; it never touches the
 * formula text, the style index, or anything outside `<sheetData>`. A workbook
 * with no formulas comes back byte-identical.
 *
 * Deliberately NOT done here: adding formulas, changing them, or "fixing" ones
 * we cannot parse. A formula we fail to understand keeps its existing cached
 * value and is reported — degrading loudly beats silently writing a wrong
 * number into a file that goes to a bank.
 */
import { Spreadsheet, FormulaError, ERROR_TYPES, isError, formatNumber, parse } from '@rutba/formula';
import { Workbook, parseRef, makeRef } from './workbook.js';
import { OoxmlPackage } from './package.js';
import { toFileFormula, fromFileFormula } from './xlfn.js';

/**
 * Load a workbook's cells and defined names into a calculation model.
 * @returns {{sheet: Spreadsheet, cells: Array}}
 */
/** Rows beyond which a formula-free sheet stays in its part rather than in the model. */
const LAZY_ROWS = 20000;

/** A formula-free sheet's cells and extent, read from the part as asked for. */
function lazyProvider(wb, part) {
  return {
    cell(row, col) {
      const raw = part.getCell(row, col);
      if (!raw) return null;
      const value = wb._cellValue(raw, part);
      return value == null ? null : { value, input: value };
    },
    bounds() {
      const m = /<dimension\b[^>]*\bref="([^"]+)"/.exec(part.prefix || '');
      if (m) {
        const [a, b] = m[1].split(':');
        try {
          const end = parseRef((b || a).replace(/\$/g, ''));
          return { maxRow: end.row, maxCol: end.col };
        } catch {
          /* a dimension we cannot read is no dimension */
        }
      }
      // No dimension hint: the last row's index, and the widest row's last
      // cell — one lastIndexOf per row, a second on a million rows, done once.
      if (this._scanned) return this._scanned;
      let maxRow = 0;
      let maxCol = 0;
      for (const r of part.rows) {
        if (r.index > maxRow) maxRow = r.index;
        const at = r.inner.lastIndexOf('<c r="');
        if (at < 0) continue;
        const m = /^([A-Z]+)/.exec(r.inner.slice(at + 6, at + 12));
        if (m) {
          try {
            const col = parseRef(m[1] + '1').col;
            if (col > maxCol) maxCol = col;
          } catch {
            /* not a reference */
          }
        }
      }
      this._scanned = { maxRow, maxCol };
      return this._scanned;

    },
  };
}

/** Every defined name into the engine, each under its own sheet when it has one. */
export function loadDefinedNames(wb, sheet) {
  const tabs = wb.sheets().map((s) => s.name);
  for (const { name, ref, attrsStr } of wb.definedNames()) {
    const parsed = parseDefinedName(ref);
    if (!parsed) continue;
    const local = /\blocalSheetId="(\d+)"/.exec(attrsStr ?? '');
    sheet.defineName(name, parsed, local ? tabs[Number(local[1])] ?? null : null);
  }
}

/** The size of a block written as `E2:E3`. */
function blockOf(ref) {
  const [a, b] = String(ref).split(':');
  if (!b) return { h: 1, w: 1 };
  const p = parseRef(a);
  const q = parseRef(b);
  return { h: Math.abs(q.row - p.row) + 1, w: Math.abs(q.col - p.col) + 1 };
}

/** The errors a worksheet file can hold in a cell; Excel refuses a file with any other. */
const FILE_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);

/** A stored result as the engine holds it; an error type it has no word for is not held. */
function heldResult(cached) {
  if (!cached || typeof cached !== 'object') return cached;
  return ERROR_TYPES.includes(cached.error) ? new FormulaError(cached.error) : undefined;
}

/** The most cells of one array whose stored answers are kept beside the formula. */
const HELD_CELLS = 2_000_000;

export function toSpreadsheet(wb, { now } = {}) {

  const sheet = new Spreadsheet({ now, date1904: wb.date1904 });
  const loaded = [];
  // Names first: whether a name stands for several cells decides how a formula using it reads.
  loadDefinedNames(wb, sheet);

  for (const { name } of wb.sheets()) {
    sheet.addSheet(name);
    const { part } = wb._sheetPart(name);

    // A big sheet with no formula has nothing to calculate. Copying its cells
    // in here — eighteen million of them, on one sample-data workbook — took
    // twenty seconds and two gigabytes before the window could paint. It is
    // answered from its own part on demand instead; see Spreadsheet.addLazySheet.
    if (part.rows.length > LAZY_ROWS && !part.rows.some((r) => r.inner.includes('<f'))) {
      sheet.addLazySheet(name, lazyProvider(wb, part));
      continue;
    }


    // Pass 1: the ranges covered by array formulas (`<f t="array" ref>` —
    // ours or Excel's). The cells an array covers carry cached VALUES with
    // no formula of their own; loading those as constants would block the
    // spill the anchor is about to re-produce and turn a working file into
    // #SPILL!. They are results, not inputs, so they load as empty and the
    // engine derives them again.
    const covered = [];
    for (const row of part.rows) {
      for (const cellXml of row.inner.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
        const f = /<f\b([^>]*)>/.exec(cellXml);
        if (!f || !/\bt="array"/.test(f[1])) continue;
        const refAttr = /\bref="([^"]+)"/.exec(f[1]);
        const cellRef = /\br="([A-Z]+\d+)"/.exec(cellXml);
        if (!refAttr || !cellRef) continue;
        const [a, b] = refAttr[1].split(':');
        if (!b) continue; // a 1x1 array covers only its own anchor
        try {
          const p1 = parseRef(a);
          const p2 = parseRef(b);
          const anchor = parseRef(cellRef[1]);
          covered.push({
            top: Math.min(p1.row, p2.row),
            left: Math.min(p1.col, p2.col),
            bottom: Math.max(p1.row, p2.row),
            right: Math.max(p1.col, p2.col),
            anchorRow: anchor.row,
            anchorCol: anchor.col,
          });
        } catch { /* a ref we cannot parse covers nothing */ }
      }
    }
    const coveredBy = (r, c) => covered.find((v) => r >= v.top && r <= v.bottom
      && c >= v.left && c <= v.right && !(r === v.anchorRow && c === v.anchorCol));
    // The stored answers, for a formula that cannot be worked out here.
    const blocks = new Map();
    for (const v of covered) {
      const [h, w] = [v.bottom - v.top + 1, v.right - v.left + 1];
      if (v.anchorRow !== v.top || v.anchorCol !== v.left || h * w > HELD_CELLS) continue;
      v.block = { h, w, values: Array.from({ length: h }, () => Array(w).fill('')) };
      blocks.set(v.top + ',' + v.left, v.block);
    }

    // Pass 2: the cells, one row parse each. Asking the workbook for every
    // cell by reference re-parsed its row every time — quadratic in the
    // sheet's width, and eleven minutes on a 2.4-million-cell tender.
    for (const { ref, row: r, col: c, value, text, cached, array, fixed } of wb.cells(name)) {
      const isFormula = !text && typeof value === 'string' && value.startsWith('=');
      const by = !isFormula && covered.length ? coveredBy(r, c) : null;
      if (by) {
        if (by.block) by.block.values[r - by.top][c - by.left] = !text && ERROR_TYPES.includes(value) ? new FormulaError(value) : value;
        continue;
      }
      const block = isFormula ? blocks.get(r + ',' + c) ?? null : null;
      if (block) block.values[0][0] = heldResult(cached) ?? '';
      // Words that start with "=" or "'" go in quoted, as a person would type
      // them, so the engine keeps them words and keeps their own apostrophe.
      const quote = typeof value === 'string' && (text || value.startsWith("'"));
      sheet.setCell(name, r, c, quote ? "'" + value : value, isFormula ? { cached: heldResult(cached), plain: !array, fixed: fixed ? blockOf(fixed) : null, block } : undefined);
      if (isFormula) loaded.push({ sheet: name, ref, formula: value });
    }
  }

  for (const t of wb.tables()) {
    const [a, b] = String(t.ref).split(':');
    if (!a) continue;
    const start = parseRef(a.replace(/\$/g, ''));
    const end = b ? parseRef(b.replace(/\$/g, '')) : start;
    sheet.defineTable(t.name, {
      sheet: t.sheet,
      top: Math.min(start.row, end.row),
      left: Math.min(start.col, end.col),
      bottom: Math.max(start.row, end.row),
      right: Math.max(start.col, end.col),
      headerRows: t.headerRowCount,
      totalsRows: t.totalsRowCount,
      columns: t.columns,
    });
  }
  return { sheet, formulas: loaded };
}

/** `Stock!$A$3:$F$6` -> { sheet, start, end }. Returns null for anything else. */
export function parseDefinedNameRange(ref) {
  const m = /^(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_.]*))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(String(ref));
  if (!m) return null;
  const sheetName = m[1] ?? m[2];
  const start = parseRef(m[3] + m[4]);
  const end = m[5] ? parseRef(m[5] + m[6]) : start;
  return { sheet: sheetName, start, end };
}

/**
 * A defined name's target: a range, as parseDefinedNameRange reads one, or —
 * a name holding a formula: a constant, a calculation, a LAMBDA — the
 * formula itself, parsed (`{ formula }`), its file prefixes taken off. Null
 * for what cannot be worked out here: another workbook, a #REF!.
 */
export function parseDefinedName(ref) {
  const range = parseDefinedNameRange(ref);
  if (range) return range;
  const text = String(ref ?? '').trim().replace(/^=/, '');
  if (!text || /#REF!/.test(text) || /\[\d+\]/.test(text)) return null;
  try {
    return { formula: parse(fromFileFormula(text)) };
  } catch {
    return null;
  }
}

/**
 * Recalculate every formula in a workbook and write the results back as cached
 * values.
 *
 * @param {Buffer} buf
 * @param {object} [opts]
 * @param {() => Date} [opts.now]
 * @returns {{output: Buffer, calculated: number, cycles: string[], errors: Array, unparsed: Array}}
 */
export function recalculateWorkbook(buf, { now } = {}) {
  const wb = Workbook.open(buf);
  const { sheet, formulas } = toSpreadsheet(wb, { now });
  const { calculated, cycles } = sheet.recalculate();

  const errors = [];
  const unparsed = [];

  for (const { sheet: sheetName, ref, formula } of formulas) {
    const { row, col } = parseRef(ref);
    const cell = sheet.cell(sheetName, row, col);
    if (!cell) continue;

    if (cell.foreign || (cell.error && cell.error.type === '#NAME?' && /unknown function/.test(cell.error.detail ?? ''))) {
      // We could not evaluate it, so we leave whatever Excel last cached rather
      // than replacing a good number with our failure.
      unparsed.push({ sheet: sheetName, ref, formula, reason: cell.foreign ?? cell.error.detail });
      continue;
    }
    if (isError(cell.value)) {
      errors.push({ sheet: sheetName, ref, formula, error: cell.value.type, detail: cell.value.detail });
    }
    writeCachedValue(wb, sheetName, ref, formula, cell.value);
  }

  return { output: wb.save(), calculated, cycles, errors, unparsed, sheet };
}

/**
 * Replace a formula cell's cached `<v>` while keeping `<f>`, `r`, `s` and `t`.
 *
 * Done as a surgical rewrite of the one cell rather than through `setCell`,
 * because `setCell` would replace the formula with the value — the opposite of
 * what a recalculation means.
 */
export function writeCachedValue(wb, sheetName, ref, formula, value, { arrayRef = null, fixed = false } = {}) {
  const { part } = wb._sheetPart(sheetName);
  const { row, col } = parseRef(ref);
  // Looked up through the part's row index: a scan here made write-back
  // quadratic, 20 s for a 100,000-row sheet.
  const rowRec = part._rowAt(row);
  if (!rowRec) return false;

  const cellRe = new RegExp('<c\\b[^>]*?\\br="' + ref + '"[^>]*?(?:\\/>|>[\\s\\S]*?<\\/c>)');
  const existing = cellRe.exec(rowRec.inner);
  if (!existing) return false;

  const attrsMatch = /^<c\b([^>]*?)>/.exec(existing[0]) ?? /^<c\b([^>]*?)\/>/.exec(existing[0]);
  let attrs = attrsMatch ? attrsMatch[1] : ' r="' + ref + '"';
  const fMatch = /<f\b[^>]*>[\s\S]*?<\/f>|<f\b[^>]*\/>/.exec(existing[0]);
  // A spilling anchor writes the ARRAY form — `t="array"` with the spilled
  // range — which is what makes the file mean the same thing in an Excel
  // without dynamic arrays: a CSE array over the range rather than an
  // implicit intersection of one cell. Rebuilt fresh each time so the ref
  // FOLLOWS the spill as edits grow or shrink it; a cell that is not an
  // anchor keeps whatever `<f>` it already had, verbatim.
  const fXml = arrayRef
    ? '<f t="array" ref="' + arrayRef + '">' + escapeXml(toFileFormula(String(formula).replace(/^=/, ''))) + '</f>'
    : (fMatch ? fMatch[0] : '<f>' + escapeXml(toFileFormula(String(formula).replace(/^=/, ''))) + '</f>');

  // A spill is a dynamic array to Excel 365 when its cell names the
  // workbook's dynamic-array metadata (`cm`); an older Excel ignores that
  // and reads the array formula. A formula written afresh drops a `cm` it
  // no longer means; one kept verbatim keeps its own.
  if (arrayRef && !fixed) {
    const cm = typeof wb.dynamicArrayMetadata === 'function' ? wb.dynamicArrayMetadata() : null;
    attrs = attrs.replace(/\s+cm="[^"]*"/, '') + (cm ? ' cm="' + cm + '"' : '');
  } else if (arrayRef || !fMatch) {
    attrs = attrs.replace(/\s+cm="[^"]*"/, '');
  }
  const stored = storedValue(wb, attrs, value);
  const rebuilt = '<c' + stored.attrs + '>' + fXml + stored.v + '</c>';
  // Idempotent: a cache that already agrees is left exactly as it is, so
  // re-caching every formula on save costs nothing for the ones that did not
  // move and never marks a part modified without cause.
  if (rebuilt === existing[0]) return false;

  // A function, not the string: in a replacement string `$$`, `$&` and `$'`
  // are instructions, so a formula holding "a$$b" was saved as "a$b".
  rowRec.inner = rowRec.inner.replace(existing[0], () => rebuilt);
  rowRec.dirty = true;
  part.dirty = true;
  return true;
}

/** A stored answer put in a cell that has no formula of its own: one an array fills. */
export function writeFilledCell(wb, sheetName, ref, value) {
  const { part } = wb._sheetPart(sheetName);
  const { row } = parseRef(ref);
  wb.setCell(sheetName, ref, 0);
  const rowRec = part._rowAt(row);
  rowRec.inner = rowRec.inner.replace(new RegExp('<c\\b([^>]*?\\br="' + ref + '"[^>]*)>[\\s\\S]*?<\\/c>'), (xml, attrsText) => {
    const stored = storedValue(wb, attrsText, value);
    return '<c' + stored.attrs + '>' + stored.v + '</c>';
  });
}

/** A result as a cell stores it: the cell's attributes with the type that agrees, and its `<v>`. */
function storedValue(wb, attrs, value) {
  attrs = attrs.replace(/\s+t="[^"]*"/, '');
  let vXml;
  if (typeof value === 'number' && !Number.isFinite(value)) {
    attrs += ' t="e"';
    vXml = '<v>#NUM!</v>';
  } else if (isError(value)) {
    attrs += ' t="e"';
    // Excel keeps #SPILL! and #CALC! with rich-value data of its own: a cell that has that keeps its word.
    const fits = FILE_ERRORS.has(value.type) || /\svm="/.test(attrs);
    if (!fits && typeof wb.setFullCalcOnLoad === 'function') wb.setFullCalcOnLoad();
    vXml = '<v>' + (fits ? value.type : '#VALUE!') + '</v>';
  } else if (typeof value === 'boolean') {
    attrs += ' t="b"';
    vXml = '<v>' + (value ? 1 : 0) + '</v>';
  } else if (typeof value === 'number') {
    vXml = '<v>' + formatNumber(value) + '</v>';
  } else if (value === '' || value === null || value === undefined) {
    vXml = '';
  } else {
    attrs += ' t="str"'; // a formula that returns text caches it as str
    vXml = '<v>' + escapeXml(String(value)) + '</v>';
  }
  return { attrs, v: vXml };
}

/**
 * The results Excel stores in the cells an array formula fills, beside the
 * formula's own. They carry no formula, so once the array's block shrinks,
 * moves or goes, the ones left outside it would read as numbers somebody
 * typed. Call it BEFORE edits are written, while each `<f ref>` still says
 * which cells were filled. `answer(anchor, row, col)` gives what a filled cell
 * holds now: a value, null for nothing, undefined to leave it as it is.
 * Answers with the arrays that filled more than their own cell.
 */
export function updateFilledCells(wb, sheetName, answer) {
  const { part } = wb._sheetPart(sheetName);
  const arrays = [];
  for (const row of part.rows) {
    if (!row.inner.includes('t="array"')) continue;
    for (const m of row.inner.matchAll(/<c\b([^>]*)>\s*<f\b([^>]*)/g)) {
      const block = /\bt="array"/.test(m[2]) && /\bref="([A-Z]+\d+):([A-Z]+\d+)"/.exec(m[2]);
      const at = /\br="([A-Z]+\d+)"/.exec(m[1]);
      if (!block || !at) continue;
      const [a, b] = [parseRef(block[1]), parseRef(block[2])];
      arrays.push({ ref: at[1], ...parseRef(at[1]), top: Math.min(a.row, b.row), bottom: Math.max(a.row, b.row), left: Math.min(a.col, b.col), right: Math.max(a.col, b.col) });
    }
  }
  if (!arrays.length) return arrays;
  const last = part.rows.reduce((most, r) => Math.max(most, r.index), 0);
  let changed = false;
  for (const array of arrays) {
    for (let r = array.top; r <= Math.min(array.bottom, last); r++) {
      const row = part._rowAt(r);
      if (!row) continue;
      const inner = row.inner.replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (xml, attrsText, holds) => {
        const at = holds && !/<f\b/.test(holds) ? /\br="([A-Z]+)\d+"/.exec(attrsText) : null;
        if (!at) return xml;
        const { col } = parseRef(at[1] + '1');
        if (col < array.left || col > array.right || (r === array.row && col === array.col)) return xml;
        const value = answer(array, r, col);
        if (value === undefined) return xml;
        const stored = storedValue(wb, attrsText, value);
        return stored.v ? '<c' + stored.attrs + '>' + stored.v + '</c>' : '<c' + stored.attrs.replace(/\s+[cv]m="[^"]*"/g, '') + '/>';
      });
      if (inner === row.inner) continue;
      row.inner = inner;
      row.dirty = true;
      part.dirty = true;
      changed = true;
    }
  }
  if (changed) wb.setFullCalcOnLoad();
  return arrays;
}

const escapeXml = (s) =>
  String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Report a workbook's calculation state without writing anything. */
export function inspectCalculation(buf, { now } = {}) {
  const wb = Workbook.open(buf);
  const { sheet, formulas } = toSpreadsheet(wb, { now });
  const { calculated, cycles } = sheet.recalculate();
  const errors = [];
  for (const { sheet: sheetName, ref, formula } of formulas) {
    const { row, col } = parseRef(ref);
    const cell = sheet.cell(sheetName, row, col);
    if (cell && isError(cell.value)) {
      errors.push({ sheet: sheetName, ref, formula, error: cell.value.type, detail: cell.value.detail });
    }
  }
  return { formulaCount: formulas.length, calculated, cycles, errors };
}

export { OoxmlPackage, makeRef };
