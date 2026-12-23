// The named changes to a workbook. Cells are written into the sheet parts by
// the workbook's own writer, so everything else in the file is carried as it
// was, and the formulas that depended on a changed cell are worked out again by
// Office's own engine. Where that cannot be done the change is refused: a file
// with an old result in it is worse than no file.

import { Workbook, parseRef, makeRef, colToIndex } from '@rutba/ooxml/workbook';
import { toSpreadsheet, writeCachedValue } from '@rutba/ooxml/recalc';
import { coerceInput } from '@rutba/sheet-view';

const MAX_ROW = 1048576;
const MAX_COL = 16384;
const MAX_TEXT = 32767;
/** Characters XML cannot hold at all. */
const UNWRITABLE = /[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;
/** A formula reading another file: `[1]Sheet1!A1` or `[Book.xlsx]Sheet1!A1`. */
const OTHER_FILE = /\[[^\]]*\.xl[a-z]*\]|(^|[^\p{L}\p{N}_.\]])\[\d+\]|'\[\d+\]/iu;

const list = (value, what) => {
  if (!Array.isArray(value) || !value.length) throw new Error('Give ' + what + ' as a list with something in it.');
  return value;
};

const rect = (ref) => {
  const [a, b] = String(ref).replace(/\$/g, '').split(':');
  const p = parseRef(a);
  const q = b ? parseRef(b) : p;
  return { top: Math.min(p.row, q.row), bottom: Math.max(p.row, q.row), left: Math.min(p.col, q.col), right: Math.max(p.col, q.col) };
};
const inside = (r, row, col) => row >= r.top && row <= r.bottom && col >= r.left && col <= r.right;

/** A cell's address as written: A1, $B$7. */
function address(given) {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(String(given ?? '').trim());
  const col = m ? colToIndex(m[1].toUpperCase()) : -1;
  const row = m ? Number(m[2]) - 1 : -1;
  if (!m || col >= MAX_COL || row >= MAX_ROW) throw new Error('"' + String(given ?? '') + '" is not a cell address such as B4.');
  return { row, col };
}

function cellValue(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('a number in a cell is a finite number.');
    return value;
  }
  if (typeof value !== 'string') throw new Error('a cell takes words, a number, true or false, or nothing.');
  const s = value.replace(UNWRITABLE, '');
  if (s.length > MAX_TEXT) throw new Error('a cell holds at most ' + MAX_TEXT + ' characters.');
  return s;
}

/** The open workbook with its calculation model, and what each change has to answer for. */
function open(bytes) {
  const wb = Workbook.open(bytes);
  // Every block an array or spilled formula answers into, as the file has it.
  const blocks = new Map();
  for (const { name, part } of wb.sheets()) {
    const found = [];
    for (const m of wb.pkg.text(part).matchAll(/<f\b([^>]*?)\/?>/g)) {
      const ref = /\bt="array"/.test(m[1]) && /\bref="([^"]+)"/.exec(m[1]);
      if (ref) found.push({ ref: ref[1], ...rect(ref[1]) });
    }
    blocks.set(name, found);
  }
  const { sheet: calc, formulas } = toSpreadsheet(wb);
  const cyclesBefore = new Set(calc.recalculate().cycles);
  const known = new Map();
  for (const f of formulas) known.set(keyOf(f.sheet, parseRef(f.ref)), f);
  return { wb, calc, known, cyclesBefore, blocks, entered: new Set(), notes: new Set(), dataTables: wb.sheets().some((s) => wb.dataTableMarkers(s.name).length), tables: wb.tables() };
}

const keyOf = (sheet, { row, col }) => sheet + '!' + row + ':' + col;

function sheetNamed(wb, given) {
  const names = wb.sheetNames();
  const wanted = String(given ?? '');
  if (names.includes(wanted)) return wanted;
  const same = names.filter((n) => n.toLowerCase() === wanted.toLowerCase());
  if (same.length === 1) return same[0];
  throw new Error('there is no sheet "' + wanted + '": the sheets are ' + names.join(', ') + '.');
}

/** Refuse a cell that cannot be written without breaking what stands there. */
function writable(state, name, row, col) {
  const { wb } = state;
  const ref = makeRef(row, col);
  if (state.dataTables) throw new Error('the workbook has a what-if data table, whose results Office cannot work out again.');
  if (wb.sheetProtection(name).sheet) throw new Error('the sheet "' + name + '" is protected.');
  for (const merged of wb.merges(name)) {
    const r = rect(merged);
    if (inside(r, row, col) && (row !== r.top || col !== r.left)) throw new Error(ref + ' is inside the merged cells ' + merged + '; only ' + makeRef(r.top, r.left) + ' of them can be written.');
  }
  for (const block of state.blocks.get(name) ?? []) {
    if (inside(block, row, col) && (block.top !== block.bottom || block.left !== block.right)) throw new Error(ref + ' is part of the array formula over ' + block.ref + '.');
  }
  for (const table of state.tables) {
    if (table.sheet !== name || !table.headerRowCount) continue;
    const r = rect(table.ref);
    if (inside({ ...r, bottom: r.top + table.headerRowCount - 1 }, row, col)) throw new Error(ref + ' is a column heading of the table ' + table.name + ', which its formulas are written against.');
  }
}

/** One cell written, keeping its look; `like` is the row a new cell takes its look from when it has none. */
function write(state, name, row, col, value, { like = null } = {}) {
  writable(state, name, row, col);
  const { wb, calc } = state;
  const { part } = wb._sheetPart(name);
  const ref = makeRef(row, col);
  const had = part.getCell(row, col);
  const formula = typeof value === 'string' && value.startsWith('=');
  // A leading apostrophe does what it does typed into Sheets: the rest are words.
  const quoted = typeof value === 'string' && value.startsWith("'");
  if (formula) {
    if (OTHER_FILE.test(value.replace(/"(?:[^"]|"")*"/g, '""'))) throw new Error('the formula for ' + ref + ' reads another file.');
    calc.setCell(name, row, col, value);
    if (!calc.cell(name, row, col)?.ast) throw new Error('the formula for ' + ref + ' cannot be read.');
  } else {
    calc.setCell(name, row, col, quoted ? coerceInput(value) : value);
  }
  // As words, so that "'=x" is the words =x in the file and never a formula.
  wb.setCell(name, ref, !quoted ? value : value.length > 1 ? { text: value.slice(1) } : '');
  if (!had?.style) {
    const look = part.rowStyle(row) ?? part.colStyle(col) ?? (like === null ? null : part.getCell(like, col)?.style ?? null);
    if (look !== null) wb.setCellStyle(name, ref, Number(look));
  }
  const key = keyOf(name, { row, col });
  if (formula) {
    state.known.set(key, { sheet: name, ref, formula: value });
    state.entered.add(key);
  } else {
    state.known.delete(key);
    state.entered.delete(key);
  }
}

/** The last row of a sheet with something in it, merged cells counted whole, and the first column used: -1 and 0 for an empty sheet. */
function extent(wb, name) {
  let last = -1;
  let first = null;
  for (const { row, col } of wb.cells(name)) {
    if (row > last) last = row;
    if (first === null || col < first) first = col;
  }
  for (const merged of wb.merges(name)) last = Math.max(last, rect(merged).bottom);
  return { last, first: first ?? 0 };
}

function writeRows(state, name, rows, top, left, like) {
  let cells = 0;
  rows.forEach((values, r) => {
    const row = list(values, 'each row');
    if (top + r >= MAX_ROW || left + row.length > MAX_COL) throw new Error('the rows run past the end of the sheet.');
    row.forEach((given, c) => {
      const value = cellValue(given);
      if (value === '') return;
      write(state, name, top + r, left + c, value, { like });
      cells += 1;
    });
  });
  return cells;
}

const CHANGES = {
  set_cell(state, change) {
    const name = sheetNamed(state.wb, change.sheet);
    const { row, col } = address(change.cell);
    if (change.value === undefined) throw new Error('Give the new content as "value".');
    write(state, name, row, col, cellValue(change.value));
    return 1;
  },

  add_rows(state, change) {
    const name = sheetNamed(state.wb, change.sheet);
    const rows = list(change.rows, '"rows"');
    const { last, first } = extent(state.wb, name);
    let left = first;
    if (change.column !== undefined) {
      left = address(change.column + '1').col;
    }
    const cells = writeRows(state, name, rows, last + 1, left, last < 0 ? null : last);
    if (!cells) throw new Error('the rows hold nothing.');
    for (const table of state.tables) {
      if (table.sheet === name && rect(table.ref).bottom === last) state.notes.add('The new rows stand under the table ' + table.name + ' and are not part of it.');
    }
    return rows.length;
  },

  add_sheet(state, change) {
    if (state.wb.workbookProtection().structure) throw new Error('the workbook\'s structure is protected, so no sheet can be added.');
    const rows = change.rows === undefined ? [] : list(change.rows, '"rows"');
    if (change.name === undefined || change.name === null) throw new Error('Give the new sheet\'s name as "name".');
    const { name } = state.wb.addSheet(change.name);
    state.calc.addSheet(name);
    state.blocks.set(name, []);
    writeRows(state, name, rows, 0, 0, null);
    return 1;
  },
};
export const SHEET_CHANGES = Object.keys(CHANGES);

/** A formula whose inputs the engine cannot tell, so neither can whether the change reaches it. */
const blind = (cell) => !cell.ast || /unknown name|name this program|cannot read/.test(cell.foreign ?? cell.error?.detail ?? '');
const unworked = (cell) => Boolean(cell.foreign) || cell.error?.type === '#NAME?';

/** The results that depended on what changed, worked out and stored; refused where one cannot be. */
function recalculate(state) {
  const { wb, calc, known } = state;
  if (!calc.dirty.size) return;
  const at = (f) => { const { row, col } = parseRef(f.ref); return calc.cell(f.sheet, row, col); };
  const named = (f) => f.sheet + '!' + f.ref;
  const { cycles } = calc.recalculate();
  const scope = calc.lastScope;
  for (const [key, f] of known) {
    const cell = at(f);
    if (!cell) continue;
    const entered = state.entered.has(key);
    if (!entered && blind(cell)) throw new Error('Office cannot work out the formula in ' + named(f) + ', so it cannot tell whether that result depends on the change.');
    if (!scope.has(key)) continue;
    if (unworked(cell)) {
      throw new Error(entered
        ? 'the formula for ' + named(f) + ' uses a function or a name Office does not know.'
        : 'the formula in ' + named(f) + ' depends on a changed cell and Office cannot work it out.');
    }
    if (calc.spills.has(key)) throw new Error((entered ? 'the formula for ' + named(f) + ' answers' : 'the change reaches ' + named(f) + ', which answers') + ' with a block of cells, and that is not written here.');
  }
  if (cycles.some((c) => !state.cyclesBefore.has(c))) throw new Error('the change makes a formula depend on its own result.');
  for (const [key, f] of known) {
    if (!scope.has(key)) continue;
    const cell = at(f);
    if (cell) writeCachedValue(wb, f.sheet, f.ref, f.formula, cell.value);
  }
}

/** The changes made together. Returns { bytes, counts, notes }; throws, naming the change, when one cannot be made. */
export function changeWorkbook(bytes, changes) {
  const state = open(bytes);
  const counts = changes.map((change, i) => {
    const run = Object.hasOwn(CHANGES, change?.do) ? CHANGES[change.do] : null;
    if (!run) throw new Error('Change ' + (i + 1) + ': "do" is one of ' + SHEET_CHANGES.join(', ') + '.');
    try {
      return { do: change.do, places: run(state, change) };
    } catch (err) {
      throw new Error('Change ' + (i + 1) + ' (' + change.do + '): ' + err.message);
    }
  });
  recalculate(state);
  const { pkg } = state.wb;
  const hadChain = pkg.has('xl/calcChain.xml');
  const pivots = pkg.partNames().some((n) => n.startsWith('xl/pivotTables/'));
  const charts = pkg.partNames().some((n) => /^xl\/charts\/chart[^/]*\.xml$/i.test(n));
  const out = state.wb.save();
  if (charts && changes.some((c) => c.do !== 'add_sheet')) state.notes.add('Charts keep the figures last stored in them until the program that opens the file reads the cells again.');
  if (hadChain && !pkg.has('xl/calcChain.xml')) state.notes.add('The list of the order formulas are calculated in was left out; Excel makes a new one.');
  if (pivots) state.notes.add('Pivot tables show their old figures until they are refreshed.');
  return { bytes: out, counts, notes: [...state.notes] };
}
