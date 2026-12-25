import { Workbook } from '@rutba/ooxml';
import { loadDefinedNames } from '@rutba/ooxml/recalc';
import { runsToParagraphs, paragraphsToRuns, withPlainText } from '@rutba/ooxml/rich-runs';
import { Spreadsheet } from '@rutba/formula';
import { BUILTIN_FORMATS } from './numfmt.js';
import { ref } from './selection.js';
import { readStyles } from './styles.js';
import { applyFormat, ensureStylesPart } from './styles-write.js';
import { formulaFormat } from './typed.js';
import { parseRefPair, readEntry, fileValue } from './view.js';

const STYLES = 'xl/styles.xml';
const textOf = (runs) => runs.map((r) => r.text).join('');

/**
 * An entry still open in a cell, put in a COPY of the workbook made for recovery: its bytes
 * or its package in, a workbook ready to save out. It holds what `SheetView.putEntry` would leave in the cell.
 *
 * Only the one cell is written, in the file's own parts. Opening the copy as a sheet to be shown
 * worked out every formula and read every look again, which held the windows for seconds in a large
 * workbook, at every copy (B247). The answers that depend on the cell are worked out when the copy
 * is opened, which the file asks for.
 *
 * Null where the cell alone is not enough: a formula that can answer with several cells, or a sheet
 * that has one, whose block the entry may cut. `putEntry` is the way for those.
 */
export function workbookWithEntry(copy, { sheet, row, col, text, runs = null }) {
  const book = Workbook.open(copy);
  const { sheet: { part: partName }, part } = book._sheetPart(sheet);
  if (part.rows.some((r) => /\bt=["']array["']/.test(r.inner))) return null;
  const at = ref(row, col);
  const record = part.getCell(row, col);
  const styleOf = (r, c) => {
    const cell = part.getCell(r, c);
    if (cell) return cell.style === null || cell.style === '' ? null : Number(cell.style);
    return part.hasLineStyles() ? part.rowStyle(r) ?? part.colStyle(c) ?? null : null;
  };
  const { byStyleIndex } = readStyles(book.pkg, { BUILTIN_FORMATS });
  const formatAt = (index) => byStyleIndex[index]?.numFmt ?? 'General';
  const shown = styleOf(row, col);

  let format = null;
  if (text.startsWith('=')) {
    const words = formulaWords(book, sheet, row, col, text);
    if (words === null) return null;
    book.setCell(sheet, at, words);
    if (formatAt(shown) === 'General') format = formulaFormat(text, (a) => formatAt(styleOf(...parseRefPair(a))));
  } else {
    const entry = readEntry(text, formatAt(shown), { typed: true, date1904: book.date1904 });
    const looks = looksOf(book, sheet, row, col, text, entry.value, runs);
    if (looks) book.setCellRuns(sheet, row, col, looks);
    else if (entry.value !== '' || record) book.setCell(sheet, at, entry.value === '' ? null : fileValue(entry.value));
    format = entry.format;
  }

  if (format) {
    ensureStylesPart(book.pkg);
    const out = applyFormat(book.pkg.text(STYLES), shown, { numberFormat: format });
    book.pkg.write_(STYLES, out.xml);
    book.setCellStyle(sheet, at, out.index);
  } else if (!record && shown !== null && text !== '') book.setCellStyle(sheet, at, shown);

  // The answers stored for other cells may be those of what this one held before.
  const calculates = (s) => (s.part === partName ? part.rows.some((r) => r.inner.includes('<f')) : book.pkg.read(s.part).includes('<f'));
  if (book.sheets().some(calculates)) book.setFullCalcOnLoad();
  return book;
}

/** The looks the entry's words wear: the ones its editor gave, else those of the words it replaces. Null for anything but words. */
function looksOf(book, sheet, row, col, text, value, runs) {
  if (typeof value !== 'string' || value === '' || value.startsWith("'")) return null;
  if (Array.isArray(runs) && runs.length && value === text && textOf(runs) === text) return runs;
  const held = book.cellRuns(sheet, row, col);
  if (!held || /^['=]/.test(textOf(held))) return null;
  return textOf(held) === value ? held : paragraphsToRuns(withPlainText(runsToParagraphs(held), value));
}

/** A formula as the file writes it, asked of an engine that knows this workbook's names and holds no cells; null when it can answer with several. */
function formulaWords(book, sheet, row, col, text) {
  if (text.trim() === '=') return { text };
  const engine = new Spreadsheet({ date1904: book.date1904 });
  loadDefinedNames(book, engine);
  const cell = engine.setCell(sheet, row, col, text).cell(sheet, row, col);
  const shape = engine.fileShape(cell);
  return shape.plain ? shape.text : null;
}
