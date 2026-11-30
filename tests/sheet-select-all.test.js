/**
 * Ctrl+A selects the sheet, and there is a select-all corner (B69). In
 * 2.28.0 Ctrl+A sent an order the workbook did not know, so the selection
 * stayed as it was, and the corner above row 1 was blank. Ctrl+A now does
 * as Excel's does: the block of data round the cell first, the sheet at the
 * second press (at once from an empty cell), and the corner selects the
 * sheet in one click.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

const ROWS = [
  ['Item', 'Qty', 'Price'],
  ['Ink', 4, 2.5, null, null, null, 'Notes'],
  ['Paper', 10, 1.25],
  ['Pens', 6, 0.8],
];
const book = () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows: ROWS }] }));
  assert.equal(view.calc.getValue('S', 1, 6), 'Notes');
  return view;
};
const box = (view) => view.selection.range;

test('Ctrl+A in a block selects the block, and again the sheet', () => {
  const view = book();
  view.select(2, 1);
  view.selectAll();
  assert.deepEqual(box(view), { top: 0, bottom: 3, left: 0, right: 2 });
  assert.deepEqual(view.selection.active, { row: 2, col: 1 }, 'the active cell stays');
  view.selectAll();
  assert.deepEqual(box(view), { top: 0, bottom: 3, left: 0, right: 6 }, 'every row and column in use');
  assert.deepEqual(view.selection.active, { row: 2, col: 1 });
  const lines = view.wholeLines();
  assert.deepEqual(lines.rows, [0, 1, 2, 3], 'held as whole lines, as a header press holds them');
});

test('from an empty cell, and from the corner, the sheet at once', () => {
  const view = book();
  view.select(8, 4);
  view.selectAll();
  assert.deepEqual(box(view), { top: 0, bottom: 8, left: 0, right: 6 });
  assert.deepEqual(view.selection.active, { row: 8, col: 4 });
  view.select(2, 1);
  view.selectAll({ whole: true });
  assert.deepEqual(box(view), { top: 0, bottom: 3, left: 0, right: 6 });
});

test('in a table, the whole table first, Total row and all', () => {
  const view = book();
  view.select(1, 0);
  view.formatAsTable();
  view.setTotalRow(true);
  view.select(2, 2);
  view.selectAll();
  assert.deepEqual(box(view), { top: 0, bottom: 4, left: 0, right: 2 });
});

test('the format put on a whole-sheet selection reaches every cell in use', () => {
  const view = book();
  view.select(8, 4);
  view.selectAll();
  view.setFormat({ bold: true });
  assert.equal(view.styleFor(2, 1)?.font?.bold, true);
  assert.equal(view.styleFor(1, 6)?.font?.bold, true);
  view.undo();
  assert.equal(view.styleFor(2, 1)?.font?.bold ?? false, false);
});

test('the window: Ctrl+A and the corner ask for it, and the workbook knows the order', () => {
  const read = (rel) => readFileSync(new URL('../' + rel, import.meta.url), 'utf8');
  const main = read('apps/desktop/main/documents.js');
  const ops = main.slice(main.indexOf('const SHEET_OPS = {'), main.indexOf('const RUN_FORMATS'));
  assert.match(ops, /selectAll: \(v, a\) => v\.selectAll\(\{ whole: Boolean\(a\?\.whole\) \}\)/);
  const src = read('apps/desktop/renderer/apps/sheets.js');
  assert.match(src, /if \(key === 'a'\) \{ e\.preventDefault\(\); await dispatch\(\{ op: 'selectAll' \}\); return; \}/);
  const corner = src.slice(src.indexOf('className="sh-select-all"') - 60, src.indexOf('className="sh-select-all"') + 500);
  assert.match(corner, /aria-label=\{t\('common\.select-all'\)\}/);
  assert.match(corner, /onClick=\{\(\) => dispatch\(\{ op: 'selectAll', whole: true \}\)\}/);
  assert.match(src, /\.sh-select-all \{/);
});
