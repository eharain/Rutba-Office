/**
 * Dates as a PivotTable's headings show as dates (B68). In 2.28.0 a date
 * field put in Columns (Week ending) headed its columns with day numbers,
 * 46025 and 46032, because the pivot wrote the dates' values and none of
 * their look. Each item of a date field now wears the date format its source
 * cells are shown in, in Columns, in Rows and as a filter's choice; a field
 * grouped by months still shows the months' names.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';
import { computePivot } from '@rutba/ooxml/pivot';

// 46025 is Saturday 3 January 2026, 46032 the Saturday after.
const ROWS = [
  ['Week ending', 'Department', 'Cases'],
  [46025, 'Tins', 100],
  [46025, 'Drinks', 12],
  [46032, 'Tins', 47],
  [46032, 'Drinks', 20],
];

const shown = (view, r, c) => { const v = view.displayValue(r, c); return typeof v === 'string' ? v : v.text; };

const book = () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  for (let r = 1; r <= 4; r++) {
    view.select(r, 0);
    view.setFormat({ numberFormat: 'dd/mm/yyyy' });
  }
  assert.equal(shown(view, 1, 0), '03/01/2026');
  return view;
};
const make = (view, layout) => view.createPivot({
  name: 'Weeks', source: 'Data!A1:C5', target: { sheet: 'Data', row: 0, col: 5 },
  dataFields: [{ field: 'Cases', subtotal: 'sum' }], ...layout,
});
const rowOf = (view, r, from = 5, to = 9) => {
  const out = [];
  for (let c = from; c <= to; c++) out.push(shown(view, r, c));
  return out;
};

test('a date field in Columns heads its columns with dates', () => {
  const view = book();
  make(view, { rowFields: ['Department'], colFields: ['Week ending'] });
  assert.deepEqual(rowOf(view, 0), ['Department', '03/01/2026', '10/01/2026', 'Grand Total', '']);
  assert.equal(view.calc.getValue('Data', 0, 6), 46025, 'the heading is still the date itself, not text');
  assert.deepEqual(rowOf(view, 1), ['Drinks', '12', '20', '32', ''], 'the sums are numbers, not dates');
  view.undo();
  assert.equal(shown(view, 0, 6), '');
});

test('moved to Rows, its items show as dates there, and the cells it left show numbers again', () => {
  const view = book();
  make(view, { rowFields: ['Department'], colFields: ['Week ending'] });
  view.setPivotLayout('Weeks', { rows: ['Week ending'], cols: ['Department'], values: [{ field: 'Cases', subtotal: 'sum' }] });
  assert.deepEqual(rowOf(view, 0), ['Week ending', 'Drinks', 'Tins', 'Grand Total', '']);
  assert.deepEqual(rowOf(view, 1), ['03/01/2026', '12', '100', '112', '']);
  assert.deepEqual(rowOf(view, 2), ['10/01/2026', '20', '47', '67', '']);
  assert.deepEqual(rowOf(view, 3), ['Grand Total', '32', '147', '179', '']);
  view.undo();
  assert.deepEqual(rowOf(view, 0), ['Department', '03/01/2026', '10/01/2026', 'Grand Total', '']);
  assert.deepEqual(rowOf(view, 1), ['Drinks', '12', '20', '32', '']);
  view.redo();
  assert.deepEqual(rowOf(view, 1), ['03/01/2026', '12', '100', '112', '']);
});

test('the format is the one the source shows, and saved with the file', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  for (let r = 1; r <= 4; r++) {
    view.select(r, 0);
    view.setFormat({ numberFormat: 'd mmm yyyy' });
  }
  make(view, { rowFields: ['Department'], colFields: ['Week ending'] });
  assert.equal(shown(view, 0, 6), '3 Jan 2026');
  const again = SheetView.open(view.save());
  assert.equal(shown(again, 0, 6), '3 Jan 2026');
  assert.equal(shown(again, 0, 7), '10 Jan 2026');
  view.undo();
  view.redo();
  assert.equal(shown(view, 0, 7), '10 Jan 2026', 'redo makes it with its dates again');
});

test('the engine: date items carry the format, other numbers and month names do not', () => {
  const pivot = {
    source: { sheet: 'Data', top: 0, left: 0, right: 2, bottom: 4 },
    location: { top: 0, left: 5 },
    cacheFields: [{ name: 'Week ending' }, { name: 'Department' }, { name: 'Cases' }],
    rowFields: [1], colFields: [0], pageFields: [], compact: true, colGrandTotals: true, rowGrandTotals: true,
    dataFields: [{ fld: 2, subtotal: 'sum' }],
  };
  const read = (s, r, c) => ROWS[r]?.[c] ?? '';
  const dateFormatOf = (s, r, c) => (c === 0 ? 'dd/mm/yyyy' : null);
  const grid = computePivot(pivot, read, { dateFormatOf });
  assert.deepEqual(grid.formats.map((f) => [f.row, f.col, f.format]), [[0, 6, 'dd/mm/yyyy'], [0, 7, 'dd/mm/yyyy']]);
  assert.deepEqual(computePivot(pivot, read).formats, [], 'asked nothing of the source, the pivot wears nothing');
  const byMonth = computePivot({ ...pivot, cacheFields: [{ name: 'Week ending', group: 'months' }, ...pivot.cacheFields.slice(1)] }, read, { dateFormatOf });
  assert.deepEqual(byMonth.formats, [], 'By month keeps the months\' names');
  assert.equal(byMonth.cells.find((c) => c.row === 0 && c.col === 6).value, 'Jan');
});
