/**
 * Insert, PivotTable from a cell inside a table that has a Total row (B83).
 * In 2.28.0 the source offered was the block of data round the cell, Total
 * row and all, so the total was counted as one more (blank) item and every
 * share "of grand total" came out half what it should be.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

const ROWS = [
  ['Item', 'Qty'],
  ['Gifts', 47],
  ['Cards', 30],
  ['Wraps', 58],
];

const withTotal = () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  view.select(1, 0);
  view.formatAsTable();
  view.setTotalRow(true);
  assert.equal(view.calc.getValue('Data', 4, 0), 'Total');
  return view;
};

test('the list offered for a PivotTable stops at the table\'s last data row', () => {
  const view = withTotal();
  view.select(2, 1);
  const list = view.listFields();
  assert.equal(list.ref, 'A1:B4');
  assert.equal(list.bottom, 3);
  assert.deepEqual(list.columns.map((c) => c.name), ['Item', 'Qty']);
});

test('the same from a cell on the Total row itself', () => {
  const view = withTotal();
  view.select(4, 0);
  assert.equal(view.listFields().ref, 'A1:B4');
});

test('a PivotTable made with no source named leaves the Total row out', () => {
  const view = withTotal();
  view.select(2, 0);
  view.createPivot({ name: 'P', target: { sheet: 'Data', row: 0, col: 4 }, rowFields: ['Item'], dataFields: [{ field: 'Qty', subtotal: 'sum' }] });
  const labels = [];
  for (let r = 1; r < 10; r++) {
    const v = view.calc.getValue('Data', r, 4);
    if (v === 'Grand Total') { labels.push(v); assert.equal(view.calc.getValue('Data', r, 5), 135); break; }
    if (v !== '' && v !== null && v !== undefined) labels.push(v);
  }
  assert.deepEqual(labels, ['Cards', 'Gifts', 'Wraps', 'Grand Total'], 'no blank item for the total');
});

test('a list that is not a table is still the block round the cell', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: [...ROWS, ['Total', 135]] }] }));
  view.select(1, 0);
  assert.equal(view.listFields().ref, 'A1:B5');
});
