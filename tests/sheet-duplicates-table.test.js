/**
 * Remove Duplicates in a table (B284): the table ends at its last row
 * afterwards. Before, it kept an empty row at its foot for each row that
 * went, so a slicer listed "(blank)", Total Row stood a row too low, and a
 * Total Row already there was taken for data and added itself up. A formula
 * in a row that moved up still read the row it came from.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

const ROWS = [
  ['Name', 'Qty', 'Double'],
  ['Ann', 5, '=B2*2'],
  ['Bob', 7, '=B3*2'],
  ['Ann', 5, '=B4*2'],
  ['Cid', 9, '=B5*2'],
];
const open = ({ table = true } = {}) => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  view.select(1, 0);
  if (table) view.formatAsTable();
  view.select(1, 0);
  return view;
};
const refOf = (view) => view.workbook.tables()[0].ref;
const filterRef = (view) => /<autoFilter\b[^>]*?\sref="([^"]*)"/.exec(view.pkg.text(view.workbook.tables()[0].part))?.[1];
const row = (view, r, cols = 3) => Array.from({ length: cols }, (_, c) => view.calc.getValue('Data', r, c) ?? '');
const inputs = (view, r, cols = 3) => Array.from({ length: cols }, (_, c) => view.calc.getInput('Data', r, c) ?? '');

test('the table ends at its last row, and one undo brings the rows and the table back', () => {
  const view = open();
  const said = view.removeDuplicates({ columns: [0, 1] });
  assert.deepEqual({ removed: said.removed, kept: said.kept }, { removed: 1, kept: 3 });
  assert.equal(refOf(view), 'A1:C4');
  assert.equal(filterRef(view), 'A1:C4', 'its filter buttons cover the same rows');
  assert.deepEqual(row(view, 3), ['Cid', 9, 18]);
  assert.deepEqual(row(view, 4), ['', '', '']);
  assert.deepEqual(view.selection.range, { top: 0, left: 0, bottom: 3, right: 2 });
  view.undo();
  assert.equal(refOf(view), 'A1:C5');
  assert.deepEqual(row(view, 3), ['Ann', 5, 10]);
  assert.deepEqual(row(view, 4), ['Cid', 9, 18]);
  view.redo();
  assert.equal(refOf(view), 'A1:C4');
  assert.deepEqual(row(view, 3), ['Cid', 9, 18]);
});

test('Total Row turned on afterwards stands straight under the last row', () => {
  const view = open();
  view.removeDuplicates({ columns: [0, 1] });
  view.select(1, 0);
  view.setTotalRow(true);
  assert.equal(refOf(view), 'A1:C5');
  assert.equal(view.calc.getValue('Data', 4, 0), 'Total');
  assert.equal(view.calc.getValue('Data', 4, 2), 42);
});

test('a Total Row already there is not data: it moves up under the last row and totals what stays', () => {
  const view = open();
  view.setTotalRow(true);
  // A total typed with plain references follows the rows as well.
  view.setCell(5, 1, '=SUM(B2:B5)');
  view.select(1, 0);
  const said = view.removeDuplicates({ columns: [0, 1] });
  assert.deepEqual({ removed: said.removed, kept: said.kept }, { removed: 1, kept: 3 });
  assert.equal(refOf(view), 'A1:C5');
  assert.equal(filterRef(view), 'A1:C4', 'the filter stops above the Total Row');
  assert.deepEqual(row(view, 4), ['Total', 21, 42]);
  assert.equal(inputs(view, 4)[1], '=SUM(B2:B4)');
  assert.deepEqual(row(view, 5), ['', '', '']);
  view.undo();
  assert.equal(refOf(view), 'A1:C6');
  assert.deepEqual(row(view, 5), ['Total', 26, 52]);
});

test('what stands under and beside the table stays where it is', () => {
  const view = open();
  view.setCell(2, 3, 'beside');
  view.setCell(6, 0, 'Under');
  view.select(1, 0);
  assert.equal(view.duplicatesPlan().range, 'A1:C5');
  view.removeDuplicates({ columns: [0, 1] });
  assert.equal(view.calc.getValue('Data', 2, 3), 'beside');
  assert.equal(view.calc.getValue('Data', 6, 0), 'Under');
});

test('the plan is the table, its heading row its own; a selection of all its rows is the table as well', () => {
  const view = open();
  const plan = view.duplicatesPlan();
  assert.deepEqual([plan.range, plan.header, plan.table], ['A1:C5', true, true]);
  assert.equal(open({ table: false }).duplicatesPlan().table, false);
  for (const [top, bottom] of [[0, 4], [1, 4]]) {
    const picked = open();
    picked.selection.collapseTo(top, 0);
    picked.selection.extendTo(bottom, 2);
    // Said to have no headings: a table's headings are never data.
    picked.removeDuplicates({ columns: [0, 1], header: false });
    assert.equal(refOf(picked), 'A1:C4', 'rows ' + top + ' to ' + bottom);
    assert.deepEqual(row(picked, 0), ['Name', 'Qty', 'Double']);
  }
  // Some of its rows are only those rows: the table is as long as it was.
  const some = open();
  some.selection.collapseTo(1, 0);
  some.selection.extendTo(3, 2);
  some.removeDuplicates({ columns: [0, 1] });
  assert.equal(refOf(some), 'A1:C5');
  assert.deepEqual(row(some, 4), ['Cid', 9, 18]);
});

test('a filter on the table hides the rows it holds now, and none under the table', () => {
  const view = open();
  const name = view.workbook.tables()[0].name;
  view.applyFilter(name, 'Name', ['Ann', 'Bob']);
  assert.deepEqual([...view.geometry.get('Data').hiddenRows], [4]);
  view.select(1, 0);
  view.removeDuplicates({ columns: [0, 1] });
  assert.equal(refOf(view), 'A1:C4');
  assert.deepEqual([...view.geometry.get('Data').hiddenRows], [3], 'Cid, a row higher');
  view.undo();
  assert.deepEqual([...view.geometry.get('Data').hiddenRows], [4]);
});

test('saved and opened again the table is as short, and a slicer has no (blank) to list', () => {
  const view = open();
  view.removeDuplicates({ columns: [0, 1] });
  const again = SheetView.open(view.save());
  again.select(1, 0);
  assert.equal(refOf(again), 'A1:C4');
  const options = again.filterOptions(again.workbook.tables()[0].name, 'Name');
  assert.deepEqual((options.values ?? options.options ?? options).map((v) => v.text ?? v.value ?? v), ['Ann', 'Bob', 'Cid']);
});

test('a formula in a row that moves up reads its own row, in a plain list too', () => {
  const view = open({ table: false });
  view.removeDuplicates({ columns: [0, 1] });
  assert.deepEqual(inputs(view, 3), ['Cid', 9, '=B4*2']);
  assert.deepEqual(row(view, 3), ['Cid', 9, 18]);
  assert.deepEqual(view.selection.range, { top: 0, left: 0, bottom: 4, right: 2 }, 'a plain list stays selected as it was');
});
