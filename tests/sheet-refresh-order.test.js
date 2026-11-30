/**
 * Refresh All runs the queries in the order they depend on each other (B77).
 * In 2.28.0 every query was run against the workbook as it stood before the
 * refresh and then all were loaded, so a query built on a table another
 * query fills (Cases by department, grouped from the Deliveries table) still
 * showed the old figures after one Refresh All; only a second one caught up.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { buildXlsx } from '@rutba/ooxml/build';
import { SheetView } from '@rutba/sheet-view';
import { refreshOrder } from '../packages/sheet-view/src/query-load.js';

let csv = 'Department,Cases\nTins,100\nTins,38\n';
const read = () => csv;

/** The grouped query first in the list, as a person may well have made them. */
const book = () => {
  const view = new SheetView(buildXlsx({ sheets: [{ name: 'Start', rows: [['Deliveries come from a file']] }] }));
  csv = 'Department,Cases\nTins,100\nTins,38\n';
  const deliveries = view.addQuery({ name: 'Deliveries', source: { kind: 'csv', path: 'deliveries.csv' }, steps: [{ kind: 'promoteHeaders' }, { kind: 'changeType', column: 'Cases', type: 'number' }], read });
  view.addQuery({
    name: 'Cases by department',
    source: { kind: 'table', table: deliveries.load.table },
    steps: [{ kind: 'groupBy', columns: ['Department'], aggregations: [{ fn: 'sum', column: 'Cases', name: 'Cases' }] }],
    read,
  });
  return view;
};
const rowsOf = (view, sheet) => {
  const out = [];
  for (let r = 1; r < 10; r++) {
    const a = view.calc.getValue(sheet, r, 0);
    if (a === '' || a === null || a === undefined) break;
    out.push([a, view.calc.getValue(sheet, r, 1)]);
  }
  return out;
};

test('one Refresh All brings a query built on another query\'s table up to date', () => {
  const view = book();
  assert.deepEqual(rowsOf(view, 'Cases by department'), [['Tins', 138]]);
  csv = 'Department,Cases\nTins,100\nTins,47\nDrinks,12\n';
  assert.equal(view.refreshQueries({ read }), 2);
  assert.deepEqual(rowsOf(view, 'Deliveries'), [['Tins', 100], ['Tins', 47], ['Drinks', 12]]);
  assert.deepEqual(rowsOf(view, 'Cases by department'), [['Tins', 147], ['Drinks', 12]], 'Tins 147 and the new Drinks row, at the first click');
  view.undo();
  assert.deepEqual(rowsOf(view, 'Cases by department'), [['Tins', 138]], 'one undo takes the whole refresh back');
});

test('the order: a query after the one that fills its table, else as listed', () => {
  const a = { id: 'a', name: 'Grouped', source: { kind: 'table', table: 'Deliveries' }, steps: [], load: { sheet: 'Grouped', table: 'Grouped' } };
  const b = { id: 'b', name: 'Deliveries', source: { kind: 'csv', path: 'x.csv' }, steps: [], load: { sheet: 'Deliveries', table: 'Deliveries' } };
  const c = { id: 'c', name: 'Merged', source: { kind: 'range', sheet: 'Start', ref: 'A1:B3' }, steps: [{ kind: 'merge', with: { kind: 'range', sheet: 'Grouped', ref: 'A1:B9' } }], load: { sheet: 'Merged', table: 'Merged' } };
  const d = { id: 'd', name: 'Alone', source: { kind: 'range', sheet: 'Start', ref: 'A1:A2' }, steps: [], load: { sheet: 'Alone', table: 'Alone' } };
  assert.deepEqual(refreshOrder([c, a, d, b]).map((q) => q.id), ['b', 'a', 'c', 'd'], 'a merge step\'s other table counts too');
  assert.deepEqual(refreshOrder([d, b]).map((q) => q.id), ['d', 'b'], 'queries that do not touch keep their order');
  const ring1 = { ...a, id: 'r1', source: { kind: 'table', table: 'R2' }, load: { sheet: 'R1', table: 'R1' } };
  const ring2 = { ...a, id: 'r2', source: { kind: 'table', table: 'r1' }, load: { sheet: 'R2', table: 'R2' } };
  assert.deepEqual(refreshOrder([ring1, ring2, d]).map((q) => q.id).sort(), ['d', 'r1', 'r2'], 'a ring does not hang');
});

test('a source that cannot be read changes nothing', () => {
  const view = book();
  csv = 'Department,Cases\nTins,100\n';
  assert.throws(() => view.refreshQueries({ read: () => { throw new Error('The file is not there'); } }), /not there/);
  assert.deepEqual(rowsOf(view, 'Cases by department'), [['Tins', 138]]);
  assert.deepEqual(rowsOf(view, 'Deliveries'), [['Tins', 100], ['Tins', 38]]);
});
