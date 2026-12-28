/**
 * "Show values as" in a PivotTable (B70). Built in 2.28.0 under B56: each
 * value field in the PivotTable Fields pane has a Show Values As list (No
 * Calculation, % of Grand Total, % of Row Total, % of Column Total, the
 * difference from the item before), worked out by the engine, written as
 * Excel writes it and read back; tests/sheet-pivot-sort-show.test.js
 * holds those. What was missing: a pivot from Excel that shows a value in
 * a way this editor does not work out (a running total, a rank, % of a
 * parent) was refreshed as plain sums, a wrong figure without a word. Such
 * a pivot now keeps Excel's figures and says why it is not recomputed, as
 * one with a summary the editor cannot compute always has.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SheetView } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

const ROWS = [['Region', 'Qty'], ['North', 4], ['South', 6], ['North', 3], ['East', 2]];
const made = () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  view.createPivot({ name: 'Sales', source: 'Data!A1:B5', target: { sheet: 'Data', row: 0, col: 4 }, rowFields: ['Region'], dataFields: [{ field: 'Qty', subtotal: 'sum' }] });
  return view;
};
/** The workbook with its pivot's value field rewritten as Excel would write `field`. */
const asExcelWrote = (view, field) => {
  const wb = Workbook.open(view.save());
  const part = view.pivots().find((p) => p.name === 'Sales').part;
  wb.pkg.write_(part, wb.pkg.text(part).replace(/<dataField\b[^>]*?\/>/, () => field));
  return SheetView.open(wb.save());
};
const cellsOf = (view) => {
  const out = [];
  for (let r = 0; r < 6; r++) out.push(view.calc.getValue('Data', r, 5));
  return out;
};

test('what B56 built is there: the pane\'s list, the five ways, and the engine that works them out', () => {
  const pane = readFileSync(new URL('../apps/desktop/renderer/apps/sheets/pivot-fields.js', import.meta.url), 'utf8');
  assert.match(pane, /export const SHOW_AS = \[\['normal', [^\]]+\], \['percentOfTotal', [^\]]+\], \['percentOfRow', [^\]]+\], \['percentOfCol', [^\]]+\], \['difference', [^\]]+\]\];/);
  assert.match(pane, /<select className="sh-pf-show" value=\{item\.showAs \|\| 'normal'\}/);
  const view = made();
  view.setPivotLayout('Sales', { rows: ['Region'], values: [{ field: 'Qty', subtotal: 'sum', showAs: 'percentOfTotal' }] });
  assert.equal(view.render().pivots.find((p) => p.name === 'Sales').valueFields[0].showAs, 'percentOfTotal');
  assert.equal(view.calc.getValue('Data', 1 + ['East', 'North', 'South'].indexOf('East'), 5), 2 / 15);
});

test('a running total from Excel keeps Excel\'s figures and is not refreshed as plain sums', () => {
  const view = made();
  const sums = cellsOf(view);
  const running = asExcelWrote(view, '<dataField name="Running Qty" fld="1" showDataAs="runTotal" baseField="0" baseItem="0" baseItem2="0"/>');
  const pivot = running.pivots().find((p) => p.name === 'Sales');
  assert.match(pivot.unsupported, /shows a value as "runTotal", which this editor cannot compute/);
  assert.throws(() => running.refreshPivot('Sales'), /runTotal/);
  assert.deepEqual(cellsOf(running), sums, 'the cells are as the file has them');
});

test('Excel 2010\'s ways, in the field\'s extension, likewise', () => {
  const view = made();
  const parent = asExcelWrote(view, '<dataField name="% of Parent" fld="1" baseField="0" baseItem="0"><extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataField pivotShowAs="percentOfParentRow"/></ext></extLst></dataField>');
  assert.match(parent.pivots().find((p) => p.name === 'Sales').unsupported, /percentOfParentRow/);
});

test('the ways this editor works out still open and refresh as before', () => {
  const view = made();
  for (const field of [
    '<dataField name="Sum of Qty" fld="1" baseField="0" baseItem="0"/>',
    '<dataField name="Share" fld="1" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"/>',
    '<dataField name="Change" fld="1" showDataAs="difference" baseField="0" baseItem="1048828"/>',
    '<dataField name="Plain" fld="1" baseField="0" baseItem="0"><extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataField pivotShowAs="normal"/></ext></extLst></dataField>',
  ]) {
    const opened = asExcelWrote(view, field);
    assert.equal(opened.pivots().find((p) => p.name === 'Sales').unsupported, null, field);
    opened.refreshPivot('Sales');
  }
  // The difference from a named item, not the one before, is not worked out here either.
  const named = asExcelWrote(view, '<dataField name="Change" fld="1" showDataAs="difference" baseField="0" baseItem="1"/>');
  assert.match(named.pivots().find((p) => p.name === 'Sales').unsupported, /"difference"/);
});

/** Three pivots: Run on the first sheet, a running total from Excel that is left alone; Sales beside it and Other on the second sheet, which are not. */
const three = () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }, { name: 'Two', rows: [['x']] }] }));
  const pivot = (name, sheet, col) => {
    view.selectSheet(sheet);
    view.createPivot({ name, source: 'Data!A1:B5', target: { sheet, row: 0, col }, rowFields: ['Region'], dataFields: [{ field: 'Qty', subtotal: 'sum' }] });
  };
  pivot('Run', 'Data', 8);
  pivot('Sales', 'Data', 4);
  pivot('Other', 'Two', 4);
  view.selectSheet('Data');
  const wb = Workbook.open(view.save());
  const part = view.pivots().find((p) => p.name === 'Run').part;
  wb.pkg.write_(part, wb.pkg.text(part).replace(/<dataField\b[^>]*?\/>/, () => '<dataField name="Running Qty" fld="1" showDataAs="runTotal" baseField="0" baseItem="0" baseItem2="0"/>'));
  const opened = SheetView.open(wb.save());
  opened.selectSheet('Data');
  return opened;
};
const WHY = '"Run" cannot be refreshed here: it shows a value as "runTotal", which this editor cannot compute';

test('Refresh All refreshes every pivot it can, on every sheet, and names the one left alone with the reason (B278)', () => {
  const view = three();
  const total = (sheet, col) => view.calc.getValue(sheet, 4, col);
  const before = { Sales: total('Data', 5), Other: total('Two', 5), Run: total('Data', 9) };
  assert.deepEqual(before, { Sales: 15, Other: 15, Run: 15 });
  view.setCell(1, 1, 14);
  const said = view.refreshPivot();
  assert.equal(said.refreshed, 2);
  assert.equal(said.left.length, 1);
  assert.ok(said.left[0].startsWith(WHY), said.left[0]);
  assert.deepEqual({ Sales: total('Data', 5), Other: total('Two', 5), Run: total('Data', 9) }, { Sales: 25, Other: 25, Run: 15 });
  assert.equal(view.activeSheet, 'Data', 'the sheet in front stays in front');
  view.undo(); view.undo();
  assert.deepEqual({ Sales: total('Data', 5), Other: total('Two', 5) }, { Sales: 15, Other: 15 }, 'and each is taken back');
});

test('Refresh All with nothing left alone says so', () => {
  const view = made();
  const said = view.refreshPivot();
  assert.equal(said.refreshed, 1);
  assert.deepEqual(said.left, []);
});
