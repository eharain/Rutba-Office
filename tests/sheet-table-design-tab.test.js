/**
 * A click in a table made in Excel brings the Table Design tab (B92). In
 * 2.28.0 Worksheets had no Table Design tab: a table's style, its Total Row
 * and its banded rows were in Home's Format as Table menu alone, so a
 * person who clicked in a table from Excel looked for the tab Excel shows
 * and found nothing. The tab now comes while the active cell is in a table,
 * one made here or in Excel, and goes when it leaves.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SheetView } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

/** A table part as Excel 365 writes one, its extension namespaces and ids and all. */
const excelBook = () => {
  const wb = Workbook.open(buildXlsx({ sheets: [{ name: 'Data', rows: [['Item', 'Qty'], ['Ink', 4], ['Paper', 6]] }] }));
  wb.pkg.addPart('xl/worksheets/_rels/sheet1.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>'
    + '</Relationships>',
    'application/vnd.openxmlformats-package.relationships+xml');
  wb.pkg.addPart('xl/tables/table1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    + '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr xr3"'
    + ' xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"'
    + ' id="1" xr:uid="{6A0D3C4B-1C2D-4E5F-8A9B-0C1D2E3F4A5B}" name="Stock" displayName="Stock" ref="A1:B3">'
    + '<autoFilter ref="A1:B3" xr:uid="{1B2C3D4E-5F60-4718-92A3-B4C5D6E7F809}"/>'
    + '<tableColumns count="2"><tableColumn id="1" xr3:uid="{0A1B2C3D-4E5F-4607-8192-A3B4C5D6E7F8}" name="Item"/>'
    + '<tableColumn id="2" xr3:uid="{9F8E7D6C-5B4A-4392-8170-6F5E4D3C2B1A}" name="Qty"/></tableColumns>'
    + '<tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>'
    + '</table>',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml');
  return wb.save();
};

test('the engine says which table the active cell is in, for a table from Excel', () => {
  const view = SheetView.open(excelBook());
  view.select(1, 1);
  assert.deepEqual(view.render().activeTable, { name: 'Stock', style: 'TableStyleMedium9', stripes: true, totalRow: false, total: null });
  view.select(5, 5);
  assert.equal(view.render().activeTable, null, 'out of it, none');
  // And what the tab does works on it.
  view.select(1, 0);
  view.setTableStyle({ stripes: false });
  assert.equal(view.render().activeTable.stripes, false);
  view.setTotalRow(true);
  assert.equal(view.render().activeTable.totalRow, true);
});

const ribbon = readFileSync(new URL('../apps/desktop/renderer/apps/sheets/ribbon.js', import.meta.url), 'utf8');

test('the tab is there while the active cell is in a table', () => {
  assert.match(ribbon, /\.\.\.\(inTable \? \[\{ id: 'tableDesign', label: t\('common\.table-design'\), contextual: true \}\] : \[\]\),/);
});

test('it carries what Excel\'s does that this engine does: the name, the tools, the style options and the styles', () => {
  const tab = ribbon.slice(ribbon.indexOf("{tab === 'tableDesign' && inTable ? ("), ribbon.indexOf('{/* ── Shape Format (contextual)'));
  assert.ok(tab.length > 100, 'the tab has its groups');
  assert.match(tab, /<Group label=\{t\('common\.properties'\)\}>[\s\S]*\{inTable\.name\}/);
  assert.match(tab, /act\('pivotTable'\)/);
  assert.match(tab, /act\('removeDuplicates'\)/);
  assert.match(tab, /act\('slicer'\)/);
  assert.match(tab, /label=\{t\('common\.total-row'\)\} pressed=\{inTable\.totalRow\} onClick=\{\(\) => dispatch\(\{ op: 'setTotalRow' \}\)\}/);
  assert.match(tab, /label=\{t\('common\.banded-rows'\)\} pressed=\{inTable\.stripes\} onClick=\{\(\) => dispatch\(\{ op: 'setTableStyle', stripes: !inTable\.stripes \}\)\}/);
  assert.match(tab, /TABLE_STYLES\.map\(/);
  for (const style of ['TableStyleLight9', 'TableStyleMedium2', 'TableStyleDark1']) assert.match(ribbon, new RegExp(`\\['${style}'`));
});
