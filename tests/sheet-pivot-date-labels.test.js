/**
 * Dates in a PivotChart's labels, and in a compact PivotTable's joined row
 * labels, show as dates (B99). Step 4 (B68) made a date field's items wear
 * their date format where each stands alone in a heading cell; where an item
 * is part of a longer text, a chart's category or series name or a compact
 * layout's two levels joined in one cell, it was still written as its day
 * number (46025). The same test of a date field now writes it out in words,
 * in the format its source is shown in, so the three places agree.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';
import { computePivot } from '@rutba/ooxml/pivot';
import { OoxmlPackage } from '@rutba/ooxml/package';

// 46025 is Saturday 3 January 2026, 46032 the Saturday after.
const ROWS = [
  ['Week ending', 'Department', 'Cases'],
  [46025, 'Tins', 100],
  [46025, 'Drinks', 12],
  [46032, 'Tins', 47],
  [46032, 'Drinks', 20],
];

const shown = (view, r, c) => { const v = view.displayValue(r, c); return typeof v === 'string' ? v : v.text; };

const book = (code = 'dd/mm/yyyy') => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  for (let r = 1; r <= 4; r++) {
    view.select(r, 0);
    view.setFormat({ numberFormat: code });
  }
  return view;
};
const chartParts = (view) => view.pkg.partNames().filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p));
const cached = (xml, tag) => {
  const block = new RegExp('<c:' + tag + '>([\\s\\S]*?)</c:' + tag + '>').exec(xml)?.[1] ?? '';
  return [...block.matchAll(/<c:v>([^<]*)<\/c:v>/g)].map((m) => m[1]);
};
const seriesNames = (xml) => [...xml.matchAll(/<c:tx>[\s\S]*?<c:v>([^<]*)<\/c:v>[\s\S]*?<\/c:tx>/g)].map((m) => m[1]);

test('a compact pivot with two row levels writes the date in its joined labels', () => {
  // A pivot made here is laid out in tabular form; a compact one comes in a
  // file from Excel, so this one is made, saved and turned compact as Excel
  // writes it, then opened and refreshed.
  const made = book();
  made.createPivot({
    name: 'Weeks', source: 'Data!A1:C5', target: { sheet: 'Data', row: 0, col: 5 },
    rowFields: ['Department', 'Week ending'], dataFields: [{ field: 'Cases', subtotal: 'sum' }],
  });
  const pkg = OoxmlPackage.read(made.save());
  const part = pkg.partNames().find((p) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(p));
  pkg.write_(part, pkg.text(part).replace(' compact="0" compactData="0"', ''));
  const view = SheetView.open(pkg.write());
  view.refreshPivot('Weeks');
  const labels = [];
  for (let r = 1; r <= 4; r++) labels.push(shown(view, r, 5));
  assert.deepEqual(labels, [
    'Drinks \u2014 03/01/2026', 'Drinks \u2014 10/01/2026', 'Tins \u2014 03/01/2026', 'Tins \u2014 10/01/2026',
  ]);
  assert.ok(!labels.some((t) => /4602/.test(t)), 'no day number left in a label');
});

test('a PivotChart on a date field labels its categories with dates', () => {
  const view = book('d mmm yyyy');
  view.select(1, 0);
  view.createPivot({
    source: 'Data!A1:C5', rowFields: ['Week ending'], dataFields: [{ name: 'Cases', fn: 'SUM' }],
    chart: { kind: 'column' },
  });
  const [part] = chartParts(view);
  const xml = view.pkg.text(part);
  assert.deepEqual(cached(xml, 'cat'), ['3 Jan 2026', '10 Jan 2026']);
  const chart = view.render().drawings.find((d) => d.kind === 'chart');
  assert.match(chart.svg, /3 Jan 2026/, 'the drawn chart shows the date');
  assert.doesNotMatch(chart.svg, />46025</, 'and not its day number');
});

test('a date field in Columns names the chart series by its dates', () => {
  const view = book();
  view.select(1, 0);
  view.createPivot({
    source: 'Data!A1:C5', rowFields: ['Department'], colFields: ['Week ending'], dataFields: [{ name: 'Cases', fn: 'SUM' }],
    chart: { kind: 'column' },
  });
  const xml = view.pkg.text(chartParts(view)[0]);
  assert.deepEqual(seriesNames(xml), ['03/01/2026', '10/01/2026']);
  assert.deepEqual(cached(xml, 'cat').slice(0, 2), ['Drinks', 'Tins'], 'text categories are as they were');
});

test('Insert PivotChart on a pivot already made uses the same dates', () => {
  const view = book();
  view.createPivot({
    name: 'Weeks', source: 'Data!A1:C5', target: { sheet: 'Data', row: 0, col: 5 },
    rowFields: ['Week ending'], dataFields: [{ field: 'Cases', subtotal: 'sum' }],
  });
  view.select(1, 5);
  view.insertPivotChart({ kind: 'bar' });
  const xml = view.pkg.text(chartParts(view)[0]);
  assert.deepEqual(cached(xml, 'cat'), ['03/01/2026', '10/01/2026']);
});

test('the engine: the joined labels and the chart follow the date test, months and numbers do not change', () => {
  const pivot = {
    source: { sheet: 'Data', top: 0, left: 0, right: 2, bottom: 4 },
    location: { top: 0, left: 5 },
    cacheFields: [{ name: 'Week ending' }, { name: 'Department' }, { name: 'Cases' }],
    rowFields: [1, 0], colFields: [], pageFields: [], compact: true, colGrandTotals: true, rowGrandTotals: true,
    dataFields: [{ fld: 2, subtotal: 'sum' }],
  };
  const read = (s, r, c) => ROWS[r]?.[c] ?? '';
  const dateFormatOf = (s, r, c) => (c === 0 ? 'dd/mm/yyyy' : null);
  const grid = computePivot(pivot, read, { dateFormatOf });
  assert.deepEqual(grid.chart.categories, [
    'Drinks \u2014 03/01/2026', 'Drinks \u2014 10/01/2026', 'Tins \u2014 03/01/2026', 'Tins \u2014 10/01/2026',
  ]);
  const label = grid.cells.find((c) => c.row === 1 && c.col === 5).value;
  assert.equal(label, 'Drinks \u2014 03/01/2026');
  // Asked nothing of the source, the labels stay as before: day numbers.
  assert.equal(computePivot(pivot, read).chart.categories[0], 'Drinks \u2014 46025');
  // The 1904 date system counts from 1904: the same number is four years and a day later.
  assert.equal(computePivot(pivot, read, { dateFormatOf, date1904: true }).chart.categories[0], 'Drinks \u2014 04/01/2030');
  // Grouped by months, the month's name, as before.
  const byMonth = computePivot({ ...pivot, cacheFields: [{ name: 'Week ending', group: 'months' }, ...pivot.cacheFields.slice(1)] }, read, { dateFormatOf });
  assert.deepEqual(byMonth.chart.categories, ['Drinks \u2014 Jan', 'Tins \u2014 Jan']);
});
