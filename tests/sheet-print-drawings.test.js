/**
 * Print and Save as PDF carry charts and slicers, not the cells alone
 * (B86). In 2.28.0 a sheet's print was a table of its cells: a chart, a
 * shape or a slicer on the sheet was left off the paper and out of the PDF,
 * which is made from the same pages. Each drawing now goes on the page its
 * cells are printed on, at its place over them, drawn for white paper.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';
import { printHtml } from '@rutba/sheet-view/print';

const ROWS = [['Month', 'Shop', 'Online'], ['Jan', 120, 60], ['Feb', 80, 75], ['Mar', 95, 110]];
const charted = (extra = []) => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: [...ROWS, ...extra] }] }));
  view.select(1, 1);
  view.insertChart({ kind: 'column', title: 'Takings' });
  return view;
};
const pages = (html) => html.split('<section class="page').slice(1);

test('a chart on the sheet is on the printed page, drawn as on the screen', () => {
  const view = charted();
  // The chart stands beside the data: the print runs on to take it in.
  assert.ok(view.printedBounds().maxCol > view.calc.usedBounds('Data').maxCol);
  const html = printHtml(view, { orientation: 'landscape' });
  const [page] = pages(html);
  assert.equal(pages(html).length, 1);
  assert.match(page, /<div class="drawings"[^>]*><div class="scaled"[^>]*><div class="drawing" style="left:-?\d+px;top:-?\d+px;width:\d+px;height:\d+px"><svg/);
  assert.match(page, /Takings/, 'its title is on the paper');
  // Drawn as for paper, even with the window dark.
  const dark = charted();
  dark.mode = 'dark';
  const shown = dark.drawingsToPrint();
  assert.equal(shown.length, 1);
  assert.equal(shown[0].kind, 'chart');
  assert.ok(shown[0].svg.startsWith('<svg'));
});

test('a slicer is printed with its caption and buttons, the chosen ones shaded', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Sales', rows: [['Region', 'Units'], ['North', 10], ['South', 20], ['East', 7]] }] }));
  view.select(1, 0);
  view.formatAsTable({ style: 'TableStyleMedium2', stripes: true });
  view.insertSlicers({ fields: ['Region'] });
  view.setSlicerSelection({ name: view.render().drawings.find((d) => d.slicer).slicer.name, values: ['North'] });
  const html = printHtml(view, {});
  assert.match(html, /<div class="slicer"[^>]*><div class="caption">Region<\/div>/);
  assert.match(html, /<div class="item on"[^>]*>North<\/div>/);
  assert.match(html, /<div class="item off[^"]*"[^>]*>South<\/div>/);
});

test('a drawing is on the pages its cells are on, and nowhere else', () => {
  // A long sheet: the chart sits by the first rows, so page one carries it and the last page does not.
  const extra = [];
  for (let i = 0; i < 200; i++) extra.push(['Row ' + i, i, i]);
  const view = charted(extra);
  const all = pages(printHtml(view, {}));
  assert.ok(all.length > 2);
  assert.match(all[0], /class="drawing"/);
  assert.doesNotMatch(all[all.length - 1], /class="drawing"/);
  // A hidden drawing is not printed, as in Excel.
  const d = view.drawings.get('Data')[0];
  d.hidden = true;
  assert.doesNotMatch(printHtml(view, {}), /class="drawing"/);
});

test('a sheet with no drawings prints as before', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: ROWS }] }));
  assert.doesNotMatch(printHtml(view, {}), /class="drawings"/);
});

test('the scale a fit-to-page print uses shrinks the drawings with the cells', () => {
  const extra = [];
  for (let i = 0; i < 200; i++) extra.push(['Row ' + i, i, i]);
  const view = charted(extra);
  const html = printHtml(view, { fit: 'page' });
  const scale = Number(/class="scaled" style="transform:scale\(([\d.]+)\)"/.exec(html)?.[1]);
  assert.ok(scale > 0 && scale < 1, 'shrunk as the cells are: ' + scale);
});
