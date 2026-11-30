/**
 * The page-break view pages by the region's paper or the one last chosen
 * (B66). A workbook whose file names no paper was paged as A4 in the
 * page-break and page layout views, while a print of it starts on the
 * paper last chosen here or else the region's (Letter in the US). The
 * window now tells the workbook that paper, and the views page on it; a
 * file that names its paper keeps it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';
import { readPageSetup, writePageSetup } from '@rutba/sheet-view/print';

const rows = [['Week', 'Cases']];
for (let i = 1; i <= 200; i++) rows.push(['Week ' + i, i * 3]);
const firstBreak = (view) => view.pageBreakPreview().rows[0]?.row ?? view.pageBreakPreview().rows[0]?.y;

test('a file that names no paper is paged on the paper the window says', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  const a4 = firstBreak(view);
  view.setUnstatedPaper('Letter');
  const letter = firstBreak(view);
  assert.ok(letter < a4, `Letter is shorter than A4, so its first page ends sooner (${letter} < ${a4})`);
  view.setUnstatedPaper('A4');
  assert.equal(firstBreak(view), a4);
  view.setUnstatedPaper('Legal');
  assert.ok(firstBreak(view) > a4, 'Legal is longer');
  view.setUnstatedPaper('No such paper');
  assert.equal(firstBreak(view), a4, 'a paper not known: A4 as before');
});

test('a file that names its paper keeps it', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  writePageSetup(view, 'S', { paper: 'A4' });
  assert.equal(readPageSetup(view, 'S').paperStated, true);
  const a4 = firstBreak(view);
  view.setUnstatedPaper('Letter');
  assert.equal(firstBreak(view), a4, 'A4 named in the file stands');
  writePageSetup(view, 'S', { paper: 'Letter' });
  view.setUnstatedPaper('A4');
  assert.ok(firstBreak(view) < a4, 'and so does Letter named there');
});

test('the window says it on opening and after the print dialog, and saying it marks nothing unsaved', () => {
  const read = (rel) => readFileSync(new URL('../' + rel, import.meta.url), 'utf8');
  const main = read('apps/desktop/main/documents.js');
  assert.match(main, /unstatedPaper: \(v, a\) => v\.setUnstatedPaper\(a\.paper\)/);
  assert.match(main, /const CLEAN_OPS = new Set\(\['unstatedPaper',/);
  const src = read('apps/desktop/renderer/apps/sheets.js');
  const effect = src.slice(src.indexOf("const printOpen = dialog === 'print';"), src.indexOf('}, [doc?.id, printOpen, shell]);') + 40);
  assert.match(effect, /paperToStartOn\(shell\)/);
  assert.match(effect, /\{ op: 'unstatedPaper', paper \}/);
  assert.match(effect, /if \(!doc\?\.id \|\| printOpen\) return undefined;/);
});
