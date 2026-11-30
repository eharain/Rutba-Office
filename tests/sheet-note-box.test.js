/**
 * A note shows in a box beside the cell (B67). In 2.28.0 a note came up
 * in the tooltip under the pointer, after the tooltip's wait, and went
 * where a tooltip goes. As in Excel, the pointer over a cell with a note
 * now opens the note at once in a pale yellow box beside the cell, a line
 * from the red corner to it, with its author in bold above the words; it
 * goes with the pointer or a scroll.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';

const src = readFileSync(new URL('../apps/desktop/renderer/apps/sheets.js', import.meta.url), 'utf8');
const between = (from, to) => src.slice(src.indexOf(from), src.indexOf(to, src.indexOf(from)));

test('the engine hands the window the note, with its author, on the cell it is on', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows: [['Item', 'Amount'], ['Ink', 2.5]] }] }));
  view.setNote({ row: 1, col: 1, author: 'Kim Lee', text: 'Check this figure\nagainst the ledger.' });
  const cell = view.render().cells.find((c) => c.row === 1 && c.col === 1);
  assert.deepEqual(cell.note, { author: 'Kim Lee', text: 'Check this figure\nagainst the ledger.' });
});

test('the pointer over a noted cell opens the box; leaving it, or a scroll, closes it', () => {
  const node = between('const cellNode = (cell, dy = 0, dx = 0) => {', '{spark ? sparkSvg(');
  assert.match(node, /onMouseEnter=\{cell\.note \? \(e\) => \{\s*const r = e\.currentTarget\.getBoundingClientRect\(\);\s*setNoteShown\(\{ ref: cell\.ref, note: cell\.note, top: r\.top, left: r\.left, right: r\.right, rtl: Boolean\(model\.rtl\) \}\);/);
  assert.match(node, /onMouseLeave=\{cell\.note \? \(\) => setNoteShown\(\(n\) => \(n\?\.ref === cell\.ref \? null : n\)\) : undefined\}/);
  assert.match(between('const onScroll = () => {', 'requestAnimationFrame(syncViewport)'), /setNoteShown\(null\);/);
});

test('an edit or a save, or the grid changing size, leaves the note open while the pointer is on its cell', () => {
  // Every edit and save hands the window a new document, and the grid's watch on its size is set up
  // again; its first call used to be taken for a scroll and shut the note under a pointer that had not moved.
  const effect = between('const onScroll = () => {', 'return () => {');
  assert.match(effect, /const ro = new ResizeObserver\(onResize\);/);
  assert.doesNotMatch(effect, /new ResizeObserver\(onScroll\)/);
  const resize = between('const onResize = () => {', 'el.addEventListener(');
  assert.doesNotMatch(resize, /setNoteShown\(null\)/);
  // Kept only on the copy of the cell the pointer is over, measured again where it now stands.
  assert.match(resize, /document\.querySelectorAll\('\.sh-cell:hover'\)\]\.find\(\(c\) => c\.dataset\.ref === n\.ref\);\s*if \(!over\) return null;/);
  assert.match(resize, /const r = over\.getBoundingClientRect\(\);/);
  assert.match(resize, /\{ \.\.\.n, top: r\.top, left: r\.left, right: r\.right \}/);
  assert.match(resize, /frame = requestAnimationFrame\(syncViewport\);/);
});

test('the note is no longer said in the tip', () => {
  const tip = between('const tipFor = (cell) => {', 'if (cell.link)');
  assert.match(tip, /if \(cell\.note\) return undefined;/);
  assert.doesNotMatch(tip, /cell\.note\.text/);
});

test('the box: beside the cell, its author in bold, the words as written, a line to the corner', () => {
  const box = between('{noteShown ? (() => {', "{dialog === 'note' ? (");
  assert.match(box, /className=\{`sh-note-box\$\{right \? '' : ' before'\}`\} role="note"/);
  assert.match(box, /\{noteShown\.note\.author \? <b>\{noteShown\.note\.author\}:<\/b> : null\}/);
  assert.match(box, /<span>\{noteShown\.note\.text\}<\/span>/);
  // On the side the sheet reads away from, and on the other where the window has no room.
  assert.match(box, /const right = noteShown\.rtl \? !roomLeft && roomRight : roomRight \|\| !roomLeft;/);
  assert.match(src, /\.sh-note-box \{ position: fixed;[^}]*background: #ffffe1;[^}]*white-space: pre-wrap;[^}]*pointer-events: none; \}/);
  assert.match(src, /\.sh-note-box::before \{ content: ''; position: absolute; top: 6px; left: -14px; width: 14px; border-top: 1px solid #5f5f5f; \}/);
});
