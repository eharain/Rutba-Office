// Read Aloud from the selection (S25): with words selected, the reading
// starts at the first selected word, reads the selection and carries on to
// the end; with nothing selected it starts where it did before. One rule
// (read-aloud/start.js) the reader applies for every app.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { fromSource, itemsFrom, lineIndexAt, offsetOfSelected, wordStartAt } from '../apps/desktop/renderer/read-aloud/start.js';
import { offsetIn, selectionStart, textOf } from '../apps/desktop/renderer/read-aloud/selection.js';
import { linesOf } from '@rutba/studio/spoken';

const here = path.dirname(fileURLToPath(import.meta.url));
const out = await esbuild.build({
  stdin: { contents: "export { createReader, itemsOf } from './apps/desktop/renderer/read-aloud/reader.js';", resolveDir: path.join(here, '..'), loader: 'js' },
  bundle: true,
  format: 'esm',
  platform: 'node',
  write: false,
  logLevel: 'silent',
  loader: { '.js': 'jsx', '.css': 'empty' },
  jsx: 'automatic',
  external: ['react', 'react-dom', 'react/jsx-runtime'],
});
const bundled = path.join(here, '..', 'node_modules', `.read-aloud-start-${process.pid}.mjs`);
fs.writeFileSync(bundled, out.outputFiles[0].text);
let createReader, itemsOf;
try { ({ createReader, itemsOf } = await import(`file://${bundled.replace(/\\/g, '/')}`)); } finally { fs.rmSync(bundled, { force: true }); }

test('a selection that begins inside a word starts at that word; one in spaces at the next word', () => {
  const s = 'The report counts returned goods.';
  assert.equal(wordStartAt(s, s.indexOf('port')), s.indexOf('report'));
  assert.equal(wordStartAt(s, s.indexOf('counts')), s.indexOf('counts'));
  assert.equal(wordStartAt(s, s.indexOf(' counts')), s.indexOf('counts'));
  assert.equal(wordStartAt("it's done", 3), 0, 'a word with an apostrophe is one word');
  assert.equal(wordStartAt('BD-252 is late', 4), 0, 'a code with a hyphen is one word');
  assert.equal(wordStartAt(s, 0), 0);
  assert.equal(wordStartAt(s, 999), s.length);
});

test('the sentences from the selection on: earlier pieces and sentences left out, the first cut at its word', () => {
  const pieces = [
    { text: 'First paragraph. It has two sentences.', source: { block: 0 } },
    { text: 'Second paragraph here. The figures inside it told a story. Last one.', source: { block: 1 } },
    { text: 'Third paragraph.', source: { block: 2 } },
  ];
  const items = itemsOf(pieces);
  const offset = pieces[1].text.indexOf('ures inside');
  const from = itemsFrom(items, { piece: 1, offset });
  assert.deepEqual(from.map((i) => i.text), ['figures inside it told a story.', 'Last one.', 'Third paragraph.']);
  // Offsets stay offsets into the piece's text, so the highlight starts at the selected word.
  assert.equal(pieces[1].text.slice(from[0].start, from[0].end), 'figures inside it told a story.');
  assert.equal(itemsFrom(items, null), items, 'nothing selected: all of it');
  // A selection between two sentences starts at the next.
  const between = pieces[1].text.indexOf(' The figures');
  assert.equal(itemsFrom(items, { piece: 1, offset: between })[0].text, 'The figures inside it told a story.');
  assert.deepEqual(fromSource(pieces, (s) => s.block === 2, 3), { piece: 2, offset: 3 });
  assert.equal(fromSource(pieces, (s) => s.block === 9, 0), null);
});

test('the reader starts at the selected word and carries on to the end; nothing selected reads from the first', async () => {
  globalThis.SpeechSynthesisUtterance = class { constructor(text) { this.text = text; } };
  const heard = [];
  const synth = { getVoices: () => [{ name: 'David', lang: 'en-US' }], speak: (u) => heard.push(u), cancel() {}, pause() {}, resume() {} };
  const shell = { store: { get: async ({ fallback }) => fallback, set: async () => {} } };
  const reader = createReader({ shell, synth });
  const pieces = [{ text: 'One two. Three four five. Six.', source: { block: 0 } }, { text: 'Seven.', source: { block: 1 } }];
  const told = [];
  await reader.read(pieces, { from: { piece: 0, offset: pieces[0].text.indexOf('our') }, onSentence: (it) => told.push(it) });
  assert.equal(heard[0].text, 'four five.');
  assert.equal(told[0].start, pieces[0].text.indexOf('four'));
  // The next sentence is queued behind it, and the rest follow as each ends.
  assert.equal(heard[1].text, 'Six.');
  heard[0].onend();
  heard[1].onend();
  assert.deepEqual(heard.map((u) => u.text), ['four five.', 'Six.', 'Seven.']);
  heard.length = 0;
  await reader.read(pieces);
  assert.equal(heard[0].text, 'One two.');
});

test('a selection found again in the text a view reads, nearest where it was', () => {
  const page = 'Costs rose too. Costs rose\nagain later. Costs rose once more.';
  assert.equal(offsetOfSelected(page, 'Costs rose again', 14), page.indexOf('Costs rose\nagain'));
  assert.equal(offsetOfSelected(page, 'Costs rose', 40), page.lastIndexOf('Costs rose'));
  assert.equal(offsetOfSelected(page, 'not there', 0), -1);
  assert.equal(offsetOfSelected(page, '(a+b)*', 0), -1, 'marks in the selection are taken as they are');
});

test("a title's spoken lines start at the line the selection begins in", () => {
  const text = 'First line\n\n  \nSecond line\nThird line';
  assert.equal(lineIndexAt(text, 0, linesOf), 0);
  assert.equal(lineIndexAt(text, text.indexOf('ond'), linesOf), 1);
  assert.equal(lineIndexAt(text, text.indexOf('  '), linesOf), 1, 'a line left out counts as the next');
  assert.equal(lineIndexAt(text, text.indexOf('Third') + 2, linesOf), 2);
  assert.equal(lineIndexAt(`a${String.fromCharCode(0x2028)}b`, 2, linesOf), 1);
});

test("the page selection's start as an offset into the text layer, line breaks counted", () => {
  const text = (v) => ({ nodeType: 3, nodeValue: v, childNodes: [] });
  const el = (name, kids, cls = '') => {
    const n = { nodeType: 1, nodeName: name, childNodes: kids, classList: { contains: (c) => cls.split(' ').includes(c) } };
    for (const k of kids) k.parentNode = n;
    return n;
  };
  const a = text('Sales rose by ');
  const b = text('twelve percent');
  const c = text('over three months.');
  const layer = el('DIV', [el('SPAN', [a]), el('SPAN', [b]), el('BR', []), el('SPAN', [c])], 'textLayer');
  assert.equal(textOf(layer), 'Sales rose by twelve percent\nover three months.');
  assert.equal(offsetIn(layer, b, 3), 'Sales rose by twe'.length);
  assert.equal(offsetIn(layer, c, 0), 'Sales rose by twelve percent\n'.length);
  assert.equal(offsetIn(layer, layer, 2), 'Sales rose by twelve percent'.length, 'an element and a child index');
  const sel = (container, offset, words) => ({ isCollapsed: false, rangeCount: 1, getRangeAt: () => ({ startContainer: container, startOffset: offset }), toString: () => words });
  const found = selectionStart(sel(b, 0, 'twelve percent over'), (n) => n.classList?.contains('textLayer'));
  assert.equal(found.element, layer);
  assert.equal(found.offset, 14);
  assert.equal(selectionStart({ isCollapsed: true, rangeCount: 1 }, () => true), null, 'nothing selected');
  assert.equal(selectionStart(sel(b, 0, 'x'), (n) => n.classList?.contains('other')), null, 'not in a text layer');
});

test("the system's voice is handed the pronunciation list's sayings; the sentence told is the screen's words (S32)", async () => {
  globalThis.SpeechSynthesisUtterance = class { constructor(text) { this.text = text; } };
  const heard = [];
  const synth = { getVoices: () => [], speak: (u) => heard.push(u), cancel() {}, pause() {}, resume() {} };
  const shell = { store: { get: async ({ key, fallback }) => (key === 'speech.pronunciations' ? [{ word: 'PMT', say: 'P M T', matchCase: true }] : fallback), set: async () => {} } };
  const reader = createReader({ shell, synth });
  const told = [];
  await reader.read([{ text: 'The PMT is due.', source: {} }], { onSentence: (it) => told.push(it.text) });
  assert.equal(heard[0].text, 'The P M T is due.');
  assert.deepEqual(told, ['The PMT is due.']);
});
