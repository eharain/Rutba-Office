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
import { asOneUtterance } from '../apps/desktop/renderer/read-aloud/sound.js';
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

// A Windows voice as the reader sees it: what it was handed, and the events a test sends.
function windowsReader({ store = {}, platform = 'win32', voices = [{ name: 'George', lang: 'en-GB' }, { name: 'Hazel', lang: 'en-GB' }] } = {}) {
  globalThis.SpeechSynthesisUtterance = class { constructor(text) { this.text = text; } };
  const heard = [];
  const calls = { cancel: 0 };
  const synth = { getVoices: () => voices, speak: (u) => heard.push(u), cancel() { calls.cancel += 1; }, pause() {}, resume() {} };
  const shell = { win: { state: async () => ({ platform }) }, store: { get: async ({ key, fallback }) => store[key] ?? fallback, set: async () => {} } };
  const told = [];
  let ended = 0;
  const states = [];
  const reader = createReader({ shell, synth, onState: (s) => states.push(s) });
  const read = (pieces, o = {}) => reader.read(pieces, { onSentence: (it) => told.push(it.text), onEnd: () => { ended += 1; }, ...o });
  const say = (u, words) => u.onboundary({ name: 'word', charIndex: u.text.indexOf(words) });
  return { reader, read, heard, told, say, calls, states, ended: () => ended };
}

test('a Windows voice is handed the sentences joined by commas, and the words it comes to tell which is read (B181)', async () => {
  const { reader, read, heard, told, say, ended } = windowsReader();
  await read([{ text: 'One is here. Is two here?', source: { block: 0 } }, { text: 'A heading', source: { block: 1 } }, { text: 'These follow:', source: { block: 2 } }, { text: 'Last one.', source: { block: 3 } }]);
  assert.equal(heard.length, 1, 'one utterance: the quiet between two is over a second');
  assert.equal(heard[0].text, 'One is here., Is two here?, A heading, These follow: Last one.');
  heard[0].onstart();
  say(heard[0], 'One');
  assert.deepEqual(told, ['One is here.']);
  say(heard[0], 'here.');
  assert.equal(told.length, 1, 'a word inside a sentence moves nothing');
  say(heard[0], 'Is two');
  say(heard[0], 'two');
  assert.deepEqual(told, ['One is here.', 'Is two here?']);
  assert.equal(reader.state().index, 1);
  say(heard[0], 'Last');
  assert.equal(reader.state().index, 4);
  heard[0].onend();
  assert.equal(ended(), 1);
  assert.equal(reader.state().playing, false);
});

test('which system it is comes from the window\'s state, as the shell tells it; elsewhere the sentences go one by one', async () => {
  const ipc = fs.readFileSync(new URL('../packages/office-shell/src/electron/ipc.js', import.meta.url), 'utf8');
  assert.match(ipc, /state: \(_p, win\)[\s\S]{0,300}platform: process\.platform/, 'the state the shell answers with');
  const { read, heard } = windowsReader({ platform: 'darwin' });
  await read([{ text: 'One here. Two here.', source: {} }]);
  assert.equal(heard[0].text, 'One here.');
});

test('the count of sentences grows as text arrives, also while the reading is paused', async () => {
  const { reader, read, heard, states } = windowsReader();
  let go;
  const wait = new Promise((r) => { go = r; });
  const rest = (async function* later() { await wait; yield [{ text: 'Two here.', source: {} }]; yield [{ text: 'Three here.', source: {} }]; })();
  await read([{ text: 'One here.', source: {} }], { rest });
  heard[0].onstart();
  reader.pause();
  go();
  await new Promise((r) => { setTimeout(r, 10); });
  assert.equal(states.at(-1).count, 3);
  assert.equal(states.at(-1).paused, true);
});

test('a step, a new speed or Stop while a Windows voice reads joined sentences starts from the right one', async () => {
  const { reader, read, heard, told, say } = windowsReader();
  await read([{ text: 'One here. Two here. Three here. Four here.', source: {} }]);
  heard[0].onstart();
  say(heard[0], 'Two');
  reader.forward();
  assert.equal(heard.at(-1).text, 'Three here., Four here.');
  const old = heard[0];
  old.onboundary({ charIndex: 40 });
  old.onend();
  assert.equal(reader.state().index, 2, 'what the voice says of the one before is left');
  reader.back();
  assert.equal(heard.at(-1).text, 'Two here., Three here., Four here.');
  await reader.setSpeed(1.5);
  assert.equal(heard.at(-1).text, 'Two here., Three here., Four here.');
  assert.equal(heard.at(-1).rate, 1.5);
  assert.equal(told.at(-1), 'Two here.');
  reader.stop();
  const n = heard.length;
  heard.at(-1).onend();
  assert.equal(heard.length, n);
});

test('text that arrives while a Windows voice reads is queued behind it, in one utterance', async () => {
  const { reader, read, heard, say } = windowsReader();
  let go;
  const wait = new Promise((r) => { go = r; });
  const rest = (async function* later() { await wait; yield [{ text: 'Three here.', source: {} }]; yield [{ text: 'Four here.', source: {} }]; })();
  await read([{ text: 'One here. Two here.', source: {} }], { rest });
  heard[0].onstart();
  say(heard[0], 'One');
  go();
  await new Promise((r) => { setTimeout(r, 10); });
  assert.equal(heard.length, 1, 'not before the last sentence of what it has');
  say(heard[0], 'Two');
  assert.equal(heard[1].text, 'Three here., Four here.');
  heard[0].onend();
  assert.equal(heard.length, 2);
  heard[1].onstart();
  assert.equal(reader.state().index, 2);
});

test('sentences in two languages are two utterances, each with its own voice', async () => {
  const { read, heard, say } = windowsReader({ store: { 'readAloud.voices': { 'en-gb': { kind: 'system', name: 'Hazel' }, fr: { kind: 'system', name: 'Hortense' } } }, voices: [{ name: 'Hazel', lang: 'en-GB' }, { name: 'Hortense', lang: 'fr-FR' }] });
  await read([{ text: 'One here. Two here.', language: 'en-GB', source: {} }, { text: 'Trois ici.', language: 'fr', source: {} }]);
  assert.equal(heard[0].text, 'One here., Two here.');
  assert.equal(heard[0].voice.name, 'Hazel');
  heard[0].onstart();
  say(heard[0], 'Two');
  assert.equal(heard[1].text, 'Trois ici.');
  assert.equal(heard[1].voice.name, 'Hortense');
  assert.equal(heard[1].lang, 'fr');
});

test('a Windows voice that never says where it is has the sentences one by one', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const { reader, read, heard } = windowsReader();
  await read([{ text: 'One here. Two here. Three here.', source: {} }]);
  heard[0].onstart();
  t.mock.timers.tick(2900);
  assert.equal(heard.length, 1);
  t.mock.timers.tick(200);
  assert.deepEqual(heard.slice(1).map((u) => u.text), ['One here.', 'Two here.']);
  heard[1].onend();
  assert.equal(reader.state().index, 1);
  assert.equal(heard[3].text, 'Three here.');
});

test('the bar follows a Windows voice past marks that are written out for it', async () => {
  const { read, heard, told } = windowsReader();
  await read([{ text: 'R&D & Q&A < all. Then this. Last here.', source: {} }]);
  const counted = 'R&D & Q&A < all., Then this., Last here.'; // as the voice counts
  heard[0].onstart();
  for (const [word, n] of [['all', 1], ['Then', 2], ['this', 2], ['Last', 3]]) {
    heard[0].onboundary({ name: 'word', charIndex: counted.indexOf(word) });
    assert.equal(told.length, n, word);
  }
});

test('a Windows voice is handed the marks of the text written out, line ends as spaces, and as much as it takes', () => {
  assert.deepEqual(asOneUtterance(['If a < b & c > d.', 'Next']), { text: 'If a &lt; b &amp; c &gt; d., Next', starts: [0, 19] }, 'where each begins is counted as the voice counts, each mark one character (measured in a window)');
  assert.equal(asOneUtterance(['Go to File >', 'Next']).text, 'Go to File &gt;, Next', 'the end of a written out mark is not a semicolon');
  assert.equal(asOneUtterance(['One\r\ntwo\u0000 three \ud800four \ud83d\ude00']).text, 'One two three four \ud83d\ude00');
  const long = asOneUtterance(Array(5000).fill('Ten chars.'));
  assert.ok(long.text.length <= 30000 && long.starts.length > 2000 && long.starts.length < 5000);
  assert.equal(asOneUtterance(['x'.repeat(40000), 'y']).starts.length, 1, 'one always');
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
