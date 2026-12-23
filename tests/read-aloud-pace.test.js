// Read Aloud's waits (B181), on a clock the test moves (read-aloud-sim.js):
// what is gathered before the reading starts and goes on when the voice is
// made slower than it plays, the word that it is slow, lines with nothing to
// say, text still being fetched, a step back or forward, the engine warmed.
// Nothing is played.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { GATHER_LONGEST, GATHER_MOST, MAX_PAUSE, PARAGRAPH_PAUSE, SENTENCE_PAUSE, gatherNeed, gatherPlan } from '../apps/desktop/renderer/read-aloud/sound.js';
import { hasWords, unwrapped } from '@rutba/office-shell/speech-text';
import { VOICE, pretend } from './read-aloud-sim.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const out = await esbuild.build({
  stdin: { contents: "export { createReader, partsOf, itemsOf, WORK_KEY } from './apps/desktop/renderer/read-aloud/reader.js';", resolveDir: path.join(here, '..'), loader: 'js' },
  bundle: true,
  format: 'esm',
  platform: 'node',
  write: false,
  logLevel: 'silent',
  loader: { '.js': 'jsx', '.css': 'empty' },
  jsx: 'automatic',
  external: ['react', 'react-dom', 'react/jsx-runtime'],
});
const bundled = path.join(here, '..', 'node_modules', `.read-aloud-pace-${process.pid}.mjs`);
fs.writeFileSync(bundled, out.outputFiles[0].text);
let createReader, partsOf, itemsOf, WORK_KEY;
try { ({ createReader, partsOf, itemsOf, WORK_KEY } = await import(`file://${bundled.replace(/\\/g, '/')}`)); } finally { fs.rmSync(bundled, { force: true }); }

const piece = (text, more = {}) => ({ text, source: {}, language: 'en-US', ...more });
const REPORT = [
  'Quarterly report',
  'The branch had a good spring. Sales rose by twelve percent over the three months, which was the best result since it opened.',
  'Costs rose too. The rent went up in April, the power bill doubled in the cold weeks, and two vans had to be repaired.',
  'The manager asked for a meeting. It will be on Monday at nine in the small room.',
].map((s) => piece(s));
const texts = (items) => items.map((i) => i.text);

/** Reads `pieces` to the end with a pretend voice, and answers the pretend. */
async function heard(t, pieces, o, read = {}) {
  const p = pretend(createReader, o);
  t.after(() => p.done());
  await p.reader.read(pieces, read);
  await p.toTheEnd();
  assert.equal(p.last().playing, false, 'read to the end');
  return p;
}

test('how long to wait so that nothing is waited for in the middle', () => {
  assert.equal(gatherNeed([]), -Infinity);
  assert.ok(gatherNeed([{ work: 0, seconds: 3 }, { work: 2, seconds: 3 }]) <= 0, 'made in the time the first plays');
  assert.ok(Math.abs(gatherNeed([{ work: 0, seconds: 3 }, { work: 10, seconds: 3 }]) - 8) < 1e-9, '10 s of work and a tenth more, 3 of it while the first plays');
  const row = (after, work = 10, seconds = 5) => ({ work, seconds, after });
  // All of it can be had soon: all of it.
  assert.equal(gatherPlan([row('sentence', 1), row('paragraph', 1), row('paragraph', 1)]).end, 2);
  // It cannot: as far as the last paragraph's end within the time, not a sentence's past it.
  const long = [row('sentence', 5), row('paragraph', 5), row('sentence', 7), row('paragraph', 40), row('paragraph', 40)];
  assert.equal(gatherPlan(long).end, 1);
  assert.ok(gatherPlan(long).need <= GATHER_MOST);
  // No paragraph ends in time: a sentence's end. Never in the middle of one.
  assert.equal(gatherPlan([row('clause', 5), row('sentence', 5), row('clause', 40), row('paragraph', 40)]).end, 1);
  // Nothing can be had in time: the first end worth stopping for.
  assert.equal(gatherPlan([row('sentence', 30), row('sentence', 30), row('paragraph', 30)]).end, 1);
});

test('a voice made faster than it plays starts with its first piece and never waits', async (t) => {
  const p = await heard(t, REPORT, { work: 0.3 });
  assert.ok(p.sounds[0].from < 0.8, `started at ${p.sounds[0].from}`);
  assert.ok(Math.max(...p.gaps()) <= MAX_PAUSE + 0.02, `longest quiet ${Math.max(...p.gaps())}`);
  assert.ok(Math.min(...p.gaps()) >= 0.1);
  assert.equal(p.states.some((s) => s.slow), false);
});

test('the most it waits is 8 seconds: a late start is worse than one more stop', () => {
  assert.equal(GATHER_LONGEST, 8);
  assert.ok(GATHER_MOST <= GATHER_LONGEST, 'it never means to wait longer than it will');
});

test('a voice a little slower than it plays gathers once before it starts, and then reads to the end', async (t) => {
  const p = await heard(t, REPORT, { work: 1.1, store: { [WORK_KEY]: { [VOICE]: 1.1 } } });
  assert.ok(p.sounds[0].from <= GATHER_MOST + 1, `started at ${p.sounds[0].from}`);
  assert.ok(Math.max(...p.gaps()) <= MAX_PAUSE + 0.02, `quiets ${p.gaps()}`);
});

test('a slow voice stops between sentences or paragraphs, never at each one, says it is slow while waited for, and stays the voice', async (t) => {
  const pieces = [...REPORT, ...REPORT, ...REPORT];
  const p = await heard(t, pieces, { work: 2, load: 5 });
  const waits = p.gaps().map((g, i) => ({ g, i })).filter((x) => x.g > MAX_PAUSE + 0.02);
  const parts = partsOf(itemsOf(pieces), { first: true });
  assert.ok(waits.length > 0, 'it cannot be read without a stop');
  // More stops than when it waited for up to 20 seconds, and still fewer than one for every two pieces.
  assert.ok(waits.length < parts.length / 2, `${waits.length} stops in ${parts.length} pieces`);
  for (const { i } of waits) assert.notEqual(parts[i].item, parts[i + 1].item, 'never within a sentence');
  assert.ok(Math.max(...p.gaps()) <= GATHER_LONGEST + 1);
  assert.ok(p.sounds[0].from <= 5 + GATHER_LONGEST + 1, `started at ${p.sounds[0].from}`);
  const first = p.states.find((s) => s.slow);
  assert.ok(first && first.at < p.sounds[0].from, 'told before the first sound, not after the wait');
  assert.ok(p.states.every((s) => !s.voice || s.voice.id === VOICE), 'never another voice by itself');
  assert.equal(p.states.some((s) => s.slow && !s.playing && s.index === 0), false);
});

test('the word that the voice is slow comes while its first piece is still being made, as soon as that has taken longer than it plays', async (t) => {
  const p = await heard(t, [...REPORT, ...REPORT, ...REPORT], { work: 4, load: 5 });
  const made = p.asked.find((a) => !a.warm).made;
  const first = p.states.find((s) => s.slow);
  assert.ok(first.at > 5, 'the loading alone does not make it slow');
  assert.ok(first.at < made - 1, `told at ${first.at}, the first piece made at ${made}`);
  // It starts with that piece: more than the most it waits has gone by.
  assert.ok(p.sounds[0].from - made < 0.5, `made at ${made}, heard at ${p.sounds[0].from}`);
});

test('a voice that keeps up is never called slow for the time its first piece takes', async (t) => {
  for (const work of [0.5, 0.9]) {
    const p = await heard(t, [...REPORT, ...REPORT, ...REPORT], { work, load: 5 });
    assert.equal(p.states.some((s) => s.slow), false, `at ${work}`);
    p.done();
  }
});

test("an engine that cannot be warmed is read with too: the first answer's loading is not taken for the voice's pace", async (t) => {
  const p = await heard(t, REPORT, { work: 0.4, load: 8, warms: false });
  assert.ok(Math.max(...p.gaps()) <= MAX_PAUSE + 0.02);
  assert.equal(p.states.some((s) => s.slow), false, 'the loading alone does not make it slow');
  assert.ok(p.kept[WORK_KEY][VOICE] < 0.8);
});

test('how fast the voice was made here is kept, and known at the next reading', async (t) => {
  const p = await heard(t, REPORT, { work: 1.5 });
  assert.ok(Math.abs(p.kept[WORK_KEY][VOICE] - 1.5) < 0.2, String(p.kept[WORK_KEY][VOICE]));
});

test('a computer that gets busy half way: it stops to gather, and goes on in the same voice', async (t) => {
  const pieces = [...REPORT, ...REPORT];
  const p = await heard(t, pieces, { work: (n) => (n > 6 ? 2.5 : 0.4) });
  const waits = p.gaps().filter((g) => g > MAX_PAUSE + 0.02);
  assert.ok(waits.length >= 1 && waits.length <= 5, `${waits.length} stops`);
  assert.equal(p.sounds.length, partsOf(itemsOf(pieces), { first: true }).length, 'every piece heard once');
});

test('lines with nothing to say are not sent to a voice and add no pause', async (t) => {
  for (const s of ['---', '***', '•', '_____', '\u200b', '▪', '=====', '…', '   ', '★ ★ ★', '|', '→']) assert.equal(hasWords(s), false, JSON.stringify(s));
  for (const s of ['1', '1.', '&', '%', '£', '½', '£5', 'a', 'سلام', '你好', '😀', '+', '✔']) assert.equal(hasWords(s), true, JSON.stringify(s));
  const p = await heard(t, [piece('One here.'), piece('---'), piece('***'), piece('•'), piece('\u200b'), piece(''), piece('Two here.')], { work: 0.2 });
  assert.deepEqual(p.asked.filter((a) => !a.warm).map((a) => a.text), ['One here.', 'Two here.']);
  assert.ok(Math.abs(p.gaps()[0] - PARAGRAPH_PAUSE) < 0.03, `one paragraph's pause: ${p.gaps()}`);
  assert.equal(p.states.find((s) => s.item?.text === 'Two here.').item.piece, 6, 'the piece keeps its number');
});

test('a line end inside a wrapped paragraph is a space; a list line, a heading and a short line keep their own', async (t) => {
  const wrapped = 'The branch had a good spring, and the sales\nrose by twelve percent over the three months\nwhich was the best result since it opened.';
  assert.equal(unwrapped(wrapped).length, wrapped.length, 'offsets into the text stay true');
  assert.deepEqual(texts(itemsOf([piece(wrapped)])), [wrapped.replace(/\n/g, ' ')]);
  assert.deepEqual(texts(itemsOf([piece('- Bring the figures\n- Bring one idea\n- Bring a chair')])), ['Bring the figures', 'Bring one idea', 'Bring a chair']);
  assert.deepEqual(texts(itemsOf([piece('1. The rent\n2. The vans')])), ['1. The rent', '2. The vans'], 'the number is said with its words, not alone');
  assert.deepEqual(texts(itemsOf([piece('Dear Sam\nThank you for the figures.')])), ['Dear Sam', 'Thank you for the figures.']);
  assert.deepEqual(texts(itemsOf([piece('First box\nSecond box', { lines: true })])), ['First box', 'Second box']);
  for (const it of itemsOf([piece('• Bring the figures\n(a) the rent')])) assert.equal('• Bring the figures\n(a) the rent'.slice(it.start, it.end), it.text, 'a sentence is where it says it is');
  const p = await heard(t, [piece(wrapped)], { work: 0.2 });
  assert.ok(p.gaps().every((g) => g <= SENTENCE_PAUSE + 0.02));
});

test('the first sentence is cut shorter than the rest, so the start is sooner; no word is lost', () => {
  const s = 'The rent went up in April, the power bill doubled in the cold weeks, and two vans had to be repaired.';
  const items = itemsOf([piece(s), piece(s)]);
  const parts = partsOf(items, { first: true });
  assert.equal(parts[0].text, 'The rent went up in April,');
  assert.equal(parts.filter((p) => p.item === 0).map((p) => p.text).join(' '), s);
  assert.deepEqual(parts.filter((p) => p.item === 1).map((p) => p.text), partsOf([items[1]]).map((p) => p.text));
});

test('text still being fetched is read behind the start, and the reading ends when it is all there', async (t) => {
  const p = pretend(createReader, { work: 0.2 });
  t.after(() => p.done());
  let ended = 0;
  async function* rest() {
    await new Promise((r) => setTimeout(r, 200));
    yield [piece('Page two.')];
    await new Promise((r) => setTimeout(r, 6000));
    yield [piece(''), piece('Page four.')];
  }
  const told = [];
  await p.reader.read([piece('Page one.')], { rest: rest(), onSentence: (it) => told.push([it.piece, it.text]), onEnd: () => { ended += 1; } });
  await p.run(4);
  assert.equal(p.last().playing, true, 'it waits for the text, it has not ended');
  assert.equal(p.last().preparing, true, 'and says so');
  assert.equal(ended, 0);
  await p.toTheEnd(30);
  assert.deepEqual(told, [[0, 'Page one.'], [1, 'Page two.'], [3, 'Page four.']]);
  assert.equal(ended, 1);
  assert.ok(p.gaps()[0] <= MAX_PAUSE + 0.02, 'no wait where the text was there in time');
});

test('Stop while text is fetched ends it: what comes later is not read', async (t) => {
  const p = pretend(createReader, { work: 0.2 });
  t.after(() => p.done());
  async function* rest() { await new Promise((r) => setTimeout(r, 3000)); yield [piece('Too late.')]; }
  await p.reader.read([piece('Page one.')], { rest: rest() });
  await p.run(1);
  p.reader.stop();
  await p.run(8);
  assert.equal(p.last().playing, false);
  assert.equal(p.asked.some((a) => a.text === 'Too late.'), false);
});

test('a page that fails to be fetched ends the reading after what there is', async (t) => {
  async function* rest() { yield [piece('Page two.')]; throw new Error('gone'); }
  const p = await heard(t, [piece('Page one.')], { work: 0.2 }, { rest: rest() });
  assert.deepEqual(p.sounds.length, 2);
});

test('a step forward or back plays at once what is already made', async (t) => {
  const p = pretend(createReader, { work: 0.8 });
  t.after(() => p.done());
  await p.reader.read([piece('One is here. Two is here. Three is here. Four is here. Five is here.')]);
  await p.run(30, () => p.last().index === 2 && p.asked.filter((a) => a.made).length >= 5);
  const asked = p.asked.length;
  for (const [step, index] of [['back', 1], ['forward', 2], ['forward', 3]]) {
    const at = p.now();
    p.reader[step]();
    await p.run(0.1);
    const s = p.sounds[p.sounds.length - 1];
    assert.ok(s.start - at < 0.05, `${step} plays at once`);
    assert.equal(p.last().index, index);
  }
  assert.equal(p.asked.length, asked, 'nothing is made twice');
});

test('a pause while it gathers is kept; a new speed while paused is read at that speed on resume', async (t) => {
  const p = pretend(createReader, { work: 3, store: { [WORK_KEY]: { [VOICE]: 3 } } });
  t.after(() => p.done());
  await p.reader.read(REPORT);
  await p.run(2);
  p.reader.pause();
  await p.run(40);
  assert.equal(p.sounds.length, 0, 'nothing starts while paused');
  await p.reader.setSpeed(1.5);
  p.reader.resume();
  await p.run(60, () => p.sounds.length > 0);
  assert.equal(p.sounds.length, 1);
  assert.equal(p.asked[p.asked.length - 1].speed, 1.5);
});

test('warm() has an added voice loaded once and says nothing; the first sentence then does not wait for the loading', async (t) => {
  const p = pretend(createReader, { work: 0.3, load: 10 });
  t.after(() => p.done());
  p.reader.warm('en-US');
  p.reader.warm('en-US');
  await p.run(12);
  assert.deepEqual(p.asked.map((a) => [a.text, a.warm]), [['', 'ahead']]);
  assert.equal(p.sounds.length, 0);
  const at = p.now();
  await p.reader.read(REPORT);
  await p.run(5, () => p.sounds.length > 0);
  assert.ok(p.sounds[0].from - at < 1, `heard after ${p.sounds[0].from - at}`);
  assert.equal(p.asked.filter((a) => a.warm).length, 1);
});

test('a loading ahead that the main process did not pass on (the battery) does not stop the one at the start of a reading', async (t) => {
  const p = pretend(createReader, { work: 0.3, load: 10, refusesAhead: true });
  t.after(() => p.done());
  p.reader.warm('en-US');
  await p.run(12);
  await p.reader.read(REPORT);
  await p.run(15, () => p.sounds.length > 0);
  assert.deepEqual(p.asked.filter((a) => a.warm).map((a) => a.warm), ['ahead', true]);
  assert.equal(p.sounds.length, 1);
});
