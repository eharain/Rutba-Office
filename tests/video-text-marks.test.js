// Text in Video (row 5 of step 3): a line through a text layer's words (S38),
// a cover picture saved with the film from Export (S39), and bold or the
// accent colour on part of a line in a paragraph or a list (S11). The engine
// paints in Node on a stub canvas that notes the font and colour of each call.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import '../packages/studio/src/toolset.js';
import { buildPlan, paintFrame } from '../packages/studio/src/index.js';
import { emptyProject, planPatches, toggleMark } from '../packages/studio/src/project.js';
import { textRuns, hasMarks, plainOf } from '../packages/studio/src/textblock.js';
import { coverFile } from '../apps/desktop/renderer/apps/video/export-steps.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

function canvasStub() {
  const calls = [];
  const state = { calls, font: '', fillStyle: '', textAlign: 'left', globalAlpha: 1, measureText: (s) => ({ width: String(s).length * 10 }), createLinearGradient: () => ({ addColorStop() {} }) };
  const ctx = new Proxy(state, {
    get: (o, k) => (k in o ? o[k] : (...args) => { calls.push({ k, args, font: o.font, fill: o.fillStyle }); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, getContext: () => ctx, ctx };
}

/** The lines drawn through words: the rectangles filled after the frame's own background. */
const lines = (calls) => calls.filter((c, i) => c.k === 'fillRect' && calls.slice(0, i).some((d) => d.k === 'fillText'));

function paint(patches, t = 1) {
  const doc = { ...emptyProject(), patches };
  const canvas = canvasStub();
  const plan = buildPlan({ canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos: {}, assets: {} });
  paintFrame(canvas.ctx, plan, t);
  return { calls: canvas.ctx.calls, plan };
}

const TEXT = { id: 't1', type: 'text', text: 'Rs 4,500', lane: 1, timing: { start: 0, end: 4 }, fx: 0.5, fy: 0.3, align: 'center' };

test('S38: a text layer with strike-through has a line through its words, as wide as they are', () => {
  const plain = paint([TEXT]).calls;
  assert.equal(lines(plain).length, 0, 'no line unless asked');
  const { calls } = paint([{ ...TEXT, strike: true }]);
  const words = calls.find((c) => c.k === 'fillText' && c.args[0] === 'Rs 4,500');
  const line = lines(calls)[0];
  assert.ok(words && line, 'the words and a line through them');
  const [x, y, w, h] = line.args;
  assert.equal(w, 'Rs 4,500'.length * 10, 'as wide as the words in this font');
  assert.equal(x, words.args[1] - w / 2, 'centred under centred words');
  assert.ok(y > words.args[2] && y < words.args[2] + 200, 'through the letters, below their top');
  assert.ok(h >= 2);
  assert.equal(line.fill, words.fill, 'in the words\' colour');
  const two = lines(paint([{ ...TEXT, text: 'Was\nNow', strike: true }]).calls);
  assert.equal(two.length, 2, 'a line through each line');
});

test('S38: the inspector offers Strikethrough on a text layer', () => {
  const src = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(src, /<Row label=\{t\('common\.strikethrough'\)\}>\s*<input type="checkbox" className="vd-text-strike" checked=\{clip\.strike === true\}/);
});

test('S39: the cover is named from the film, beside it, as a JPEG or a PNG', () => {
  assert.equal(coverFile({ cover: { kind: 'jpg' }, film: 'D:\\films\\Launch.mp4' }), 'D:\\films\\Launch.cover.jpg');
  assert.equal(coverFile({ cover: { kind: 'png' }, film: '/films/Launch (YouTube).mp4' }), '/films/Launch (YouTube).cover.png');
});

test('S39: Export offers a cover at a chosen time and the window saves it after the film', async () => {
  const exp = read('apps/desktop/renderer/apps/video/export.js');
  assert.match(exp, /<CoverBox cover=\{cover\} setCover=\{setCover\} length=\{several \? projectDuration\(doc\) : length\} \/>/);
  assert.match(exp, /cover: coverAsked\(cover, length\)/);
  assert.match(exp, /<option value="jpg">\{t\('video\.export\.a-jpeg-picture'\)\}<\/option>/);
  assert.match(exp, /<option value="png">\{t\('video\.export\.a-png-picture'\)\}<\/option>/);
  const idx = read('apps/desktop/renderer/apps/video/index.js');
  assert.match(idx, /renderStills\(docRef\.current, media, shell, \{ stills: \[\{ at: cover\.at, file: coverFile\(\{ cover, film: target \}\), kind: cover\.kind \}\]/);
  assert.match(idx, /coverAt=\{time\}/, 'the cover starts at the playhead');
  assert.match(idx, /cover: lastExport\.cover \|\| null/, 'a script reads it on data-export');
  // The asked time is kept inside the film.
  const m = /export function coverAsked\(cover, length\) \{[\s\S]*?\n\}/.exec(exp);
  const coverAsked = new Function(`${m[0].replace('export ', '')}; return coverAsked;`)();
  assert.equal(coverAsked({ on: false, at: '3', kind: 'jpg' }, 10), null);
  assert.deepEqual(coverAsked({ on: true, at: '3.5', kind: 'png' }, 10), { at: 3.5, kind: 'png' });
  assert.deepEqual(coverAsked({ on: true, at: '99', kind: 'jpeg' }, 10), { at: 10, kind: 'jpg' });
  assert.deepEqual(coverAsked({ on: true, at: 'x', kind: 'jpg' }, 10), { at: 0, kind: 'jpg' });
});

test('S11: a paragraph\'s marks are runs, and read without them', () => {
  assert.deepEqual(textRuns('**Price:** Rs 4,500 ==today only=='), [
    { text: 'Price:', bold: true }, { text: ' Rs 4,500 ' }, { text: 'today only', mark: true },
  ]);
  assert.equal(hasMarks('No marks here'), false);
  assert.equal(hasMarks('2 ** 3 is eight'), false, 'a sign that does not close is not a mark');
  assert.equal(plainOf('**Lead** and ==colour=='), 'Lead and colour');
  assert.deepEqual(textRuns('a ** b'), [{ text: 'a ** b' }]);
});

const BLOCK = { id: 'b1', type: 'textblock', lane: 1, timing: { start: 0, end: 5 }, list: 'bullet', fx: 0.5, fy: 0.5, fw: 0.9 };

test('S11: a list item with a bold lead draws the lead bold and the sentence plain', () => {
  const { calls, plan } = paint([{ ...BLOCK, text: '**Fast:** it opens at once.\n**Small:** one file.' }]);
  const texts = calls.filter((c) => c.k === 'fillText' && c.args[0] !== '•');
  const lead = texts.find((c) => c.args[0] === 'Fast:');
  const rest = texts.find((c) => c.args[0] === ' it opens at once.');
  assert.ok(lead && rest, `the lead and its sentence are drawn apart: ${texts.map((c) => c.args[0]).join(' | ')}`);
  assert.match(lead.font, /^800 /, 'the lead is bold');
  assert.match(rest.font, /^500 /, 'the sentence is not');
  assert.equal(rest.args[1], lead.args[1] + 'Fast:'.length * 10, 'the sentence follows the lead on the same line');
  assert.equal(rest.args[2], lead.args[2]);
  assert.ok(!texts.some((c) => String(c.args[0]).includes('**')), 'the marks are never drawn');
  const coloured = paint([{ ...BLOCK, list: 'none', text: 'Now ==half price== for a week' }]).calls.filter((c) => c.k === 'fillText');
  const mark = coloured.find((c) => c.args[0] === 'half price');
  assert.equal(mark.fill, plan.theme.accent, 'marked words are the accent colour');
  assert.notEqual(coloured.find((c) => c.args[0] === 'Now ').fill, plan.theme.accent);
});

test('S11: a paragraph with no marks draws each line in one call, as before', () => {
  const texts = paint([{ ...BLOCK, list: 'none', text: 'Plain words, one line.' }]).calls.filter((c) => c.k === 'fillText');
  assert.deepEqual(texts.map((c) => c.args[0]), ['Plain words, one line.']);
});

test('S11: a marked paragraph wraps at its spaces, the lead kept with what is joined to it', () => {
  const texts = paint([{ ...BLOCK, list: 'none', fw: 0.2, text: '**Price**: one two three four five six seven eight nine ten' }]).calls.filter((c) => c.k === 'fillText');
  const ys = [...new Set(texts.map((c) => c.args[2]))];
  assert.ok(ys.length > 1, 'it wraps');
  const first = texts.filter((c) => c.args[2] === ys[0]).map((c) => c.args[0]).join('');
  assert.ok(first.startsWith('Price:'), `the lead and its colon stay together: ${first}`);
});

test('S11: the words picked are marked, and marked again come off', () => {
  const s = 'Fast: it opens at once.';
  const on = toggleMark(s, 0, 5, 'bold');
  assert.equal(on.text, '**Fast:** it opens at once.');
  assert.equal(on.text.slice(on.start, on.end), 'Fast:', 'the same words stay picked');
  const off = toggleMark(on.text, on.start, on.end, 'bold');
  assert.equal(off.text, s);
  assert.equal(toggleMark(on.text, 0, 9, 'bold').text, s, 'picked with its signs, the signs come off');
  assert.equal(toggleMark(s, 6, 15, 'colour').text, 'Fast: ==it opens== at once.');
  assert.equal(toggleMark(s, 5, 9, 'bold').text, 'Fast: **it** opens at once.', 'the spaces around the words stay outside');
  assert.deepEqual(toggleMark(s, 4, 4, 'bold'), { text: s, start: 4, end: 4 }, 'nothing picked, nothing changes');
});

test('S11: the inspector marks the words picked, and a paragraph is named without its marks', () => {
  const src = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(src, /<MarkedText clip=\{clip\} set=\{set\} \/>/);
  assert.match(src, /toggleMark\(clip\.text \|\| '', el\.selectionStart, el\.selectionEnd, kind\)/);
  assert.match(src, /className="vd-mark-bold"/);
  assert.match(src, /className="vd-mark-colour"/);
  const names = read('apps/desktop/renderer/apps/video/layer-names.js');
  assert.match(names, /case 'textblock': return firstLine\(String\(clip\.text \|\| ''\)\.replace\(\/\\\*\\\*\(\.\+\?\)\\\*\\\*\|==\(\.\+\?\)==\/g/);
});
