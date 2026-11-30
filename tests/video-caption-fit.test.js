// Captions and the progress bar as Video draws them (B79 to B82): the
// caption panel is the height of its words and a two-line caption is not cut
// off; a caption's length follows its words until it is set by hand; the
// Typing speed's value stays on one line; a bar over the whole film is drawn
// on the timeline to where the export ends it.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import '../packages/studio/src/toolset.js';
import { buildPlan, paintFrame, revealPosition } from '../packages/studio/src/index.js';
import {
  emptyProject, addGraphic, clipById, planPatches, lengthOf, trimEnd, stretchWhole, projectDuration,
  NEW_CAPTION, captionSeconds, setCaptionText, setCaptionSpeed, followsWords,
} from '../packages/studio/src/project.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const near = (a, b, why) => assert.ok(Math.abs(a - b) < 1e-6, why || `${a} is not ${b}`);

function canvasStub() {
  const calls = [];
  const state = { calls, measureText: (s) => ({ width: String(s).length * 10 }), createLinearGradient: () => ({ addColorStop() {} }), fillStyle: '', globalAlpha: 1 };
  const ctx = new Proxy(state, {
    get: (o, k) => (k in o ? o[k] : (...args) => { calls.push([k, ...args]); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, getContext: () => ctx, ctx };
}

/** The caption's panel (the first rounded box drawn) and the lines written in it, at `t`. */
function captionAt(text, t) {
  const doc = { ...emptyProject(), patches: [{ ...NEW_CAPTION, id: 'c1', text, timing: { start: 0, end: 30 }, lane: 1 }] };
  const canvas = canvasStub();
  const plan = buildPlan({ canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos: {}, assets: {} });
  paintFrame(canvas.ctx, plan, t);
  const box = canvas.ctx.calls.find((c) => c[0] === 'roundRect');
  const lines = canvas.ctx.calls.filter((c) => c[0] === 'fillText').map((c) => ({ text: c[1], y: c[3] }));
  return { y: box[2], h: box[4], lines };
}

test('B79: how many lines are in view is the lines shown, no more', () => {
  const lines = [{ start: 0, end: 10 }, { start: 10, end: 20 }];
  assert.equal(revealPosition(lines, 0), 0, 'nothing typed yet: no line');
  assert.equal(revealPosition(lines, 10), 1, 'the first line typed: one line');
  assert.equal(revealPosition(lines, 20), 2, 'both typed: two lines, not three');
  assert.ok(revealPosition(lines, 11) > 1 && revealPosition(lines, 11) < 2, 'the panel grows into the second line as it starts');
  assert.equal(revealPosition([{ start: 0, end: 5 }], 5), 1);
  assert.equal(revealPosition([], 0), 0);
});

test('B79: a one-line caption has a one-line panel, and a two-line one shows both lines whole', () => {
  const one = captionAt('First line here', 20);
  const two = captionAt('First line here\nSecond line here', 20);
  assert.ok(one.lines.some((l) => l.text.includes('First line here')));
  const first = two.lines.find((l) => l.text.includes('First'));
  const second = two.lines.find((l) => l.text.includes('Second'));
  assert.ok(first && second, 'both lines are written');
  const lh = second.y - first.y;
  assert.ok(lh > 0);
  // The panel grows by exactly one line for the second line: it was a line taller than its words.
  assert.equal(two.h - one.h, lh, 'one line taller for one line more');
  const pad = (one.h - lh) / 2;
  assert.ok(pad > 0 && pad < lh, `a one-line panel is one line and its padding (pad ${pad}, line ${lh})`);
  // Nothing scrolled: the first line sits at the top of the panel, inside it.
  assert.equal(first.y, two.y + pad, 'the first line is not scrolled out of the panel');
  assert.ok(second.y + lh <= two.y + two.h, 'the second line is inside the panel');
});

test('B80: a caption added and then typed into is as long as its new words need', () => {
  const r = addGraphic(emptyProject(), { ...NEW_CAPTION, text: 'Type or paste words' }, { at: 2 });
  const id = r.ids[0];
  const words = 'A much longer caption, typed in after it was added, so it needs longer on screen to be read.';
  const doc = setCaptionText(r.doc, id, words);
  const clip = clipById(doc, id);
  assert.equal(clip.text, words);
  assert.equal(clip.timing.start, 2, 'it starts where it was');
  near(lengthOf(clip), captionSeconds(words, { cps: 16, leadIn: NEW_CAPTION.leadIn }));
  assert.ok(followsWords(clip, 16));
  // Shorter words, a shorter caption.
  const short = clipById(setCaptionText(doc, id, 'Hi'), id);
  near(lengthOf(short), captionSeconds('Hi', { cps: 16, leadIn: NEW_CAPTION.leadIn }));
});

test('B80: a caption whose length was set by hand keeps it when its words change', () => {
  const r = addGraphic(emptyProject(), { ...NEW_CAPTION, text: 'Short' }, { at: 0 });
  const id = r.ids[0];
  const byHand = trimEnd(r.doc, id, 9, { ripple: false });
  assert.equal(lengthOf(clipById(byHand, id)), 9);
  const after = setCaptionText(byHand, id, 'Other words, quite a lot longer than before, typed in later.');
  assert.equal(lengthOf(clipById(after, id)), 9, 'the length given by hand is kept');
});

test('B80: a longer caption stops short of the next clip on its track', () => {
  const r = addGraphic(emptyProject(), { ...NEW_CAPTION, text: 'Hi' }, { at: 0 });
  const id = r.ids[0];
  const end = clipById(r.doc, id).timing.end;
  const next = { id: 'next', type: 'text', text: 'Next', lane: clipById(r.doc, id).lane, timing: { start: end + 1, end: end + 4 } };
  const doc = { ...r.doc, patches: [...r.doc.patches, next] };
  const long = clipById(setCaptionText(doc, id, 'x'.repeat(400)), id);
  assert.equal(long.timing.end, end + 1, 'it ends where the next clip starts');
});

test('B80: a new typing speed refits the captions that follow their words, and only those', () => {
  const a = addGraphic(emptyProject(), { ...NEW_CAPTION, text: 'Words that follow the speed of typing.' }, { at: 0 });
  const b = addGraphic(a.doc, { ...NEW_CAPTION, text: 'Words with a length given by hand.' }, { at: 20 });
  const handDoc = trimEnd(b.doc, b.ids[0], 32, { ripple: false });
  const slow = setCaptionSpeed(handDoc, 6);
  near(lengthOf(clipById(slow, a.ids[0])), captionSeconds('Words that follow the speed of typing.', { cps: 6, leadIn: NEW_CAPTION.leadIn }));
  assert.equal(lengthOf(clipById(slow, b.ids[0])), 12, 'the one set by hand is kept');
});

test('B81: the Typing speed value is kept on one line', () => {
  const css = read('apps/desktop/renderer/apps/video/css.js');
  const rule = /\.vd-slider-value \{([^}]*)\}/.exec(css)?.[1] || '';
  assert.match(rule, /white-space: nowrap/);
  assert.match(rule, /flex: none/);
  assert.doesNotMatch(rule, /(^|[ ;])width: 38px/, 'no fixed width that wraps "16 letters a second"');
});

test('B82: a bar over the whole film is drawn on the timeline to where the export ends it', () => {
  let doc = { ...emptyProject(), patches: [{ id: 'v1', type: 'image', url: 'a.png', lane: 0, timing: { start: 0, end: 5 } }] };
  doc = addGraphic(doc, { type: 'progress' }).doc;
  const bar = doc.patches.find((p) => p.type === 'progress');
  assert.equal(bar.whole, true);
  // The film grows after the bar was added: the stored length is the old one.
  doc = { ...doc, patches: [...doc.patches, { id: 'v2', type: 'image', url: 'b.png', lane: 0, timing: { start: 5, end: 12 } }] };
  assert.equal(clipById(doc, bar.id).timing.end, 5);
  const exported = planPatches(doc).find((p) => p.id === bar.id).timing;
  const drawn = clipById(stretchWhole(doc), bar.id).timing;
  assert.deepEqual(drawn, exported, 'the timeline draws what the export makes');
  assert.equal(drawn.end, projectDuration(doc));
  const src = read('apps/desktop/renderer/apps/video/timeline.js');
  assert.match(src, /const shown = useMemo\(\(\) => stretchWhole\(doc\), \[doc\]\);/);
  assert.match(src, /const clips = clipsOf\(shown\)\.filter/, 'each track draws the stretched clips');
  assert.match(src, /start: shown, clip, moved/, 'a drag starts from what is drawn');
});
