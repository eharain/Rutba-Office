// A tall 9:16 version from the same wide project (S5): pictures cropped round
// a focus point rather than letterboxed, boxes and titles grown and kept by
// their edges, captions in short lines of about seven words, a long one cut
// into several; and the engine drawing a picture's focus in the middle.
import test from 'node:test';
import assert from 'node:assert/strict';
import { reshapeDoc, reshapeCaption, wrapWords, wrapText, lettersAcross, focusFromPointer, parseFocus, setFocus, fillsWhole, CAPTION_WORDS, MOST_GROWTH } from '../packages/studio/src/reshape.js';
import { presetDoc } from '../packages/studio/src/presets.js';
import { CAPTION_PLACE, isCaption } from '../packages/studio/src/captions.js';
import { emptyProject, planPatches } from '../packages/studio/src/project.js';
import { buildPlan, paintFrame, sourcePointToFrame } from '../packages/studio/src/index.js';

const near = (a, b, msg, eps = 0.01) => assert.ok(Math.abs(a - b) < eps, `${msg}: ${a} is not ${b}`);

const SCREEN = 'C:/rec/Screen.webm';
const CAMERA = 'C:/rec/Camera.webm';

/** A wide film: a screen recording letterboxed, its pointer, a camera in the bottom right corner, a title, a long caption, a sound and a progress bar. */
function wide() {
  const doc = emptyProject();
  return {
    ...doc,
    options: { ...doc.options, aspect: 'landscape' },
    patches: [
      { id: 'video-1', type: 'video', url: SCREEN, timing: { start: 0, end: 10 }, lane: 0, fit: 'contain', group: 'g1' },
      { id: 'pointer-1', type: 'pointer', screenUrl: SCREEN, group: 'g1', timing: { start: 0, end: 10 }, lane: 1, samples: [[0, 0.5, 0.5]], clicks: [[2, 0.8, 0.3], [3, 0.82, 0.32], [4, 0.78, 0.28], [20, 0.1, 0.9]] },
      { id: 'video-2', type: 'video', url: CAMERA, timing: { start: 0, end: 10 }, lane: 2, fx: 0.72, fy: 0.68, fw: 0.25, fh: 0.25 },
      { id: 'text-1', type: 'text', text: 'Fill a whole column of the sheet in one go', fx: 0.5, fy: 0.1, sizeFrac: 0.04, align: 'center', timing: { start: 0, end: 4 }, lane: 3 },
      { id: 'text-2', type: 'text', caption: true, name: 'caption', text: 'Press Control and Enter and every cell you chose takes the same value at once, then press F2 to change one', timing: { start: 4, end: 10 }, lane: 4, ...{ fx: 0.5, fy: 0.9, sizeFrac: 0.03 } },
      { id: 'sound-1', type: 'sound', url: CAMERA, timing: { start: 0, end: 10 } },
      { id: 'progress-1', type: 'progress', timing: { start: 0, end: 10 }, lane: 5 },
    ],
  };
}

test('words into lines: even lengths, no more than the words and letters a line takes, the author\'s own lines kept', () => {
  assert.deepEqual(wrapWords('one two three four five six seven eight', { maxChars: 30 }).map((l) => l.join(' ')), ['one two three four', 'five six seven eight']);
  assert.ok(wrapWords('a b c d e f g h i j k', { maxChars: 100, maxWords: 7 }).every((l) => l.length <= 7));
  assert.deepEqual(wrapWords('', { maxChars: 10 }), []);
  assert.deepEqual(wrapWords('Supercalifragilistic word', { maxChars: 8 }).map((l) => l.join(' ')), ['Supercalifragilistic', 'word'], 'a word longer than a line is a line of its own');
  assert.equal(wrapText('short\nalso short', { maxChars: 40 }), 'short\nalso short');
  assert.equal(lettersAcross(0.92, 0.05), 35);
  assert.equal(lettersAcross(0.01, 0.2), 8, 'never fewer than eight');
});

test('the tall version: the screen cropped round where its pointer clicked, not letterboxed', () => {
  const tall = presetDoc(wide(), 'vertical');
  assert.equal(tall.options.aspect, 'vertical');
  const screen = tall.patches.find((p) => p.id === 'video-1');
  assert.equal(screen.fit, 'cover');
  // The middle of the three clicks inside the clip; the one at 20 s is after it.
  assert.deepEqual({ x: screen.focusX, y: screen.focusY }, { x: 0.8, y: 0.3 });
  assert.ok(fillsWhole(screen));
  // A focus of the clip's own is kept, and one given for the film fills the rest.
  const own = setFocus(wide(), 'video-1', { x: 0.2, y: 0.6 });
  assert.equal(presetDoc(own, 'vertical').patches.find((p) => p.id === 'video-1').focusX, 0.2);
  const noPointer = { ...wide(), patches: wide().patches.filter((p) => p.type !== 'pointer') };
  assert.equal(presetDoc(noPointer, 'vertical', { focus: { x: 0.7, y: 0.5 } }).patches.find((p) => p.id === 'video-1').focusX, 0.7);
  assert.equal(presetDoc(noPointer, 'vertical').patches.find((p) => p.id === 'video-1').focusX, undefined, 'no focus: the middle');
});

test('the tall version: a box keeps its shape and its corner, a title grows and wraps, what lies over all is left', () => {
  const doc = wide();
  const tall = presetDoc(doc, 'vertical');
  const cam0 = doc.patches.find((p) => p.id === 'video-2');
  const cam = tall.patches.find((p) => p.id === 'video-2');
  // In frame pixels of a frame 1080 on its short side: as wide as it was, at most MOST_GROWTH as a fraction.
  near(cam.fw, cam0.fw * MOST_GROWTH, 'grown');
  const ratio0 = (cam0.fw * 1920) / (cam0.fh * 1080);
  const ratio1 = (cam.fw * 1080) / (cam.fh * 1920);
  near(ratio1, ratio0, 'the same shape in pixels');
  // Bottom right it was, bottom right it stays: in the frame, near its edges.
  assert.ok(cam.fx + cam.fw <= 1 + 1e-9 && cam.fx + cam.fw > 0.97, `right edge ${cam.fx + cam.fw}`);
  assert.ok(cam.fy + cam.fh <= 1 + 1e-9 && cam.fy + cam.fh > 0.9, `bottom edge ${cam.fy + cam.fh}`);
  const title = tall.patches.find((p) => p.id === 'text-1');
  near(title.sizeFrac, 0.04 * MOST_GROWTH, 'bigger');
  assert.equal(title.fit, true);
  assert.ok(title.text.split('\n').length >= 2, title.text);
  assert.equal(title.text.replace(/\n/g, ' '), doc.patches.find((p) => p.id === 'text-1').text, 'the same words');
  for (const id of ['sound-1', 'progress-1', 'pointer-1']) assert.deepEqual(tall.patches.find((p) => p.id === id), doc.patches.find((p) => p.id === id), id);
  // The same shape: the project as it is.
  assert.equal(reshapeDoc(doc, 'landscape', 'landscape'), doc);
});

test('the tall version: a long caption becomes several in a row, short lines of no more than seven words, the time shared by their words', () => {
  const doc = wide();
  const tall = presetDoc(doc, 'vertical');
  const caps = tall.patches.filter(isCaption).sort((a, b) => a.timing.start - b.timing.start);
  assert.ok(caps.length >= 2, `${caps.length} captions`);
  assert.equal(caps[0].id, 'text-2', 'the first keeps its id');
  assert.equal(new Set(tall.patches.map((p) => p.id)).size, tall.patches.length, 'every id its own');
  assert.equal(caps[0].timing.start, 4);
  assert.equal(caps[caps.length - 1].timing.end, 10);
  for (let i = 1; i < caps.length; i++) assert.equal(caps[i].timing.start, caps[i - 1].timing.end, 'one after another');
  for (const c of caps) {
    assert.equal(c.lane, 4);
    assert.equal(c.fy, CAPTION_PLACE.vertical.fy);
    assert.equal(c.sizeFrac, CAPTION_PLACE.vertical.sizeFrac);
    const lines = c.text.split('\n');
    assert.ok(lines.length <= 2, c.text);
    assert.ok(lines.every((l) => l.split(' ').length <= CAPTION_WORDS), c.text);
  }
  assert.equal(caps.map((c) => c.text.replace(/\n/g, ' ')).join(' '), doc.patches.find((p) => p.id === 'text-2').text, 'no word lost');
  // A caption that belongs to a spoken line keeps its one clip, its words wrapped.
  const spoken = reshapeCaption({ ...doc.patches.find((p) => p.id === 'text-2'), spoken: { layer: 'a', line: 0 } }, 'vertical', { patches: [] });
  assert.equal(spoken.length, 1);
  // A short caption stays one, laid out for the shape.
  const short = reshapeCaption({ id: 'c', type: 'text', caption: true, text: 'Press F2', timing: { start: 0, end: 1 } }, 'vertical', { patches: [] });
  assert.deepEqual(short.map((c) => c.text), ['Press F2']);
});

test('an introduction is still laid out by its own relayout', () => {
  let seen = null;
  const out = presetDoc(wide(), 'vertical', { relayout: (d, aspect) => { seen = aspect; return { ...d, relaid: true }; } });
  assert.equal(seen, 'vertical');
  assert.equal(out.relaid, true);
  // Its captions moved only, as before.
  assert.equal(out.patches.filter(isCaption).length, 1);
});

test('a focus point as text, and the pointer\'s', () => {
  assert.deepEqual(parseFocus('0.8'), { x: 0.8, y: 0.5 });
  assert.deepEqual(parseFocus('80%,25%'), { x: 0.8, y: 0.25 });
  assert.deepEqual(parseFocus('30 70'), { x: 0.3, y: 0.7 });
  assert.equal(parseFocus('left'), null);
  assert.equal(parseFocus('1.5,2,3'), null);
  assert.equal(parseFocus('150'), null);
  const doc = wide();
  const cropped = { ...doc, patches: doc.patches.map((p) => (p.id === 'video-1' ? { ...p, crop: { x: 0.5, y: 0, w: 0.5, h: 1 } } : p)) };
  assert.deepEqual(focusFromPointer(cropped, cropped.patches[0]), { x: 0.6, y: 0.3 }, 'as a fraction of the part shown');
  assert.equal(focusFromPointer(doc, doc.patches.find((p) => p.id === 'video-2')), null, 'no pointer');
  const cleared = setFocus(setFocus(doc, 'video-1', { x: 0.1, y: 0.1 }), 'video-1', null);
  assert.equal('focusX' in cleared.patches[0], false);
});

// ── the engine ──────────────────────────────────────────────────────────────

const el = (w, h) => ({ readyState: 4, paused: true, currentTime: 0, videoWidth: w, videoHeight: h });
function canvasStub() {
  const calls = [];
  const ctx = new Proxy({ calls, measureText: (s) => ({ width: String(s).length * 10 }), createLinearGradient: () => ({ addColorStop() {} }) }, {
    get: (o, k) => (k in o ? o[k] : (...args) => { calls.push([k, ...args]); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, getContext: () => ctx, ctx };
}
function planOf(doc) {
  const canvas = canvasStub();
  const s = el(1920, 1080);
  const videos = { [SCREEN]: { el: s, img: s, width: 1920, height: 1080, duration: 12 } };
  const options = { ...doc.options, frame: { width: 1080, height: 1920 } };
  return { canvas, plan: buildPlan({ canvas, images: [], options, layerPatches: planPatches(doc), videos, assets: {} }) };
}
function screenOnly(extra) {
  const doc = emptyProject();
  return { ...doc, options: { ...doc.options, aspect: 'vertical' }, patches: [{ id: 'video-1', type: 'video', url: SCREEN, timing: { start: 0, end: 10 }, lane: 0, fit: 'cover', ...extra }] };
}

test('the engine: a picture cropped round its focus, the middle when unset, never past its edge', () => {
  const drawnAt = (extra) => {
    const { canvas, plan } = planOf(screenOnly(extra));
    assert.equal(plan.W, 1080);
    paintFrame(canvas.ctx, plan, 1);
    const call = canvas.ctx.calls.find((c) => c[0] === 'drawImage');
    return call[2];
  };
  // 1920x1080 covering 1080x1920: drawn 3413 wide.
  const w = 1920 * (1920 / 1080);
  near(drawnAt({}), (1080 - w) / 2, 'middle', 1);
  near(drawnAt({ focusX: 0.8 }), 540 - 0.8 * w, 'the focus in the middle', 1);
  near(drawnAt({ focusX: 1 }), 1080 - w, 'held at the right edge', 1);
  near(drawnAt({ focusX: 0 }), 0, 'held at the left edge', 1);
  // Keyed, it moves.
  const keyed = { keys: { focusX: [{ t: 0, v: 0.2 }, { t: 2, v: 0.8 }] } };
  const { canvas, plan } = planOf(screenOnly(keyed));
  paintFrame(canvas.ctx, plan, 2);
  near(canvas.ctx.calls.find((c) => c[0] === 'drawImage')[2], 540 - 0.8 * w, 'keyed', 1);
});

test('the engine: a point of the source is found where the focus put it, so a ring stays on its button', () => {
  const { plan } = planOf(screenOnly({ focusX: 0.8, focusY: 0.3 }));
  const layer = plan.layers.find((l) => l.id === 'video-1');
  const at = sourcePointToFrame(plan, layer, 1, 0.8, 0.5);
  near(at.x, 540, 'the focus in the middle across', 0.5);
  near(at.y, 960, 'down: the picture is as tall as the frame, nothing to move', 0.5);
  assert.equal(sourcePointToFrame(plan, layer, 1, 0.2, 0.5), null, 'cropped away');
});
