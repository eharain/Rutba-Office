// A ring or box that points at a part of the picture, and a zoom to a part
// of a picture, each with its time (S41): the highlight placed like a shape,
// drawn round as it comes in, darkening the rest if asked; "Zoom to this"
// zooming the picture under it in on it over its time and pinning it there,
// so it stays on its part while the picture zooms; and zooms added, changed
// and taken away by hand on any video clip or still, kept as the picture's
// timed list and its keys.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  newHighlight, pictureUnder, zoomOnHighlight, addRegionZoom, levelFor, highlightBoxAt, drawnAt, HIGHLIGHT_KINDS, DRAW_SECONDS,
} from '../packages/studio/src/highlight.js';
import { updateZoom, setZooms } from '../packages/studio/src/pointer.js';
import { placeTakes } from '../packages/studio/src/recorder.js';
import { emptyProject, clipById, planPatches, addGraphic, GRAPHIC_TYPES } from '../packages/studio/src/project.js';
import { buildPlan, paintFrame, sourcePointToFrame, frameToSourcePoint } from '../packages/studio/src/index.js';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');
const near = (a, b, msg, eps = 0.5) => assert.ok(Math.abs(a - b) < eps, `${msg}: ${a} is not ${b}`);

const SCREEN = { role: 'screen', url: 'C:/rec/Screen.webm', name: 'Screen', duration: 12, width: 1920, height: 1080, hasAudio: false };
const STILL = 'C:/pics/square.png';

function canvasStub() {
  const calls = [];
  const ctx = new Proxy({ calls, measureText: (s) => ({ width: String(s).length * 10 }), createLinearGradient: () => ({ addColorStop() {} }) }, {
    get: (o, k) => (k in o ? o[k] : (...args) => { calls.push([k, ...args]); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, getContext: () => ctx, ctx };
}
const el = (w, h) => ({ readyState: 4, paused: true, currentTime: 0, videoWidth: w, videoHeight: h });
function planOf(doc) {
  const canvas = canvasStub();
  const s = el(1920, 1080);
  const videos = { [SCREEN.url]: { el: s, img: s, width: 1920, height: 1080, duration: 12 } };
  const assets = { [STILL]: { img: { width: 1000, height: 1000 }, width: 1000, height: 1000 } };
  return { canvas, plan: buildPlan({ canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos, assets }) };
}
/** What the window answers "Zoom to this" with: the plan's own point of the picture, the picture without its zoom. */
const toSourceOf = (doc) => (pictureId, fx, fy) => {
  const { plan } = planOf(doc);
  const layer = plan.layers.find((l) => l.id === pictureId);
  const at = frameToSourcePoint(plan, { ...layer, keys: null }, 0, fx * plan.W, fy * plan.H);
  return at ? { ...at, aspect: plan.W / plan.H } : null;
};

/** A screen recording of twelve seconds and a box over its top right from 2 s to 6 s. */
function project(look = {}) {
  const screen = placeTakes(emptyProject(), [SCREEN]).doc;
  const { doc, ids } = addGraphic(screen, { ...newHighlight('box'), fx: 0.75, fy: 0.25, fw: 0.2, fh: 0.1, ...look }, { at: 2, seconds: 4 });
  return { doc, id: ids[0], screenId: screen.patches.find((p) => p.take === 'screen').id };
}

test('a new highlight: a ring or a box, added from the library like any graphic, over the pictures', () => {
  assert.deepEqual(HIGHLIGHT_KINDS, ['ring', 'box']);
  assert.ok(GRAPHIC_TYPES.includes('highlight'));
  const ring = newHighlight('ring');
  assert.equal(ring.kind, 'ring');
  assert.equal(ring.fh, undefined, 'round on whatever frame it is put on');
  assert.equal(newHighlight('nonsense').kind, 'ring');
  const { doc, id } = project();
  const h = clipById(doc, id);
  assert.deepEqual(h.timing, { start: 2, end: 6 });
  assert.equal(h.lane, 1);
  // Compiled: a ring is as tall as wide in pixels; a box keeps its own height.
  const { plan } = planOf(addGraphic(doc, ring, { at: 0 }).doc);
  const r = plan.layers.find((l) => l.type === 'highlight' && l.kind === 'ring');
  near(plan.H * r.fh, plan.W * r.fw, 'round', 1);
  const b = plan.layers.find((l) => l.id === id);
  assert.equal(b.fh, 0.1);
  assert.equal(b.dim, 0);
  assert.equal(b.draw, 'draw');
});

test('drawn where it stands, drawn round as it comes in, the rest darkened if asked, and nothing outside its time', () => {
  const { doc, id } = project({ dim: 0.5 });
  const { plan, canvas } = planOf(doc);
  const layer = plan.layers.find((l) => l.id === id);
  const box = highlightBoxAt(plan, layer, 4);
  near(box.x, 0.65 * 1920, 'left'); near(box.y, 0.2 * 1080, 'top'); near(box.w, 0.2 * 1920, 'width'); near(box.h, 0.1 * 1080, 'height');
  assert.equal(drawnAt(layer, 0), 0);
  assert.equal(drawnAt(layer, DRAW_SECONDS / 2), 0.5);
  assert.equal(drawnAt({ ...layer, draw: 'none' }, 0), 1);
  paintFrame(canvas.ctx, plan, 2 + DRAW_SECONDS / 2);
  const calls = canvas.ctx.calls;
  const dash = calls.find((c) => c[0] === 'setLineDash');
  assert.ok(dash, 'drawn round part way');
  const [shown, gap] = dash[1];
  near(shown / gap, 0.5, 'half of it', 0.01);
  assert.ok(calls.some((c) => c[0] === 'fill' && c[1] === 'evenodd'), 'the rest of the frame darkened round it');
  assert.ok(calls.some((c) => c[0] === 'arcTo' && Math.abs(c[1] - 0.85 * 1920) < 1), 'a box with rounded corners');
  const before = planOf(doc);
  paintFrame(before.canvas.ctx, before.plan, 1);
  assert.equal(before.canvas.ctx.calls.some((c) => c[0] === 'arcTo'), false, 'not before its time');
  // A ring is an ellipse in its box.
  const ring = planOf({ ...doc, patches: doc.patches.map((p) => (p.id === id ? { ...p, kind: 'ring', draw: 'none', dim: 0 } : p)) });
  paintFrame(ring.canvas.ctx, ring.plan, 4);
  const e = ring.canvas.ctx.calls.find((c) => c[0] === 'ellipse');
  near(e[1], 0.75 * 1920, 'centred across'); near(e[2], 0.25 * 1080, 'centred down');
  assert.equal(ring.canvas.ctx.calls.some((c) => c[0] === 'setLineDash'), false, 'there at once');
});

test('a point of the frame and a point of a picture, both ways: a video, a still filling the frame, and a still in a box', () => {
  const { doc, screenId } = project();
  const { plan } = planOf(doc);
  const screen = plan.layers.find((l) => l.id === screenId);
  const src = frameToSourcePoint(plan, screen, 1, 480, 270);
  near(src.x, 0.25, 'across', 0.001); near(src.y, 0.25, 'down', 0.001);
  const back = sourcePointToFrame(plan, screen, 1, src.x, src.y);
  near(back.x, 480, 'and back across'); near(back.y, 270, 'and back down');
  // A square still filling a wide frame is cut top and bottom.
  const stills = { ...emptyProject(), patches: [
    { id: 'full', type: 'image', url: STILL, fit: 'cover', lane: 0, timing: { start: 0, end: 5 } },
    { id: 'boxed', type: 'image', url: STILL, fx: 0.1, fy: 0.1, fw: 0.3, lane: 1, timing: { start: 0, end: 5 } },
  ] };
  const p2 = planOf(stills).plan;
  const full = p2.layers.find((l) => l.id === 'full');
  const middle = frameToSourcePoint(p2, full, 1, 960, 540);
  near(middle.x, 0.5, 'middle across', 0.001); near(middle.y, 0.5, 'middle down', 0.001);
  near(frameToSourcePoint(p2, full, 1, 0, 0).y, 420 / 1920, 'the top cut away', 0.001);
  const top = sourcePointToFrame(p2, full, 1, 0.5, 420 / 1920);
  near(top.y, 0, 'drawn at the top');
  const boxed = p2.layers.find((l) => l.id === 'boxed');
  const inBox = frameToSourcePoint(p2, boxed, 1, 192 + 288, 108 + 288);
  near(inBox.x, 0.5, 'the box\'s middle', 0.001); near(inBox.y, 0.5, 'its middle down', 0.001);
  assert.equal(frameToSourcePoint(p2, boxed, 1, 10, 10), null, 'outside the box');
});

test('"Zoom to this": the picture under it zooms in on it over its time, and it stays on its part as the picture zooms', () => {
  const { doc, id, screenId } = project();
  assert.equal(pictureUnder(doc, id).id, screenId);
  const zoomed = zoomOnHighlight(doc, id, toSourceOf(doc));
  const screen = clipById(zoomed, screenId);
  assert.equal(screen.autoZoom.length, 1);
  const z = screen.autoZoom[0];
  assert.deepEqual([z.start, z.end], [2, 6], 'over the highlight\'s time, in the picture\'s own');
  near(z.x, 0.75, 'aimed across', 0.001); near(z.y, 0.25, 'aimed down', 0.001);
  assert.equal(z.level, levelFor(0.2, 0.1));
  assert.equal(z.level, 2.5, 'the box about half the frame');
  assert.ok(screen.keys.zoom.length === 4, 'made into keys');
  assert.equal(clipById(zoomed, id).on, screenId, 'pinned to the picture');
  // Held: the picture's zoomed in on the box, and the box drawn there, grown with it.
  const { plan } = planOf(zoomed);
  const layer = plan.layers.find((l) => l.id === id);
  const held = highlightBoxAt(plan, layer, 4);
  near(held.x + held.w / 2, 960, 'in the middle across', 1);
  near(held.y + held.h / 2, 540, 'in the middle down', 1);
  near(held.w, 0.2 * 1920 * 2.5, 'grown with the zoom', 1);
  // At its first instant the picture is not zoomed yet, and the box is where it was put.
  const first = highlightBoxAt(plan, layer, 2);
  near(first.x, 0.65 * 1920, 'as placed', 1);
  // Zoomed again, the zoom is not doubled; a ring's height is its width in pixels.
  assert.equal(clipById(zoomOnHighlight(zoomed, id, toSourceOf(zoomed)), screenId).autoZoom.length, 1);
  assert.equal(levelFor(0.12, 0.12 * 16 / 9), 2.3);
  // Nothing under it, or its part not on the picture: nothing changes.
  const alone = addGraphic(emptyProject(), newHighlight('ring'), { at: 0 });
  assert.equal(pictureUnder(alone.doc, alone.ids[0]), null);
  assert.equal(zoomOnHighlight(alone.doc, alone.ids[0], () => ({ x: 0.5, y: 0.5 })), alone.doc);
  assert.equal(zoomOnHighlight(doc, id, () => null), doc);
});

test('a zoom to a part added by hand, changed and taken away, on a video clip or a still', () => {
  const { doc, screenId } = project();
  const one = addRegionZoom(doc, screenId, 3);
  const z = clipById(one, screenId).autoZoom;
  assert.deepEqual(z, [{ start: 3, end: 6, x: 0.5, y: 0.5, level: 1.8 }]);
  // Moved to a part of the picture and closer; its keys follow.
  const moved = updateZoom(one, screenId, 0, { x: 0.2, y: 0.8, level: 2.6 });
  const keys = clipById(moved, screenId).keys;
  assert.ok(keys.zoom.some((k) => k.v === 2.6));
  assert.ok(keys.panX.some((k) => k.v === 0.2));
  // Another crossing it takes its place; one apart from it is kept beside it.
  assert.equal(clipById(addRegionZoom(one, screenId, 4), screenId).autoZoom.length, 1);
  const two = addRegionZoom(one, screenId, 7, { seconds: 2 });
  assert.deepEqual(clipById(two, screenId).autoZoom.map((x) => x.start), [3, 7]);
  // Near the clip's end it is as long as what is left; at its very end there is none.
  assert.equal(clipById(addRegionZoom(doc, screenId, 10.5), screenId).autoZoom[0].end, 12);
  assert.equal(addRegionZoom(doc, screenId, 11.8), doc);
  // Taken away, the keys go with it.
  const none = updateZoom(one, screenId, 0, null);
  assert.equal(clipById(none, screenId).autoZoom, undefined);
  assert.equal(clipById(none, screenId).keys, undefined);
  // A still on the timeline zooms the same way, and is drawn zoomed.
  const still = { ...emptyProject(), patches: [{ id: 'full', type: 'image', url: STILL, fit: 'cover', lane: 0, timing: { start: 0, end: 5 } }] };
  const zs = setZooms(still, 'full', [{ start: 1, end: 4, x: 0.25, y: 0.5, level: 2 }]);
  const { plan } = planOf(zs);
  const at = sourcePointToFrame(plan, plan.layers.find((l) => l.id === 'full'), 2.5, 0.25, 0.5);
  near(at.x, 960, 'the still zoomed to its left part', 1);
  assert.equal(addRegionZoom(still, 'nope', 1), still);
});

test('in the window: the library\'s ring and box, the properties of each and the zooms of any picture, and the picture point from the plan', () => {
  const lib = read('apps/desktop/renderer/apps/video/library.js');
  assert.match(lib, /highlight: \(kind\) => newHighlight\(kind\)/);
  assert.match(lib, /data-key=\{`highlight-\$\{k\}`\}/);
  assert.match(lib, /onGraphic\(NEW_LAYERS\.highlight\(k\)\)/);
  const insp = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(insp, /function HighlightProps\(/);
  assert.match(insp, /zoomOnHighlight\(d, clip\.id, toSource\)/);
  assert.match(insp, /\{ on: undefined \}/);
  assert.match(insp, /function RegionZoomProps\(/);
  assert.match(insp, /addRegionZoom\(d, clip\.id, local\)/);
  assert.match(insp, /isPicture && !\(clip\.type === 'video' && pointerOf\(doc, clip\.id\)\) \? <RegionZoomProps/);
  assert.match(insp, /clip\.type === 'highlight' \? <HighlightProps/);
  const win = read('apps/desktop/renderer/apps/video/index.js');
  assert.match(win, /toSource=\{pointOnPicture\}/);
  assert.match(win, /frameToSourcePoint\(p, \{ \.\.\.layer, keys: null \}/);
  assert.match(read('apps/desktop/renderer/apps/video/stage.js'), /layer\.type === 'highlight'( \|\| layer\.type === 'adjust')?\) return resizeCentred/);
  const host = read('packages/studio/src/host.js');
  assert.match(host, /from '\.\/highlight\.js'/);
  const pkg = JSON.parse(read('packages/studio/package.json'));
  assert.equal(pkg.exports['./highlight'], './src/highlight.js');
  assert.ok(pkg.sideEffects.includes('./src/highlight.js'));
});
