/**
 * Image, the two gaps step 6 left in S26. An inserted text box is placed as
 * every inserted layer is, dragged out or clicked in, and only then typed in.
 * Skew by degrees, which leaned only picture layers, takes a picture with no
 * layers (Free Transform takes its one picture at once) and a shape, which
 * leans as it is and keeps its outline: the engine's wrapper draws the lean
 * beside the turn, and finds the shape where it is drawn.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { emptyImage, imagePatches, setLayer } from '../packages/studio/src/layers.js';
import { buildImagePlan } from '../packages/studio/src/image.js';
import { paintFrame, hitTestLayers, unleanPoint } from '../packages/studio/src/index.js';
import '../packages/studio/src/toolset.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

/** A canvas that writes down every call made on it. */
function recorder() {
  const calls = [];
  const state = { globalAlpha: 1, globalCompositeOperation: 'source-over', fillStyle: '', strokeStyle: '', font: '', lineWidth: 1, filter: 'none' };
  const fixed = {
    calls,
    measureText: (s) => ({ width: String(s).length * 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
    createLinearGradient: () => ({ addColorStop() {} }),
    createRadialGradient: () => ({ addColorStop() {} }),
    createPattern: () => null,
    getImageData: (x, y, w, h) => ({ data: new Uint8ClampedArray(w * h * 4), width: w, height: h }),
  };
  const ctx = new Proxy(state, {
    get: (o, k) => (k in fixed ? fixed[k] : k in o ? o[k] : (...args) => { calls.push({ name: k, args }); }),
    set: (o, k, v) => { o[k] = v; return true; },
  });
  return { width: 0, height: 0, ctx, getContext: () => ctx };
}
globalThis.OffscreenCanvas ??= class { constructor(w, h) { this.width = w; this.height = h; this.c = recorder(); } getContext() { return this.c.ctx; } };

const SHAPE = { id: 'shape-1', type: 'shape', geometry: 'rect', fx: 0.5, fy: 0.5, fw: 0.2, fh: 0.2, radius: 0, fill: { kind: 'solid', color: '#2f7de1' } };
const doc = (patch = SHAPE) => ({ ...emptyImage({ width: 400, height: 400 }), patches: [patch] });
const planOf = (d, canvas = recorder()) => ({ canvas, plan: buildImagePlan({ canvas, size: d.size, options: d.options, layerPatches: imagePatches(d) }) });

test('a shape leaned by degrees is drawn leaned about its middle, and as it was with no lean', () => {
  const plain = planOf(doc());
  paintFrame(plain.canvas.ctx, plain.plan, 0);
  assert.ok(!plain.canvas.ctx.calls.some((c) => c.name === 'transform'), 'no lean, no transform: the same calls as before');

  const leaned = planOf(setLayer(doc(), 'shape-1', { skewX: 30, skewY: -10 }));
  const layer = leaned.plan.layers.find((l) => l.id === 'shape-1');
  assert.equal(layer.skewX, 30);
  assert.equal(layer.skewY, -10);
  paintFrame(leaned.canvas.ctx, leaned.plan, 0);
  const calls = leaned.canvas.ctx.calls;
  const at = calls.findIndex((c) => c.name === 'transform');
  assert.ok(at >= 0, 'the lean is drawn');
  const [a, b, c, d, e, f] = calls[at].args;
  assert.equal(a, 1);
  assert.equal(d, 1);
  assert.equal(e, 0);
  assert.equal(f, 0);
  assert.ok(Math.abs(c + Math.tan(Math.PI / 6)) < 1e-9, 'across: the top slides right');
  assert.ok(Math.abs(b - Math.tan(-Math.PI / 18)) < 1e-9, 'down: the right side rises for a negative angle');
  // About its middle: moved there first and back after.
  assert.deepEqual(calls[at - 1], { name: 'translate', args: [200, 200] });
  assert.deepEqual(calls[at + 1], { name: 'translate', args: [-200, -200] });
  assert.ok(calls.slice(at).some((x) => x.name === 'fill' || x.name === 'fillRect'), 'and the shape is painted after it');
  // Held to 80 degrees either way.
  assert.equal(planOf(setLayer(doc(), 'shape-1', { skewX: 200 })).plan.layers[0].skewX, 80);
  // Taken off, it is upright again.
  assert.equal(planOf(setLayer(doc(), 'shape-1', { skewX: undefined, skewY: undefined })).plan.layers[0].skewX, undefined);
});

test('a leaned shape is found where it is drawn, not where it stood', () => {
  const { canvas, plan } = planOf(setLayer(doc(), 'shape-1', { skewX: 45 }));
  // The upright box is 160 to 240 both ways. Leaned 45 degrees across, its top edge runs from 200 to 280.
  assert.equal(hitTestLayers(canvas.ctx, plan, 270, 165)?.layer.id, 'shape-1', 'the top right, slid right, is the shape');
  assert.equal(hitTestLayers(canvas.ctx, plan, 170, 165), null, 'the top left of the upright box is empty now');
  const b = { x: 160, y: 160, w: 80, h: 80 };
  assert.deepEqual(unleanPoint({ skewX: 0 }, b, 5, 6), { x: 5, y: 6 }, 'no lean, the point as it is');
});

test('Skew in Free Transform: a shape leans as it is, and a picture with no layers is taken at once', () => {
  const image = read('apps/desktop/renderer/apps/image.js');
  assert.match(image, /const LEANED_TYPES = new Set\(\['shape'\]\)/);
  const skew = image.slice(image.indexOf('const skewBy'), image.indexOf('const resetTransform'));
  assert.match(skew, /LEANED_TYPES\.has\(p\.type\)[\s\S]*setLayer\(x, p\.id, \{ skewX: across \|\| undefined, skewY: down \|\| undefined \}\)/, 'a shape is leaned, not turned into pixels');
  const reset = image.slice(image.indexOf('const resetTransform'), image.indexOf('const resetTransform') + 500);
  assert.match(reset, /skewX: undefined, skewY: undefined/, 'Reset stands it upright');
  const pick = image.slice(image.indexOf('const pickTool'), image.indexOf('// The selection belongs to one canvas size'));
  assert.match(pick, /\(id === 'transform' \|\| id === 'perspective'\) && !selected\.length/);
  assert.match(pick, /d\?\.patches\.length === 1\) setSelected\(\[d\.patches\[0\]\.id\]\)/, 'the one picture is chosen');
  assert.match(image, /canLean: Boolean\(chosen && LEANED_TYPES\.has\(chosen\.type\)/);
  const tools = read('apps/desktop/renderer/apps/image/tools.js');
  const lean = tools.slice(tools.indexOf('state.canLean ?'), tools.indexOf("image.tools.choose-picture-paint')}</span>;"));
  for (const role of ['skew-x', 'skew-y', 'reset-transform', 'transform-done', 'lean-note']) assert.ok(lean.includes(role), role);
  assert.match(lean, /image\.tools\.lean-shape-sideways/);
  assert.match(read('apps/desktop/renderer/apps/image/stage.js'), /unleanPoint\(layer, b, px, py\)/, 'the Image stage finds a leaned shape where it is drawn');
});

test('Insert, Text: the box is placed first and then typed in, its words selected', () => {
  const image = read('apps/desktop/renderer/apps/image.js');
  assert.match(image, /const PLACED_TYPES = new Set\(\[[^\]]*'textblock'[^\]]*\]\)/);
  assert.match(image, /<InsertGroups onAdd=\{\(patch\) => addLayerPatch\(patch\)\}/, 'Insert no longer starts typing by itself');
  assert.match(image, /onPlacedDone=\{\(id\) => \{ if \(layeredRef\.current\?\.patches\.find\(\(p\) => p\.id === id\)\?\.type === 'textblock'\) startTyping\(id, \{ all: true \}\); \}\}/);
  const stage = read('apps/desktop/renderer/apps/image/stage.js');
  const place = stage.slice(stage.indexOf('const place = '), stage.indexOf('const begin = '));
  assert.match(place, /if \(self && words\) \{ onPlacedDone\?\.\(id\); return true; \}/, 'a press on the box itself types in it where it is');
  assert.match(place, /if \(words\) change = placedTextBox\(/);
  assert.match(place, /apply\(toPlan\(ev\), ev\);\s*onPlacedDone\?\.\(id\);/, 'typed in once the drag ends');
  assert.match(stage, /onPlaced\?\.\(\); onPlacedDone\?\.\(placing\);/, 'Esc leaves it in the middle and types in it there');
});
