// A colour look on one clip, or inside a box (S14): an adjustment layer put
// on one clip changes that clip's own pixels and nothing under or around it,
// on whatever track it stands, as strong as its opacity; one in a box changes
// only inside the box; one over the whole frame still changes all under it.
// Drawn here on a small canvas of real pixels, so the colours are checked.
// In Video, a look in a box is picked, moved and sized on the picture; one
// over the whole frame or on a clip is picked on the timeline.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import '../packages/studio/src/toolset.js';
import { buildPlan, paintFrame } from '../packages/studio/src/index.js';
import { emptyProject, planPatches } from '../packages/studio/src/project.js';
import { BOXED_KINDS, lookInBox, liveLayers } from '../apps/desktop/renderer/apps/video/stage-pick.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

/* ── a canvas of real pixels, enough for pictures, surfaces and adjustments ── */

const parse = (c) => {
  const s = String(c || '');
  let m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(s);
  if (m) return [parseInt(m[1], 16), parseInt(m[2], 16), parseInt(m[3], 16), 255];
  m = /^rgba?\(([^)]+)\)$/.exec(s);
  if (m) { const p = m[1].split(',').map(Number); return [p[0], p[1], p[2], Math.round((p[3] ?? 1) * 255)]; }
  return [0, 0, 0, 255];
};
class Pixels {
  constructor(w, h) { this.width = w; this.height = h; this.data = new Uint8ClampedArray(w * h * 4); this.ctx = pixelCtx(this); }
  getContext() { return this.ctx; }
}
function pixelCtx(canvas) {
  const stack = [];
  let st = { e: 0, f: 0, alpha: 1, op: 'source-over', fill: '#000000' };
  const put = (x, y, rgba, a) => {
    if (x < 0 || y < 0 || x >= canvas.width || y >= canvas.height) return;
    const i = (y * canvas.width + x) * 4;
    const d = canvas.data;
    const sa = (rgba[3] / 255) * a;
    const da = d[i + 3] / 255;
    const oa = sa + da * (1 - sa);
    for (let c = 0; c < 3; c++) d[i + c] = oa > 0 ? (rgba[c] * sa + d[i + c] * da * (1 - sa)) / oa : 0;
    d[i + 3] = oa * 255;
  };
  const fillBox = (x, y, w, h, rgba) => {
    const x0 = Math.round(x + st.e); const y0 = Math.round(y + st.f);
    for (let yy = y0; yy < y0 + Math.round(h); yy++) for (let xx = x0; xx < x0 + Math.round(w); xx++) put(xx, yy, rgba, st.alpha);
  };
  const ctx = {
    canvas,
    save() { stack.push({ ...st }); },
    restore() { if (stack.length) st = stack.pop(); },
    translate(x, y) { st.e += x; st.f += y; },
    setTransform(a, b, c, d, e, f) { if (typeof a === 'object' && a) { st.e = a.e || 0; st.f = a.f || 0; } else { st.e = e || 0; st.f = f || 0; } },
    getTransform() { return { a: 1, b: 0, c: 0, d: 1, e: st.e, f: st.f }; },
    fillRect(x, y, w, h) { fillBox(x, y, w, h, parse(st.fill)); },
    clearRect() { canvas.data.fill(0); },
    drawImage(src, ...a) {
      if (src instanceof Pixels) {
        const [x, y] = a;
        for (let yy = 0; yy < src.height; yy++) for (let xx = 0; xx < src.width; xx++) {
          const i = (yy * src.width + xx) * 4;
          if (src.data[i + 3]) put(xx + Math.round(x + st.e), yy + Math.round(y + st.f), [src.data[i], src.data[i + 1], src.data[i + 2], src.data[i + 3]], st.alpha);
        }
        return;
      }
      const [dx, dy, dw, dh] = a.length >= 8 ? a.slice(4) : a;
      fillBox(dx, dy, dw, dh, src.rgba);
    },
    getImageData(x, y, w, h) {
      const out = new Uint8ClampedArray(w * h * 4);
      for (let yy = 0; yy < h; yy++) out.set(canvas.data.subarray(((y + yy) * canvas.width + x) * 4, ((y + yy) * canvas.width + x + w) * 4), yy * w * 4);
      return { data: out, width: w, height: h };
    },
    putImageData(img, x, y) {
      for (let yy = 0; yy < img.height; yy++) canvas.data.set(img.data.subarray(yy * img.width * 4, (yy + 1) * img.width * 4), ((y + yy) * canvas.width + x) * 4);
    },
    measureText: (s) => ({ width: String(s).length * 4 }),
    createLinearGradient: () => ({ addColorStop() {} }),
    createRadialGradient: () => ({ addColorStop() {} }),
  };
  Object.defineProperty(ctx, 'fillStyle', { get: () => st.fill, set: (v) => { st.fill = v; } });
  Object.defineProperty(ctx, 'globalAlpha', { get: () => st.alpha, set: (v) => { st.alpha = v; } });
  Object.defineProperty(ctx, 'globalCompositeOperation', { get: () => st.op, set: (v) => { st.op = v; } });
  return new Proxy(ctx, { get: (o, k) => (k in o ? o[k] : () => {}), set: (o, k, v) => { if (k in o) o[k] = v; return true; } });
}
globalThis.OffscreenCanvas = Pixels;

const W = 40;
const H = 20;
const RED = { img: { rgba: [200, 40, 40, 255] }, width: 40, height: 20 };
const GREEN = { img: { rgba: [40, 160, 60, 255] }, width: 10, height: 10 };

/** A wide red picture over the whole frame, a green one in a box on the right, and a look that inverts colour. */
function film(look) {
  return {
    ...emptyProject(),
    options: { ...emptyProject().options, frame: { width: W, height: H } },
    patches: [
      { id: 'bg', type: 'image', url: 'red', fit: 'cover', lane: 0, timing: { start: 0, end: 5 } },
      { id: 'inset', type: 'image', url: 'green', fx: 0.75, fy: 0.25, fw: 0.2, lane: 1, timing: { start: 0, end: 5 } },
      { id: 'look', type: 'adjust', adjust: { invert: true }, lane: 2, timing: { start: 0, end: 5 }, ...look },
    ],
  };
}
function painted(doc, t = 1) {
  const canvas = new Pixels(W, H);
  const plan = buildPlan({ canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos: {}, assets: { red: RED, green: GREEN } });
  paintFrame(canvas.getContext(), plan, t);
  return { at: (x, y) => Array.from(canvas.data.subarray((y * W + x) * 4, (y * W + x) * 4 + 3)), plan };
}
const BG = [5, 15];
const IN = [32, 7];
const inverted = (c) => c.map((v) => 255 - v);

test('a look over the whole frame changes every track under it, as it did', () => {
  const p = painted(film({}));
  assert.deepEqual(p.at(...BG), inverted(RED.img.rgba.slice(0, 3)));
  assert.deepEqual(p.at(...IN), inverted(GREEN.img.rgba.slice(0, 3)));
});

test('a look on one clip changes that clip alone: the picture under it is as it was', () => {
  const p = painted(film({ on: 'inset' }));
  assert.deepEqual(p.at(...IN), inverted(GREEN.img.rgba.slice(0, 3)));
  assert.deepEqual(p.at(...BG), RED.img.rgba.slice(0, 3));
});

test('on a clip lower down: that clip is changed and what stands over it is not, whatever track the look is on', () => {
  const p = painted(film({ on: 'bg' }));
  assert.deepEqual(p.at(...BG), inverted(RED.img.rgba.slice(0, 3)));
  assert.deepEqual(p.at(...IN), GREEN.img.rgba.slice(0, 3), 'the inset over it keeps its colour');
});

test('as strong as its opacity; outside its time, or on a clip not there, it changes nothing', () => {
  const half = painted(film({ on: 'inset', opacity: 0.5 })).at(...IN);
  GREEN.img.rgba.slice(0, 3).forEach((c, i) => assert.ok(Math.abs(half[i] - (c + (255 - c)) / 2) <= 1, `${half} is halfway`));
  const later = { ...film({ on: 'inset' }) };
  later.patches = later.patches.map((p) => (p.id === 'look' ? { ...p, timing: { start: 3, end: 5 } } : p));
  assert.deepEqual(painted(later, 1).at(...IN), GREEN.img.rgba.slice(0, 3));
  const nowhere = painted(film({ on: 'gone' }));
  assert.deepEqual(nowhere.at(...IN), GREEN.img.rgba.slice(0, 3));
  assert.deepEqual(nowhere.at(...BG), RED.img.rgba.slice(0, 3));
});

test('a look inside a box changes inside the box only', () => {
  const p = painted(film({ fx: 0.25, fy: 0.5, fw: 0.3, fh: 0.6 }));
  assert.deepEqual(p.at(10, 10), inverted(RED.img.rgba.slice(0, 3)), 'inside the box');
  assert.deepEqual(p.at(...IN), GREEN.img.rgba.slice(0, 3), 'outside it');
  assert.deepEqual(p.at(1, 1), RED.img.rgba.slice(0, 3), 'outside it, on the left');
});

test('on the stage: a look in a box is picked, moved and sized there; one over the frame or on a clip is not', () => {
  assert.ok(BOXED_KINDS.includes('adjust'));
  assert.equal(lookInBox({ type: 'adjust', fw: 0.3 }), true);
  assert.equal(lookInBox({ type: 'adjust' }), false);
  assert.equal(lookInBox({ type: 'adjust', fw: 0.3, on: 'inset' }), false);
  const live = (look) => liveLayers(painted(film(look)).plan, 1).map((l) => l.id);
  assert.ok(live({ fx: 0.25, fy: 0.5, fw: 0.3, fh: 0.6 }).includes('look'));
  assert.ok(!live({}).includes('look'));
  assert.ok(!live({ on: 'inset' }).includes('look'));
});

test('wired: the look\'s properties say where it colours; the engine paints a clip with its looks on its own surface', () => {
  const insp = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(insp, /function LookPlace\(/);
  assert.match(insp, /<LookPlace doc=\{doc\} clip=\{clip\} set=\{set\} \/>/);
  assert.match(insp, /on: v\.slice\(3\)/);
  const engine = read('packages/studio/src/index.js');
  assert.match(engine, /const masked = pm \|\| looks \? beginMasked\(ctx, plan, layer\) : null;/);
  assert.match(engine, /if \(looks\) paintLooks\(g, plan, layer, looks, time\);/);
  assert.match(read('packages/studio/src/adjust.js'), /paintOn: paintAdjustOn/);
  assert.match(read('apps/desktop/renderer/apps/video/stage.js'), /picked\.type === 'adjust'/);
});
