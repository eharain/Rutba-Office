// A drawn polygon (S91): a shape layer that keeps its own corners, as
// fractions of its box. The painter is the one Image, Video and Broadcast
// share, so what is asked here holds in all three: the corners are drawn where
// they were put, an outline can be left open or have a hole in it, a file with
// nonsense for corners degrades to a box, and a project keeps them exactly.
import test from 'node:test';
import assert from 'node:assert/strict';
import { applyLayerPatches, paintFrame, layerBounds, hitTestLayers } from '../packages/studio/src/index.js';
import { GEOMETRIES } from '../packages/studio/src/toolset.js';
import { FREEFORM, MOST_CORNERS, cleanRings, boxRings, canvasRings, localRings, layerMatrix, applyMatrix, undoMatrix, keptTo45, drawnPolygon } from '../packages/studio/src/freeform.js';
import { emptyImage, normaliseImage } from '../packages/studio/src/layers.js';
import { writeRimg, readRimg } from '../packages/studio/src/rimg.js';
import { emptyProject, normaliseProject, addGraphic, planPatches } from '../packages/studio/src/project.js';

/** A canvas that keeps the points it is given, where they land on the frame. */
function pointsCtx() {
  let m = [1, 0, 0, 1, 0, 0];
  const stack = [];
  const paths = [];
  let path = [];
  const mul = (n) => {
    const [a, b, c, d, e, f] = m;
    m = [a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3], a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f];
  };
  const at = (x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]].map((v) => Math.round(v * 100) / 100);
  return {
    paths,
    save() { stack.push(m); }, restore() { m = stack.pop() || m; },
    translate(x, y) { mul([1, 0, 0, 1, x, y]); }, scale(x, y) { mul([x, 0, 0, y, 0, 0]); },
    rotate(r) { mul([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]); }, transform(...n) { mul(n); },
    beginPath() { path = []; }, moveTo(x, y) { path.push(['M', ...at(x, y)]); }, lineTo(x, y) { path.push(['L', ...at(x, y)]); }, closePath() { path.push(['Z']); },
    rect(x, y, w, h) { path.push(['rect', ...at(x, y), w, h]); }, clip() {}, setLineDash() {}, clearRect() {}, fillRect() {},
    fill(rule) { paths.push({ op: 'fill', rule: rule || 'nonzero', path: [...path] }); }, stroke() { paths.push({ op: 'stroke', path: [...path] }); },
    measureText: (s) => ({ width: String(s).length * 10 }),
  };
}

function painted(patch, { W = 1000, H = 500 } = {}) {
  const plan = { W, H, duration: 5, fps: 30, theme: { bg: '#000', text: '#fff', dim: '#aaa', accent: '#ffc107' }, layers: [], images: [], videos: {}, assets: {}, context: {}, opts: { background: 'transparent' } };
  applyLayerPatches(plan, [{ id: 's', type: 'shape', ...patch }]);
  const ctx = pointsCtx();
  paintFrame(ctx, plan, 0);
  return { plan, layer: plan.layers[0], ctx, paths: ctx.paths };
}

const SIZE = { width: 1000, height: 500 };
const HOUSE = [[100, 200], [200, 100], [300, 200], [300, 400], [100, 400]];
const centred = (pts) => boxRings([pts], SIZE);

test('S91: the corners are drawn exactly where they were put, and joined up', () => {
  const box = centred(HOUSE);
  assert.deepEqual([box.fx, box.fy, box.fw, box.fh], [0.2, 0.5, 0.2, 0.6], 'the box fits the corners');
  const { layer, paths } = painted({ geometry: FREEFORM, ...box, stroke: { width: 0.004, color: '#000' } });
  assert.equal(layer.geometry, FREEFORM, 'the drawn polygon is a geometry the painter knows');
  assert.deepEqual(paths.map((p) => p.op), ['fill', 'stroke']);
  for (const p of paths) assert.deepEqual(p.path, [['M', 100, 200], ['L', 200, 100], ['L', 300, 200], ['L', 300, 400], ['L', 100, 400], ['Z']]);
});

test('S91: an open outline is not joined up, and a second outline is a hole', () => {
  const open = painted({ geometry: FREEFORM, ...centred(HOUSE), open: true, fill: null, stroke: { width: 0.004 } });
  assert.deepEqual(open.paths.map((p) => p.op), ['stroke']);
  assert.ok(!open.paths[0].path.some(([op]) => op === 'Z'), 'an open line has no joining side');
  const box = boxRings([[[0, 0], [100, 0], [100, 100], [0, 100]], [[25, 25], [75, 25], [75, 75], [25, 75]]], SIZE);
  const holed = painted({ geometry: FREEFORM, ...box, rule: 'evenodd' });
  assert.equal(holed.paths[0].rule, 'evenodd');
  assert.equal(holed.paths[0].path.filter(([op]) => op === 'M').length, 2);
  assert.equal(painted({ geometry: FREEFORM, ...box }).paths[0].rule, 'nonzero');
});

test('S91: one document draws the same picture at another size, and the box is its handles', () => {
  const box = centred(HOUSE);
  const big = painted({ geometry: FREEFORM, ...box }, { W: 2000, H: 1000 });
  assert.deepEqual(big.paths[0].path.slice(0, 3), [['M', 200, 400], ['L', 400, 200], ['L', 600, 400]]);
  const b = layerBounds(big.ctx, big.plan, big.layer);
  assert.deepEqual([b.x, b.y, b.w, b.h].map(Math.round), [200, 200, 400, 600]);
  assert.equal(hitTestLayers(big.ctx, big.plan, 400, 500)?.layer.id, 's', 'a click finds it');
});

test('S91: corners that are not corners give the plain box an unknown shape gives, never an error', () => {
  for (const rings of [undefined, null, 'x', [], [[]], [[[0, 0]]], [[['a', 'b'], [0, 1]]], [[[NaN, 0], [Infinity, 1]]], [Array.from({ length: MOST_CORNERS + 1 }, () => [0, 0])]]) {
    assert.equal(cleanRings(rings), null);
    assert.equal(painted({ geometry: FREEFORM, rings, fw: 0.2, fh: 0.2 }).layer.geometry, 'rect');
  }
  assert.deepEqual(cleanRings([[[0, 0], ['x', 1], [1, 1]], 'no']), [[[0, 0], [1, 1]]], 'the good corners of a damaged list are kept');
  assert.ok(!GEOMETRIES.includes(FREEFORM), 'the palette does not offer a shape that has no corners yet');
});

test('S91: a turned and leaned shape is drawn where canvasRings says its corners are', () => {
  const patch = { geometry: FREEFORM, ...centred(HOUSE), rot: 30, skewX: 12, skewY: -7 };
  const drawn = painted(patch).paths[0].path.filter(([op]) => op !== 'Z').map(([, x, y]) => [x, y]);
  canvasRings(patch, SIZE)[0].forEach(([x, y], i) => {
    assert.ok(Math.hypot(x - drawn[i][0], y - drawn[i][1]) < 0.05, `corner ${i}: ${x},${y} against ${drawn[i]}`);
  });
  const m = layerMatrix(patch);
  const [x, y] = undoMatrix(m, applyMatrix(m, [31, -17]));
  assert.ok(Math.hypot(x - 31, y + 17) < 1e-9);
});

test('S91: a new box for a turned shape leaves every other corner where it was', () => {
  const patch = { geometry: FREEFORM, ...centred(HOUSE), rot: 40 };
  const before = canvasRings(patch, SIZE)[0];
  const rings = localRings(patch, SIZE);
  rings[0][1] = [rings[0][1][0] + 60, rings[0][1][1] - 90];
  const next = { ...patch, ...boxRings(rings, SIZE, { at: [patch.fx * 1000, patch.fy * 500], layer: patch }) };
  assert.notEqual(next.fh, patch.fh);
  canvasRings(next, SIZE)[0].forEach(([x, y], i) => {
    if (i !== 1) assert.ok(Math.hypot(x - before[i][0], y - before[i][1]) < 0.02, `corner ${i} moved`);
  });
});

test('S91: a level line keeps a box a pixel thick, not a square one', () => {
  const box = boxRings([[[100, 50], [300, 50]]], SIZE);
  assert.equal(box.fh, 1 / 500);
  assert.deepEqual(painted({ geometry: FREEFORM, ...box, open: true, fill: null, stroke: { width: 0.004 } }).paths[0].path, [['M', 100, 50], ['L', 300, 50]]);
  assert.equal(boxRings([], SIZE), null);
});

test('S91: a project file with a drawn polygon comes back with the same corners', async () => {
  const doc = { ...emptyImage(SIZE), patches: [{ id: 'shape-1', type: 'shape', geometry: FREEFORM, ...centred(HOUSE), open: true, rule: 'evenodd', fill: { kind: 'solid', color: '#123456' }, rot: 15 }] };
  const { doc: back } = await readRimg(writeRimg(doc));
  assert.deepEqual(normaliseImage(back).patches, doc.patches);
  assert.deepEqual(painted(back.patches[0]).paths, painted(doc.patches[0]).paths);
});

test('S91: Video keeps the corners through its own project and draws the same path', () => {
  const patch = { type: 'shape', geometry: FREEFORM, ...centred(HOUSE), fill: { kind: 'solid', color: '#fff' } };
  const made = addGraphic(emptyProject(), patch, { at: 0 });
  const doc = normaliseProject(JSON.parse(JSON.stringify(made.doc || made)));
  const [clip] = planPatches(doc).filter((p) => p.type === 'shape');
  assert.deepEqual(clip.rings, patch.rings);
  assert.deepEqual(painted({ ...clip, id: 's', timing: null, enter: undefined, exit: undefined }).paths[0].path, painted(patch).paths[0].path);
});

test('S91: Shift keeps a side to the nearest 45 degrees, as long as the pointer reaches', () => {
  const near = (p, q) => p.forEach((v, i) => assert.ok(Math.abs(v - q[i]) < 1e-9, `${p} is not ${q}`));
  near(keptTo45([100, 100], [200, 110]), [200, 100]);
  near(keptTo45([100, 100], [95, 20]), [100, 20]);
  near(keptTo45([100, 100], [190, 210]), [200, 200]);
  near(keptTo45([100, 100], [20, 170]), [25, 175]);
  assert.deepEqual(keptTo45([5, 5], [5, 5]), [5, 5]);
});

test('S91: a polygon drawn by hand becomes a shape layer with its corners where they were clicked', () => {
  const shape = drawnPolygon(HOUSE, SIZE);
  assert.equal(shape.type, 'shape');
  assert.deepEqual(painted(shape).paths[0].path, [['M', 100, 200], ['L', 200, 100], ['L', 300, 200], ['L', 300, 400], ['L', 100, 400], ['Z']]);
  assert.equal(drawnPolygon([...HOUSE, HOUSE[4], HOUSE[0]], SIZE).rings[0].length, 5, 'a corner clicked twice, or the first one again, counts once');
});

test('S91: fewer than three corners, or corners all on one line, make nothing', () => {
  assert.equal(drawnPolygon([], SIZE), null);
  assert.equal(drawnPolygon([[10, 10], [90, 90]], SIZE), null);
  assert.equal(drawnPolygon([[10, 10], [90, 90], [90, 90], [10, 10]], SIZE), null);
  assert.equal(drawnPolygon([[10, 10], [50, 50], [90, 90]], SIZE), null);
  // A bow tie covers as much one way round as the other, but there is plenty to see.
  assert.ok(drawnPolygon([[0, 0], [100, 100], [100, 0], [0, 100]], SIZE));
  assert.equal(drawnPolygon(Array.from({ length: MOST_CORNERS + 1 }, (_, i) => [i % 900, (i * 7) % 400]), SIZE), null);
});
