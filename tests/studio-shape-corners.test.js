// The corners of a shape moved one by one (S91): the corner goes where it is
// put, every other corner stays where it was on the canvas however the shape
// is turned or leaned, the box follows, and a mask painted on the shape stays
// where it was painted. Ready-made shapes with straight sides give the corners
// the painter itself draws.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { FREEFORM, boxRings, canvasRings, shapeBox } from '../packages/studio/src/freeform.js';
import { GEOMETRIES } from '../packages/studio/src/toolset.js';
import { addCorner, hasCorners, moveCorner, nearestSide, recordShape, removeCorner, straightRings, withCorners, MOST_READY_CORNERS } from '../packages/studio/src/shape-path.js';
import { followMasks } from '../packages/studio/src/layers.js';

const SIZE = { width: 1000, height: 500 };
const HOUSE = [[100, 200], [200, 100], [300, 200], [300, 400], [100, 400]];
const house = (more = {}) => ({ id: 's', type: 'shape', geometry: FREEFORM, ...boxRings([HOUSE], SIZE), ...more });
const near = (got, want, what, by = 0.01) => {
  assert.equal(got.length, want.length, `${what}: ${got.length} corners, not ${want.length}`);
  got.forEach((p, i) => assert.ok(by > Math.hypot(p[0] - want[i][0], p[1] - want[i][1]), `${what}: corner ${i} is at ${p}, not ${want[i]}`));
};

test('S91: a corner goes where it is put and no other corner moves, turned or leaned', () => {
  for (const place of [{}, { rot: 30 }, { rot: -75, skewX: 20 }, { skewY: -15 }]) {
    const patch = house(place);
    const before = canvasRings(patch, SIZE)[0];
    const change = moveCorner(patch, SIZE, [0, 1], [640, 30]);
    const after = canvasRings({ ...patch, ...change }, SIZE)[0];
    near(after, before.map((p, i) => (i === 1 ? [640, 30] : p)), JSON.stringify(place));
    for (const ring of change.rings) for (const [u, v] of ring) assert.ok(u >= 0 && u <= 1 && v >= 0 && v <= 1, 'the box holds every corner');
    assert.equal(change.rot, undefined, 'the turn is left as it is');
  }
});

test('S91: a corner is added on a side and taken away again, never below three', () => {
  const patch = house({ rot: 20 });
  const before = canvasRings(patch, SIZE)[0];
  const mid = [(before[4][0] + before[0][0]) / 2, (before[4][1] + before[0][1]) / 2];
  const side = nearestSide(patch, SIZE, [mid[0] + 2, mid[1]], 6);
  assert.deepEqual(side.at, [0, 4], 'the side that joins the last corner to the first one');
  assert.equal(nearestSide(patch, SIZE, [mid[0] + 40, mid[1] + 40], 6), null);
  let next = { ...patch, ...addCorner(patch, SIZE, side.at, mid) };
  near(canvasRings(next, SIZE)[0], [...before, mid], 'added');
  next = { ...next, ...removeCorner(next, SIZE, [0, 5]) };
  near(canvasRings(next, SIZE)[0], before, 'taken away');
  next = { ...next, ...removeCorner(next, SIZE, [0, 0]) };
  next = { ...next, ...removeCorner(next, SIZE, [0, 0]) };
  assert.equal(next.rings[0].length, 3);
  assert.equal(removeCorner(next, SIZE, [0, 0]), null);
  assert.equal(removeCorner(next, SIZE, [4, 0]), null);
});

test('S91: an open outline has no side between its last corner and its first', () => {
  const on = [100, 300];
  assert.deepEqual(nearestSide(house(), SIZE, on, 6).at, [0, 4]);
  assert.equal(nearestSide(house({ open: true }), SIZE, on, 6), null);
});

test('S91: a ready-made shape with straight sides becomes corners without changing its look; one with a curve does not', () => {
  const straight = [];
  for (const geometry of GEOMETRIES) {
    const patch = { id: 's', type: 'shape', geometry, fx: 0.4, fy: 0.5, fw: 0.3, fh: 0.4, rot: 25 };
    const { w, h } = shapeBox(patch, SIZE);
    const { steps, rule } = recordShape(patch, w, h);
    const curved = steps.some(([name]) => !['moveTo', 'lineTo', 'closePath', 'rect'].includes(name));
    const corners = steps.reduce((n, [name]) => n + (name === 'rect' ? 4 : name === 'closePath' ? 0 : 1), 0);
    assert.equal(hasCorners(patch, SIZE), !curved && MOST_READY_CORNERS >= corners, geometry);
    if (!hasCorners(patch, SIZE)) { assert.equal(withCorners(patch, SIZE), null); continue; }
    straight.push(geometry);
    const made = withCorners(patch, SIZE);
    assert.equal(made.geometry, FREEFORM);
    assert.equal(made.rule || null, rule);
    // Where the painter's own corners land once the layer is turned.
    const a = (25 * Math.PI) / 180;
    const seen = straightRings(patch, SIZE).rings.flat().map(([x, y]) => [400 + x * Math.cos(a) - y * Math.sin(a), 250 + x * Math.sin(a) + y * Math.cos(a)]);
    near(canvasRings(made, SIZE).flat(), seen, geometry);
  }
  for (const g of ['rect', 'triangle', 'polygon', 'star', 'diamond', 'arrow', 'frame', 'plus']) assert.ok(straight.includes(g), `${g} has corners to edit`);
  for (const g of ['ellipse', 'pill', 'cloud', 'ring', 'wave']) assert.ok(!straight.includes(g), `${g} has none`);
  assert.equal(hasCorners({ type: 'shape', geometry: 'rect', fw: 0.3, fh: 0.4, radius: 0.2 }, SIZE), false, 'rounded corners are curves');
  assert.equal(hasCorners({ type: 'text' }, SIZE), false);
});

test('S91: a mask painted on a shape stays where it is when a corner moves, and still goes with the shape when that moves', () => {
  const paintMask = { url: 'rimg:bitmaps/m.png', fx: 0.2, fy: 0.5, fw: 0.2, fh: 0.6 };
  const patch = house({ paintMask });
  const doc = { size: SIZE, patches: [patch] };
  const quadOf = (d, p) => { const b = shapeBox(p, SIZE); return [[b.x - b.w / 2, b.y - b.h / 2], [b.x + b.w / 2, b.y - b.h / 2], [b.x + b.w / 2, b.y + b.h / 2], [b.x - b.w / 2, b.y + b.h / 2]]; };
  const edit = (change) => followMasks(doc, { ...doc, patches: [{ ...patch, ...change }] }, quadOf).patches[0].paintMask;
  assert.deepEqual(edit(moveCorner(patch, SIZE, [0, 1], [640, 30])), paintMask);
  assert.notDeepEqual(edit({ fx: patch.fx + 0.1 }), paintMask);
});

test('S91: a corner is read out with its own number, so no two on one shape sound the same', () => {
  const labels = JSON.parse(readFileSync(new URL('../packages/office-ui/src/catalogues/labels.json', import.meta.url), 'utf8'));
  const english = (labels.labels || labels)['image.corners.corner-of'].english;
  assert.match(english, /\{n\}/);
  assert.match(english, /\{total\}/);
  const stage = readFileSync(new URL('../apps/desktop/renderer/apps/image/corners.js', import.meta.url), 'utf8');
  assert.match(stage, /aria-label=\{t\('image\.corners\.corner-of', \{ n, total \}\)\}/);
});
