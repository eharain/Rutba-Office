// A scene's tall layout (packages/studio/src/tall.js): made from the wide one,
// the sources kept, stacked and cropped to fit, and a layout kept by hand.

import test from 'node:test';
import assert from 'node:assert/strict';
import { makeTallLayers, cropToFill, tallSize, tallStackOf, setTallLayers, tallLayersFor, normaliseTallLayouts, clipAspect, changeTall, tallItemOf, tallPlacedAt, TALL_RATIO } from '../packages/studio/src/tall.js';
import { normaliseStack, addItem, emptyStack, boxedAs, shapedAs, clippedTo, frameToSource } from '../packages/studio/src/stack.js';

const item = (id, kind, on = true, more = {}) => ({ id, kind, on, ref: id, name: '', live: true, box: { x: 0, y: 0, w: 1, h: 1 }, crop: null, shape: 'rect', mirror: false, text: '', subtitle: '', path: '', ...more });
const near = (a, b, eps = 0.01) => assert.ok(Math.abs(a - b) < eps, `${a} is near ${b}`);

test('the tall sizes', () => {
  assert.deepEqual(tallSize(720), { width: 720, height: 1280 });
  assert.deepEqual(tallSize(1080), { width: 1080, height: 1920 });
  assert.deepEqual(tallSize(999), { width: 1080, height: 1920 });
});

test('a crop to fill is cut about the middle of the clip', () => {
  const c = cropToFill(16 / 9, null, 9 / 16);
  near(c.w, (9 / 16) / (16 / 9));
  near(c.x, (1 - c.w) / 2);
  assert.equal(c.h, 1);
  assert.equal(cropToFill(16 / 9, null, 16 / 9), null, 'already that shape');
  const tall = cropToFill(9 / 16, null, 16 / 9);
  assert.equal(tall.w, 1);
  near(tall.y, (1 - tall.h) / 2);
});

test('one picture fills the tall frame, cropped', () => {
  const [l] = makeTallLayers([item('cam', 'camera')], { aspectOf: () => 16 / 9 });
  assert.deepEqual(l.box, { x: 0, y: 0, w: 1, h: 1 });
  near(clipAspect(16 / 9, l.crop), 9 / 16);
  assert.equal(l.shape, 'rect');
});

test('a screen and a camera: the screen whole across the top, the camera cropped to the rest', () => {
  const layers = makeTallLayers([item('c', 'camera', true, { box: { x: 0.7, y: 0.6, w: 0.25, h: 0.3 }, shape: 'circle' }), item('s', 'screen')], { aspectOf: () => 16 / 9 });
  const screen = layers.find((l) => l.id === 's');
  const camera = layers.find((l) => l.id === 'c');
  assert.equal(screen.box.y, 0);
  near(screen.box.h, (9 / 16) / (16 / 9));
  assert.equal(screen.crop, null, 'shown whole');
  near(camera.box.y, screen.box.h);
  near(camera.box.y + camera.box.h, 1);
  near(clipAspect(16 / 9, camera.crop), (9 / 16) / camera.box.h);
  assert.equal(camera.shape, 'rect');
});

test('a web page is as tall as the frame and fills it, with the camera over its lower part and a title and a picture over both (B186)', () => {
  const wide = { x: 0, y: 0.2, w: 1, h: 0.5 };
  const layers = makeTallLayers([
    item('page', 'web', true, { crop: wide }),
    item('t', 'title', true, { text: 'Hi' }),
    item('logo', 'picture'),
    item('c', 'camera'),
  ], { aspectOf: (it) => (it.kind === 'picture' ? 1 : 16 / 9) });
  assert.deepEqual(layers.map((l) => l.id), ['t', 'logo', 'c', 'page'], 'the page is under them all, wherever it is in the list');
  const page = layers.at(-1);
  assert.deepEqual(page, { id: 'page', box: { x: 0, y: 0, w: 1, h: 1 }, crop: null, shape: 'rect' }, 'all of the tall page: the crop was drawn on the wide one');
  const cam = layers[2];
  near(cam.box.y + cam.box.h, 1);
  assert.ok(cam.box.y >= 0.6 && cam.box.w === 1, JSON.stringify(cam.box));
  near(clipAspect(16 / 9, cam.crop), (cam.box.w * TALL_RATIO) / cam.box.h);
});

test('two cameras share the page\'s foot, and however many sources there are the upper half of the page is seen', () => {
  const two = makeTallLayers([item('a', 'camera'), item('b', 'netcam'), item('page', 'web')], { aspectOf: () => 16 / 9 });
  assert.deepEqual(two.slice(0, 2).map((l) => [l.box.x, l.box.w]), [[0, 0.5], [0.5, 0.5]]);
  const many = makeTallLayers([item('s', 'screen'), item('page', 'web'), item('p2', 'web'), ...'abcde'.split('').map((n) => item(n, 'guest'))], { aspectOf: () => 16 / 9 });
  assert.equal(many.length, 8);
  assert.equal(many.at(-1).id, 'page');
  for (const l of many.slice(0, -1)) assert.ok(l.box.y >= 0.499 && l.box.y + l.box.h <= 1.001, JSON.stringify(l));
});

test('a tall layout with a web page changed by hand stays as it is', () => {
  const mine = [{ id: 'page', box: { x: 0, y: 0, w: 1, h: 0.4 }, crop: null, shape: 'rect' }, { id: 'c', box: { x: 0, y: 0.4, w: 1, h: 0.6 }, crop: null, shape: 'rect' }];
  const stack = setTallLayers({ ...emptyStack(), scene: 'own', items: [item('page', 'web'), item('c', 'camera')] }, 'own', mine);
  assert.deepEqual(tallLayersFor(stack, 'own', { aspectOf: () => 16 / 9 }), mine);
});

test('things that are not shown stay out; titles and pictures go over the pictures', () => {
  const layers = makeTallLayers([
    item('t', 'title', true, { text: 'Hi' }),
    item('logo', 'picture'),
    item('hid', 'camera', false),
    item('s', 'screen'),
  ], { aspectOf: (it) => (it.kind === 'picture' ? 1 : 16 / 9) });
  assert.deepEqual(layers.map((l) => l.id), ['t', 'logo', 's']);
  assert.ok(layers[0].box.y > 0.8);
  assert.ok(layers[1].box.x > 0.7);
});

test('nothing shown is nothing', () => {
  assert.deepEqual(makeTallLayers([item('s', 'screen', false)]), []);
});

test('a tall stack: same items in tall places, hidden ones hidden, a web page drawn from its tall render', () => {
  const stack = { ...normaliseStack(null), items: [item('w', 'web'), item('c', 'camera', false)] };
  const tall = tallStackOf(stack, 'x', { aspectOf: () => 16 / 9 });
  assert.equal(tall.items[0].id, 'w');
  assert.equal(tall.items[0].tall, true);
  assert.equal(tall.items[1].on, false);
});

test('a layout changed by hand is kept under its scene, and only while it covers what is shown', () => {
  let stack = { ...emptyStack(), items: [item('s', 'screen')] };
  const mine = [{ id: 's', box: { x: 0, y: 0.25, w: 1, h: 0.5 }, crop: null, shape: 'rect' }];
  stack = setTallLayers(stack, 'scene-1', mine);
  assert.deepEqual(tallLayersFor(stack, 'scene-1', {}).map((l) => l.box), [mine[0].box]);
  assert.notDeepEqual(tallLayersFor(stack, 'other', {})[0].box, mine[0].box, 'another scene makes its own');
  const more = { ...stack, items: [...stack.items, item('c', 'camera')] };
  assert.equal(tallLayersFor(more, 'scene-1', {}).length, 2, 'a new source falls back to a made layout');
  assert.deepEqual(setTallLayers(stack, 'scene-1', null).tall, {});
});

test('tall layouts survive being stored; anything else is dropped', () => {
  const raw = { 'own-0': [{ id: 's', box: { x: 0, y: 0, w: 1, h: 0.5 }, crop: null, shape: 'nope' }, 5], bad: 'x' };
  const out = normaliseTallLayouts(raw);
  assert.deepEqual(Object.keys(out), ['own-0']);
  assert.equal(out['own-0'].length, 1);
  assert.equal(out['own-0'][0].shape, 'rect');
  const stored = normaliseStack({ ...emptyStack(), tall: raw });
  assert.deepEqual(stored.tall['own-0'][0].box, { x: 0, y: 0, w: 1, h: 0.5 });
});

test('a web page is a kind of source the stack keeps by its address', () => {
  const { stack, id } = addItem(emptyStack(), { kind: 'web', ref: 'https://shop.example/show/products/summer', name: 'Summer' });
  const it = stack.items.find((x) => x.id === id);
  assert.equal(it.kind, 'web');
  assert.equal(it.ref, 'https://shop.example/show/products/summer');
  assert.equal(it.mirror, false);
  assert.deepEqual(it.box, { x: 0, y: 0, w: 1, h: 1 });
  const again = normaliseStack({ ...stack });
  assert.equal(again.items[0].kind, 'web');
  assert.equal(again.items[0].sound, false, 'sound off until turned on');
});

test('a source changed in the tall picture leaves the wide one, and the rest of the layout, as they were (B185)', () => {
  const stack = { ...emptyStack(), scene: 'screen-camera', items: [item('c', 'camera', true, { keep: true, box: { x: 0.7, y: 0.6, w: 0.25, h: 0.25 } }), item('s', 'screen'), item('off', 'camera', false)] };
  const opts = { aspectOf: () => 16 / 9 };
  const at = { aspect: 16 / 9, frame: TALL_RATIO };
  const wide = JSON.stringify(stack.items);
  const screen = tallItemOf(stack, 's', opts);

  let next = changeTall(stack, 'c', (it) => tallPlacedAt(it, 'tr', at), opts);
  const corner = tallItemOf(next, 'c', opts);
  assert.equal(JSON.stringify(next.items), wide);
  assert.deepEqual(tallItemOf(next, 's', opts), screen);
  near(corner.box.x + corner.box.w, 0.97);
  near((corner.box.w * TALL_RATIO) / corner.box.h, clipAspect(16 / 9, corner.crop), 0.02);

  next = changeTall(next, 'c', (it) => boxedAs(it, { w: 0.2 }), opts);
  near(tallItemOf(next, 'c', opts).box.h, corner.box.h * (0.2 / corner.box.w));

  next = changeTall(next, 'c', (it) => shapedAs(it, 'circle', at), opts);
  const round = tallItemOf(next, 'c', opts);
  assert.equal(round.shape, 'circle');
  near(round.box.h, 0.2 * TALL_RATIO, 0.001);

  next = changeTall(next, 's', (it) => clippedTo(it, { x: 0, y: 0, w: 0.5, h: 1 }, at), opts);
  const cut = tallItemOf(next, 's', opts);
  assert.deepEqual(cut.crop, { x: 0, y: 0, w: 0.5, h: 1 });
  near((cut.box.w * TALL_RATIO) / cut.box.h, 8 / 9, 0.01);
  assert.equal(JSON.stringify(next.items), wide);

  assert.equal(changeTall(stack, 'off', (it) => ({ ...it, shape: 'circle' }), opts), stack, 'a source not in the picture has nothing to change');
});

test('Fill in the tall frame covers it, and a crop drawn there is taken from the right part of the source', () => {
  const it = item('c', 'camera', true, { box: { x: 0, y: 0.5, w: 1, h: 0.25 } });
  const filled = tallPlacedAt(it, 'fill', { aspect: 16 / 9 });
  assert.deepEqual(filled.box, { x: 0, y: 0, w: 1, h: 1 });
  near(clipAspect(16 / 9, filled.crop), TALL_RATIO);
  const round = tallPlacedAt({ ...it, shape: 'circle' }, 'fill', { aspect: 16 / 9 });
  assert.equal(round.box.w, 1);
  near(round.box.h, TALL_RATIO, 0.001);
  // A square source in a tall box is drawn across its middle: a point a quarter down the picture is a quarter down the source.
  const p = frameToSource(item('q', 'picture'), 0.5, 0.5 - TALL_RATIO / 4, { aspect: 1, frame: TALL_RATIO });
  near(p.x, 0.5, 0.001);
  near(p.y, 0.25, 0.001);
});

test('a tall layout is kept under the scene, or under one key for a frame arranged by hand', async () => {
  const { tallKey } = await import('../packages/studio/src/tall.js');
  assert.equal(tallKey({ scene: 'screen-camera' }), 'screen-camera');
  assert.equal(tallKey({ scene: '' }), 'free');
});

test('the copy is wide unless Tall was chosen, and is kept with the setup', async () => {
  const { normaliseStudio } = await import('../packages/studio/src/compositor.js');
  const { SETUP_KEYS } = await import('../packages/studio/src/setup.js');
  assert.equal(normaliseStudio({}).liveCopyShape, 'wide');
  assert.equal(normaliseStudio({ liveCopyShape: 'tall' }).liveCopyShape, 'tall');
  assert.equal(normaliseStudio({ liveCopyShape: 'square' }).liveCopyShape, 'wide');
  assert.ok(SETUP_KEYS.includes('liveCopyShape'));
});
