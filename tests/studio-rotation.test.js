// Auto on Rotate never puts the computer's screen on air unless the person marked it (B239).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { rotationKeys, automaticShot, shotsFrom } from '../apps/desktop/renderer/studio/rotation.js';
import { builtInScenes, emptyStack, addItem, applyScene, updateItem, removeItem, BACK_SOON } from '../packages/studio/src/stack.js';

const items = [
  { id: 'screen-1', kind: 'screen' }, { id: 'window-1', kind: 'window' }, { id: 'camera-1', kind: 'camera' },
  { id: 'camera-2', kind: 'camera' }, { id: 'title-1', kind: 'title' }, { id: 'picture-1', kind: 'picture' },
];
const scene = (key, ...ids) => ({ key, layers: ids.map((id) => ({ id })) });

test('two camera scenes with a band over each rotate between them, never the screen or an empty scene', () => {
  const scenes = [scene('screen', 'screen-1'), scene('a', 'title-1', 'camera-1'), scene('b', 'title-1', 'camera-2'), scene('empty'), { key: 'bare' }];
  assert.deepEqual(rotationKeys(scenes, items), ['a', 'b']);
});

test('a camera beside the screen or a window is the computer on air: left out until marked', () => {
  const scenes = [scene('a', 'camera-1'), scene('demo', 'camera-1', 'screen-1'), scene('app', 'window-1', 'camera-2'), scene('b', 'camera-2')];
  assert.deepEqual(rotationKeys(scenes, items), ['a', 'b']);
  assert.deepEqual(rotationKeys(scenes, items, ['demo', 'b']), ['demo', 'b']);
});

test('with one camera scene the others that show nothing of the computer join it; with none but the screen there is nothing to go to', () => {
  assert.deepEqual(rotationKeys([scene('screen', 'screen-1'), scene('a', 'camera-1'), scene('card', 'picture-1')], items), ['a', 'card']);
  assert.deepEqual(rotationKeys([scene('screen', 'screen-1'), scene('a', 'camera-1')], items), ['a']);
  assert.deepEqual(rotationKeys([scene('screen', 'screen-1'), scene('app', 'window-1')], items), []);
});

test('one scene marked is not a rotation, and a mark on a scene that is gone does not count', () => {
  const scenes = [scene('screen', 'screen-1'), scene('a', 'camera-1'), scene('b', 'camera-2')];
  assert.deepEqual(rotationKeys(scenes, items, ['screen']), ['a', 'b']);
  assert.deepEqual(rotationKeys(scenes, items, ['screen', 'gone']), ['a', 'b']);
});

test('the scenes made for two cameras and a screen, with a band on: the cameras and the wide one', () => {
  let s = emptyStack();
  for (const it of [{ kind: 'screen', ref: 'screen:1', name: 'Screen' }, { kind: 'camera', ref: 'a', name: 'A' }, { kind: 'camera', ref: 'b', name: 'B' }, { kind: 'title', name: 'Band' }]) ({ stack: s } = addItem(s, it));
  const keys = rotationKeys(builtInScenes(s), s.items);
  assert.equal(keys.length, 3);
  assert.ok(keys.includes('wide') && keys.filter((k) => k.startsWith('cam:')).length === 2, keys.join(' '));
});

// B240: a shot is held on air while Arrange is open and after it; the rotation goes on over it.
const twoCameras = () => {
  let s = emptyStack();
  for (const it of [{ kind: 'camera', ref: 'a', name: 'A' }, { kind: 'camera', ref: 'b', name: 'B' }]) ({ stack: s } = addItem(s, it));
  const [a, b] = s.items;
  const layer = (it) => ({ id: it.id, box: it.box, crop: null, shape: it.shape });
  s = { ...s, scenes: [{ key: 'one', name: 'One', layers: [layer(a)] }, { key: 'two', name: 'Two', layers: [layer(b)] }] };
  return applyScene(s, s.scenes[0]);
};
const withBand = (held) => {
  const { stack, id } = addItem(held, { kind: 'title', name: 'Band', text: 'Eid sale' });
  const band = stack.items.find((it) => it.id === (id || it.id) && it.kind === 'title');
  const scenes = stack.scenes.map((sc) => ({ ...sc, layers: [{ id: band.id, box: band.box, crop: null, shape: band.shape }, ...sc.layers] }));
  return { now: { ...stack, scenes }, band };
};
const shown = (s) => s.items.filter((it) => it.on).map((it) => it.kind);

test('a band added in Arrange goes on air with the next automatic shot', () => {
  const held = twoCameras();
  const { now } = withBand(held);
  const air = automaticShot(held, now, now.scenes[1]);
  assert.deepEqual(shown(air), ['title', 'camera']);
  assert.equal(air.scene, 'two');
  assert.deepEqual(shown(automaticShot(air, now, now.scenes[0])), ['title', 'camera']);
});

test('changed words, and a source taken away, go out with the next automatic shot too', () => {
  const { now: held, band } = withBand(twoCameras());
  const said = updateItem(held, band.id, { text: 'Sold out' });
  assert.equal(automaticShot(held, said, said.scenes[1]).items.find((it) => it.id === band.id).text, 'Sold out');
  const gone = removeItem(held, band.id);
  assert.deepEqual(shown(automaticShot(held, gone, gone.scenes[1])), ['camera']);
});

test('while Arrange is open the shots come from what is held, so nothing half done goes out', () => {
  const held = twoCameras();
  const { now } = withBand(held);
  assert.equal(shotsFrom(held, now, true), held);
  assert.equal(shotsFrom(held, now), now);
  assert.equal(shotsFrom(null, now, true), now);
  assert.deepEqual(shown(automaticShot(held, now, held.scenes[1], true)), ['camera']);
});

test('an automatic shot brings the picture and the sound back when Back soon waits in Next', () => {
  const held = twoCameras();
  const air = automaticShot(held, applyScene(held, { key: BACK_SOON, layers: [] }), held.scenes[1]);
  assert.deepEqual([air.video, air.sound, air.scene], ['on', 'on', 'two']);
});
