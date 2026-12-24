// Auto on Rotate never puts the computer's screen on air unless the person marked it (B239).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { rotationKeys } from '../apps/desktop/renderer/studio/rotation.js';
import { builtInScenes, emptyStack, addItem } from '../packages/studio/src/stack.js';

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
