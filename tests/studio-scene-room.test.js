// The picture keeps half the width of the window in the Recorder and Live
// Broadcast, and the scenes under it give way first (B151): their pictures
// go, then their names share the row over them.

import test from 'node:test';
import assert from 'node:assert/strict';
import { sceneRoom, leastPicture, SCENES_FULL, SCENES_BAR, SCENES_NAMES, SCENES_ROW, SCENES_HEAD } from '../apps/desktop/renderer/studio/scene-room.js';

const HEAD = SCENES_HEAD + 8;

test('half the width of the window, at 16 by 9, is the least the picture may be', () => {
  assert.equal(leastPicture(1056), 297);
  assert.equal(leastPicture(1366), 384.1875);
});

test('the scenes keep their pictures while there is room, then their names, then one row with the choices', () => {
  const at = (room) => sceneRoom({ windowWidth: 1056, height: 297 + 40 + room, others: 40, head: true });
  assert.deepEqual(at(HEAD + SCENES_FULL), { level: 'full', tight: false });
  assert.deepEqual(at(HEAD + SCENES_FULL - 1), { level: 'names', tight: false });
  assert.deepEqual(at(HEAD + SCENES_NAMES), { level: 'names', tight: false });
  assert.deepEqual(at(HEAD + SCENES_NAMES - 1), { level: 'row', tight: false });
  assert.deepEqual(at(SCENES_ROW), { level: 'row', tight: false });
  assert.deepEqual(at(SCENES_ROW - 1), { level: 'row', tight: true }, 'with no room even for that the panel scrolls, and the picture keeps its size');
});

test('what is beside the scenes has a line of its own only while there is room for it', () => {
  const at = (room) => sceneRoom({ windowWidth: 1056, height: 297 + room, beside: 42 });
  assert.deepEqual(at(SCENES_FULL + 42), { level: 'full', tight: false });
  assert.deepEqual(at(SCENES_NAMES + 42), { level: 'names', tight: false });
  assert.deepEqual(at(SCENES_NAMES + 41), { level: 'row', tight: false });
  assert.deepEqual(at(SCENES_ROW - 1), { level: 'row', tight: true });
});

test('more scenes than fit side by side need room for their scroll bar too', () => {
  const at = (room, scrolls) => sceneRoom({ windowWidth: 1056, height: 297 + room, scrolls }).level;
  assert.deepEqual([at(SCENES_FULL, false), at(SCENES_FULL, true), at(SCENES_FULL + SCENES_BAR, true)], ['full', 'names', 'full']);
});

test('a wider window of the same height leaves the scenes less room', () => {
  const at = (windowWidth) => sceneRoom({ windowWidth, height: 520, others: 30, head: true }).level;
  assert.deepEqual([at(1040), at(1366), at(1500)], ['full', 'names', 'row']);
});
