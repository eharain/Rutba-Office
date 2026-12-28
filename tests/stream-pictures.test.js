// The pictures made beside those asked for (B273), and the sounds turned on or
// off (B274): what the live log and the end card say.
import test from 'node:test';
import assert from 'node:assert/strict';
import { PictureCount } from '../packages/stream/src/pictures.js';
import { soundTurns } from '../packages/stream/src/sound-turns.js';

test('pictures never drawn count against those asked for, though none was dropped', () => {
  const p = new PictureCount();
  for (let s = 0; s <= 60; s++) p.look('wide', { frames: s * 17, fps: 30, now: s * 1000 });
  assert.deepEqual(p.of('wide'), { made: 17, asked: 30, seconds: 60 });
});

test('fewer pictures on purpose is not a computer that is slow, and a start alone says nothing', () => {
  const p = new PictureCount();
  p.look('wide', { frames: 0, fps: 30, now: 0 });
  p.look('wide', { frames: 60, fps: 30, now: 2000 });
  assert.equal(p.of('wide'), null, 'two seconds are too few');
  p.look('wide', { frames: 120, fps: 30, every: 2, now: 4000 });
  p.look('wide', { frames: 210, fps: 30, every: 2, now: 10000 });
  assert.deepEqual(p.of('wide'), { made: 21, asked: 21, seconds: 10 });
});

test('time with no stream on is left out, an encoder that starts again counts from there, and the worse picture is named', () => {
  const p = new PictureCount();
  p.look('wide', { frames: 0, fps: 30, now: 0 });
  p.look('wide', { frames: 300, fps: 30, now: 10000 });
  p.rest('wide');
  p.look('wide', { frames: 300, fps: 30, now: 60000 });
  p.look('wide', { frames: 5, fps: 30, now: 61000 });
  p.look('wide', { frames: 305, fps: 30, now: 71000 });
  assert.deepEqual(p.of('wide'), { made: 30, asked: 30, seconds: 20 });
  p.look('tall', { frames: 0, fps: 30, now: 0 });
  p.look('tall', { frames: 100, fps: 30, now: 10000 });
  assert.deepEqual(p.worst(), { shape: 'tall', made: 10, asked: 30, seconds: 10 });
  p.again('tall');
  assert.equal(p.of('tall'), null);
  assert.equal(new PictureCount().worst(), null);
});

test('every sound is said at the start, then only the one that was turned, with what it was', () => {
  const was = new Map();
  const mic = (state) => ({ kind: 'mic', state });
  const pc = { kind: 'system', state: 'off' };
  assert.deepEqual(soundTurns(was, { mode: 'on', sounds: [mic('on'), pc] }), [
    { of: 'all', state: 'on' }, { of: 'microphone', n: 1, state: 'on' }, { of: 'computer', n: 1, state: 'off' },
  ]);
  assert.deepEqual(soundTurns(was, { mode: 'on', sounds: [mic('on'), pc] }), []);
  assert.deepEqual(soundTurns(was, { mode: 'on', sounds: [mic('off'), pc] }), [{ of: 'microphone', n: 1, state: 'off', was: 'on' }]);
  assert.deepEqual(soundTurns(was, { mode: 'music', sounds: [mic('off'), pc] }), [{ of: 'all', state: 'music', was: 'on' }]);
});

test('a sound still opening is said once it has opened or failed, and one taken away is said', () => {
  const was = new Map();
  const look = (...sounds) => soundTurns(was, { mode: 'on', sounds }).filter((x) => x.of !== 'all');
  assert.deepEqual(look({ kind: 'mic', state: 'opening' }), []);
  assert.deepEqual(look({ kind: 'mic', state: 'error' }), [{ of: 'microphone', n: 1, state: 'error' }]);
  assert.deepEqual(look(), [{ of: 'microphone', n: 1, state: 'removed', was: 'error' }]);
  assert.deepEqual(look(), []);
});
