// Until the person says they have seen it live, the window says a stream is
// being sent and to look at the platform (S81). A stream key says that the
// service takes the pictures, not that viewers see them.
import test from 'node:test';
import assert from 'node:assert/strict';
import { notSeenLive } from '../packages/stream/src/sending.js';

const tile = (id, state, on = true) => ({ id, state, on });

test('a stream going out is said until it is answered for, however long that takes, and not while it connects', () => {
  const answered = new Set();
  const look = (...tiles) => notSeenLive(answered, { tiles, open: true });
  assert.deepEqual(look(tile('yt', 'on')), []);
  for (let i = 0; i < 1000; i++) assert.deepEqual(look(tile('yt', 'live')), ['yt']);
  answered.add('yt');
  assert.deepEqual(look(tile('yt', 'live')), []);
});

test('a line that drops and comes back asks again only if nobody had answered, and nothing is said while it is down', () => {
  const answered = new Set();
  const look = (state) => notSeenLive(answered, { tiles: [tile('yt', state)], open: true });
  assert.deepEqual(look('live'), ['yt']);
  assert.deepEqual(look('retrying'), []);
  assert.deepEqual(look('live'), ['yt']);
  answered.add('yt');
  look('retrying');
  assert.deepEqual(look('live'), []);
});

test('each stream is answered for by itself, and one turned off and on again, or the next broadcast, is asked about anew', () => {
  const answered = new Set();
  const look = (tiles, open = true) => notSeenLive(answered, { tiles, open });
  look([tile('yt', 'live'), tile('fb', 'off', false)]);
  answered.add('yt');
  assert.deepEqual(look([tile('yt', 'live'), tile('fb', 'live')]), ['fb']);
  look([tile('yt', 'off', false), tile('fb', 'live')]);
  assert.deepEqual(look([tile('yt', 'live'), tile('fb', 'live')]), ['yt', 'fb']);
  answered.add('yt').add('fb');
  assert.deepEqual(look([tile('yt', 'on')], false), [], 'a trial or no broadcast');
  assert.deepEqual(look([tile('yt', 'live')]), ['yt']);
});
