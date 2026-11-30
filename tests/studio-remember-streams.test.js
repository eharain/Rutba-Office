/**
 * Live Broadcast remembers the streams (S18 point 7; owner, D-2026-12-01-01:
 * "keep it like excel, and remember the streams"). A new session, clean or
 * just made, turns on the streams the last session had on, so they stand
 * ready for Go live. It never goes live by itself: the streams are only
 * turned on. One that is no longer in My streams, or has lost its key, is
 * left off, and nothing is said. A saved setup keeps its own streams.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { rememberedStreams, LAST_LIVE_ON, normaliseSetup, cleanSetup } from '../packages/studio/src/setup.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

const stream = (id, hasKey = true) => ({ id, platform: 'custom', name: id, url: 'rtmp://example.org/live', on: false, shape: 'wide', hasKey });

test('the streams the last session had on, while each is still there with its key', () => {
  const mine = [stream('yt'), stream('fb'), stream('twitch', false)];
  assert.deepEqual(rememberedStreams(['yt', 'fb'], mine), ['yt', 'fb']);
  assert.deepEqual(rememberedStreams(['fb', 'yt'], mine), ['fb', 'yt'], 'in the order they were');
  assert.deepEqual(rememberedStreams(['yt', 'gone', 'twitch'], mine), ['yt'], 'one gone or without its key is left off');
  assert.deepEqual(rememberedStreams(['yt', 'yt'], mine), ['yt']);
  assert.deepEqual(rememberedStreams([], mine), []);
  for (const nothing of [null, undefined, 'yt', {}]) assert.deepEqual(rememberedStreams(nothing, mine), [], String(nothing));
  assert.deepEqual(rememberedStreams(['yt'], null), [], 'My streams not read: nothing turned on');
  assert.deepEqual(rememberedStreams(['yt'], [null, { id: 'yt' }]), [], 'a stream with no word of a key stays off');
});

test('a new session starts with no streams on until the last ones are found, and a saved setup keeps its own', () => {
  assert.deepEqual(cleanSetup({ app: 'broadcast' }).liveOn, []);
  assert.deepEqual(normaliseSetup({ liveOn: ['yt'] }).liveOn, ['yt']);
  assert.equal(LAST_LIVE_ON, 'lastLiveOn');
});

test('the window keeps the last choice and turns it on in a new session, never going live', () => {
  const win = read('apps/desktop/renderer/studio/window.js');
  const change = win.slice(win.indexOf('const changeLiveOn'), win.indexOf('const changeLiveOn') + 400);
  assert.match(change, /rememberLiveOn\(ids\);/, 'each change of the streams on is kept as the last');
  assert.match(win, /globalRef\.current = \{ \.\.\.globalRef\.current, \[LAST_LIVE_ON\]: \[\.\.\.ids\] \};\s*store\.setGlobal\(globalRef\.current\);/);
  const apply = win.slice(win.indexOf('const applySetup = '), win.indexOf("// What there is to show: the screens"));
  assert.match(apply, /fresh = Boolean\(doc\?\.clean\)/, 'a clean session is a new one');
  assert.match(apply, /if \(isLive && fresh && !r\.setup\.liveOn\.length\)/);
  assert.match(apply, /shell\.live\?\.destinations\?\.\(\)/, 'My streams is read first');
  assert.match(apply, /if \(applied\.current !== turn \|\| !now \|\| now\.liveOn\.length\) return;/, 'only in the session still open, and not over a choice made meanwhile');
  assert.match(apply, /const ids = rememberedStreams\(last, streams\);/);
  assert.match(apply, /\.catch\(\(\) => \{\}\)/, 'a failure says nothing');
  assert.match(apply, /else if \(isLive && !fresh\) \{\s*rememberLiveOn\(r\.setup\.liveOn\);/, 'a saved setup opened is the last session then');
  assert.doesNotMatch(apply, /goLive|live\.start|\.open\(/, 'nothing goes live from here');
  assert.match(win, /applySetup\(doc, \{ first: true, fresh: true \}\);/, 'a setup just made is a new session too');
});
