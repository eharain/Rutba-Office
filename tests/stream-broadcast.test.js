// A broadcast with streams joining and leaving (packages/stream/src/broadcast.js),
// the bar's rules (bar.js) and the platform list. The publishers are stand-ins
// that record what they were sent: no network.

import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { Broadcast } from '../packages/stream/src/broadcast.js';
import { PLATFORMS, parseRtmpUrl } from '../packages/stream/src/endpoints.js';
import { barModel, pressOf, groupStops, onAirNow, pressedSince, toggleStream, toggleGroup, reconcileOn, shapesOn, uploadMbps, onChanges } from '../packages/stream/src/bar.js';
import { isKeyBody } from '../packages/stream/src/flv.js';

class FakePublisher extends EventEmitter {
  constructor(o, log) {
    super();
    this.o = o;
    this.log = log;
    this.state = 'idle';
    this.sent = 0;
    this.dropped = 0;
    this.looks = {}; // how the line did, as LineQueue.look() says it
    this.items = [];
    log.push(this);
  }
  async start() {
    if (this.o.key === 'refuse') throw new Error('The server refused the stream: bad key');
    if (this.o.key === 'hang') await new Promise(() => {});
    this.state = 'live';
  }
  look() { return { dropped: 0, queued: 0, stalls: 0, stalled: false, held: 0, carriedKbps: 0, stoppedMs: 0, ...this.looks }; }
  sendMetadata(b) { this.items.push(['meta', b]); }
  sendVideo(b, ts, { config = false } = {}) { this.items.push([config ? 'vconfig' : isKeyBody(b) ? 'key' : 'inter', ts]); return true; }
  sendAudio(b, ts) { this.items.push(['audio', ts]); return true; }
  close() { if (this.state === 'closed') return; this.state = 'closed'; this.emit('close'); }
  drop() { this.state = 'closed'; this.emit('error', new Error('line gone')); this.emit('close'); }
}

const tick = () => new Promise((r) => setTimeout(r, 5));
const data = (n = 4) => new Uint8Array(n).fill(1);

function open(extra = {}) {
  const pubs = [];
  const seen = [];
  const b = new Broadcast({
    video: { width: 1920, height: 1080, fps: 30, kbps: 6000 },
    tall: { width: 1080, height: 1920, fps: 30, kbps: 6000 },
    audio: { kbps: 128 },
    makePublisher: (o) => new FakePublisher(o, pubs),
    onChange: (s) => seen.push(s),
    backoffMs: [5, 5, 5],
    tickMs: 100000,
    ...extra,
  });
  return { b, pubs, seen, stream: (id, shape = 'wide', key = `k-${id}`, more = {}) => b.add({ id, name: id, url: 'rtmp://x/a', key, shape, ...more }) };
}

test('a broadcast opens with nothing going, and stays open', () => {
  const { b } = open();
  assert.equal(b.status().live, true);
  assert.deepEqual(b.status().destinations, []);
  b.close();
  assert.equal(b.status().live, false);
});

test('a stream joining late is given the metadata and the configurations first, and the encoder is asked for a key frame', async () => {
  const { b, pubs, seen, stream } = open();
  stream('a');
  await tick();
  b.send({ kind: 'video', timestamp: 100, data: data(), config: true });
  b.send({ kind: 'audio', timestamp: 100, data: data(), config: true });
  b.send({ kind: 'video', timestamp: 133, data: data(), key: true });
  seen.length = 0;
  stream('b');
  await tick();
  const late = pubs[1];
  assert.deepEqual(late.items.map((x) => x[0]), ['meta', 'vconfig', 'audio']);
  assert.equal(late.items[1][1], 133, 'the configurations at the broadcast\'s current time');
  assert.ok(seen.some((s) => s.keyFor?.includes('wide')), 'the window is told to make a key frame');
  assert.equal(seen.filter((s) => s.keyFor).length, 1, 'once');
  b.close();
});

test('stopping one stream leaves the others going and is not retried', async () => {
  const { b, pubs, stream } = open();
  stream('a');
  stream('b');
  await tick();
  assert.equal(b.remove('a'), true);
  assert.equal(pubs[0].state, 'closed');
  await tick();
  assert.equal(pubs.length, 2, 'nothing tried again');
  b.send({ kind: 'video', timestamp: 200, data: data(), key: true });
  assert.deepEqual(pubs[1].items.at(-1), ['key', 200], 'the other carries on');
  assert.equal(pubs[0].items.filter((x) => x[0] === 'key').length, 0);
  assert.equal(b.running, true);
  b.close();
});

test('every stream off is still a broadcast, and one turned back on goes out again', async () => {
  const { b, pubs, stream } = open();
  stream('a');
  await tick();
  b.send({ kind: 'video', timestamp: 10, data: data(), config: true });
  b.remove('a');
  assert.deepEqual(b.status().destinations, []);
  assert.equal(b.status().live, true);
  stream('a');
  await tick();
  assert.equal(pubs.length, 2, 'a new connection');
  assert.deepEqual(pubs[1].items.map((x) => x[0]), ['meta', 'vconfig']);
  assert.equal(b.status().destinations[0].state, 'live');
  b.close();
});

test('wide and tall go out apart: each stream is sent only its own shape, and the sound to both', async () => {
  const { b, pubs, stream } = open();
  stream('w', 'wide');
  stream('t', 'tall');
  await tick();
  b.send({ kind: 'video', shape: 'wide', timestamp: 1, data: data(), key: true });
  b.send({ kind: 'video', shape: 'tall', timestamp: 2, data: data(), key: true });
  b.send({ kind: 'audio', timestamp: 3, data: data() });
  assert.deepEqual(pubs[0].items.filter((x) => x[0] !== 'meta'), [['key', 1], ['audio', 3]]);
  assert.deepEqual(pubs[1].items.filter((x) => x[0] !== 'meta'), [['key', 2], ['audio', 3]]);
  b.close();
});

test('each shape has its own metadata and its own bitrate: a slow tall stream leaves wide alone', async () => {
  const { b, pubs, stream } = open();
  stream('w', 'wide');
  stream('t', 'tall');
  await tick();
  const meta = (p) => JSON.stringify([...p.items.find((x) => x[0] === 'meta')[1]]);
  assert.notEqual(meta(pubs[0]), meta(pubs[1]));
  pubs[1].looks = { dropped: 5, queued: 1, stalls: 1, stalled: true };
  b.tick();
  assert.deepEqual(b.rates(), { wide: { kbps: 6000, target: 6000 }, tall: { kbps: 4500, target: 6000 } });
  b.close();
});

test('the note of a line that cannot keep up says the rate it was brought down to, and what that went by (B237)', async () => {
  const notes = [];
  const { b, pubs, stream } = open({ onNote: (what, more) => notes.push([what, more]) });
  stream('w', 'wide');
  await tick();
  b.send({ kind: 'video', timestamp: 33, data: data(), key: true });
  notes.length = 0;
  pubs[0].dropped = 9; // all of them since it began
  pubs[0].looks = { dropped: 2, queued: 0.5, held: 0.914, carriedKbps: 2600 };
  b.tick();
  assert.equal(notes.length, 1);
  const [what, more] = notes[0];
  assert.equal(what, 'cannot keep up');
  assert.equal(b.rates().wide.kbps, 2082); // 2,600 less a margin, less the sound
  assert.deepEqual([more.kbps, more.carriedKbps, more.waitedMs, more.held, more.dropped, more.lookDropped], [2082, 2600, 1000, 0.91, 9, 2]);
  b.close();
});

test('sound alone is not called a line that cannot keep up; a line that stops still is (B237)', async (tc) => {
  tc.mock.timers.enable({ apis: ['Date'], now: 1_000_000 });
  const notes = [];
  const { b, pubs, stream } = open({ onNote: (what) => notes.push(what) });
  stream('w', 'wide');
  await tick();
  b.send({ kind: 'video', timestamp: 33, data: data(), key: true });
  b.tick();
  tc.mock.timers.tick(7000); // no picture in all that time
  notes.length = 0;
  pubs[0].looks = { queued: 0.4, held: 0.1, carriedKbps: 90 };
  for (let i = 0; i < 3; i++) b.tick();
  assert.deepEqual(notes, ['no pictures given']);
  assert.equal(b.status().destinations[0].line, '');
  pubs[0].looks = { queued: 0.9, stalls: 1, stalled: true, held: 1, stoppedMs: 2000 };
  b.tick();
  assert.deepEqual(notes, ['no pictures given', 'line stopped']);
  b.close();
});

test('a very poor line gets fewer pictures and then a lower sound, both said and noted, and both come back (S73, S82)', async (tc) => {
  tc.mock.timers.enable({ apis: ['Date'], now: 1000000 });
  const notes = [];
  const { b, pubs, stream } = open({ audio: { kbps: 128, rates: [128, 96] }, onNote: (what, more) => notes.push([what, more]) });
  stream('a');
  stream('t', 'tall');
  await tick();
  const [a, t] = pubs;
  const look = (n) => { for (let i = 0; i < n; i++) { tc.mock.timers.tick(2000); b.tick(); } };
  a.looks = { dropped: 3, queued: 0.9, held: 0.9, carriedKbps: 400 };
  a.droppedSound = 7;
  look(12);
  const s = b.status();
  assert.deepEqual(s.rates, { wide: { kbps: 750, target: 6000, every: 2 }, tall: { kbps: 6000, target: 6000 } });
  assert.deepEqual(s.sound, { kbps: 96, target: 128 });
  assert.equal(s.destinations[0].droppedSound, 7);
  assert.equal(s.destinations[1].droppedSound, 0);
  a.drop();
  await new Promise((r) => setTimeout(r, 30));
  assert.equal(b.status().destinations[0].droppedSound, 7, 'kept when the line is joined again');
  pubs.at(-1).looks = {};
  t.looks = {};
  look(200);
  assert.deepEqual(b.status().rates.wide, { kbps: 6000, target: 6000 });
  assert.deepEqual(b.status().sound, { kbps: 128, target: 128 });
  const said = notes.filter(([what]) => /fewer|again|sound/.test(what) && !/keeping/.test(what)).map(([what, more]) => [what, more.shape || more.kbps]);
  assert.deepEqual(said, [['fewer pictures', 'wide'], ['sound lowered', 96], ['sound raised', 128], ['all pictures again', 'wide']]);
  b.close();
});

test('with no rates given the sound is never touched', async () => {
  const { b, pubs, stream } = open();
  stream('a');
  await tick();
  pubs[0].looks = { dropped: 3, queued: 0.9, held: 0.9, carriedKbps: 400 };
  for (let i = 0; i < 20; i++) b.tick();
  assert.deepEqual(b.status().sound, { kbps: 128, target: 128 });
  b.close();
});

test('a platform\'s ceiling holds its shape down while it is on, and lifts when it leaves', async () => {
  const { b, stream } = open({ video: { width: 1920, height: 1080, fps: 60, kbps: 9000 } });
  stream('y', 'wide');
  stream('k', 'wide', 'k-k', { maxKbps: 8000 });
  await tick();
  assert.deepEqual(b.rates().wide, { kbps: 8000, target: 8000 });
  b.remove('k');
  assert.equal(b.rates().wide.target, 9000);
  b.close();
});

test('a refused key is said once and not tried again; a dropped line is tried again', async () => {
  const { b, pubs, stream } = open();
  stream('r', 'wide', 'refuse');
  await tick();
  await tick();
  const d = b.status().destinations[0];
  assert.equal(d.state, 'error');
  assert.equal(d.refused, true);
  assert.equal(pubs.length, 1);
  stream('l');
  await tick();
  pubs[1].drop();
  assert.equal(b.status().destinations.find((x) => x.id === 'l').state, 'reconnecting');
  await new Promise((r) => setTimeout(r, 30));
  assert.equal(pubs.length, 3, 'a new connection');
  assert.equal(b.status().destinations.find((x) => x.id === 'l').state, 'live');
  b.close();
});

test('after a reconnect the pictures dropped, the sound dropped and the bytes sent count the whole broadcast (B249)', async () => {
  const notes = [];
  const { b, pubs, stream } = open({ onNote: (what, more) => notes.push([what, more]) });
  const said = () => { const { bytes, dropped, droppedSound } = b.status().destinations[0]; return { bytes, dropped, droppedSound }; };
  const written = (what) => { const { bytes, dropped, droppedSound } = notes.filter((n) => n[0] === what).at(-1)[1]; return { bytes, dropped, droppedSound }; };
  stream('a');
  await tick();
  Object.assign(pubs[0], { sent: 1000, dropped: 7, droppedSound: 2 });
  assert.deepEqual(said(), { bytes: 1000, dropped: 7, droppedSound: 2 });
  pubs[0].drop();
  assert.deepEqual(written('dropped'), { bytes: 1000, dropped: 7, droppedSound: 2 });
  assert.deepEqual(said(), { bytes: 1000, dropped: 7, droppedSound: 2 }, 'while it waits to try again');
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(b.status().destinations[0].state, 'live');
  assert.deepEqual(written('live'), { bytes: 1000, dropped: 7, droppedSound: 2 }, 'the new connection starts from what went before');
  Object.assign(pubs[1], { sent: 500, dropped: 3, droppedSound: 1 });
  assert.deepEqual(said(), { bytes: 1500, dropped: 10, droppedSound: 3 }, 'both connections together');
  pubs[1].drop();
  assert.deepEqual(said(), { bytes: 1500, dropped: 10, droppedSound: 3 }, 'and none counted twice');
  await new Promise((r) => setTimeout(r, 40));
  pubs[2].sent = 20;
  b.close();
  assert.deepEqual(said(), { bytes: 1520, dropped: 10, droppedSound: 3 }, 'the end says the whole of it');
});

test('a refused stream can be started afresh, as after a new key', async () => {
  const { b, pubs, stream } = open();
  stream('r', 'wide', 'refuse');
  await tick();
  stream('r', 'wide', 'better');
  await tick();
  assert.equal(pubs.at(-1).o.key, 'better');
  assert.equal(b.status().destinations[0].state, 'live');
  b.close();
});

test('adding a stream already going does not open a second connection', async () => {
  const { b, pubs, stream } = open();
  stream('a');
  stream('a');
  await tick();
  assert.equal(pubs.length, 1);
  b.close();
});

test('a tall stream on a broadcast with no tall picture is sent the wide one', async () => {
  const { b, pubs, stream } = open({ tall: null });
  stream('t', 'tall');
  await tick();
  b.send({ kind: 'video', timestamp: 1, data: data(), key: true });
  assert.deepEqual(pubs[0].items.at(-1), ['key', 1]);
  b.close();
});

test('the end closes everything and refuses more', async () => {
  const { b, pubs, stream } = open();
  stream('a');
  await tick();
  b.close();
  assert.equal(pubs[0].state, 'closed');
  assert.throws(() => stream('b'));
  assert.deepEqual(b.send({ kind: 'audio', timestamp: 1, data: data() }), { live: 0 });
});

/* ── the bar ─────────────────────────────────────────────────────────── */

const streams = [
  { id: 'yt', shape: 'wide', hasKey: true },
  { id: 'fb', shape: 'wide', hasKey: true },
  { id: 'tw', shape: 'wide', hasKey: false },
  { id: 'tk', shape: 'tall', hasKey: true },
];

test('an icon turns its stream on and off; one with no key cannot be turned on', () => {
  assert.deepEqual(toggleStream([], streams, 'yt'), ['yt']);
  assert.deepEqual(toggleStream(['yt'], streams, 'yt'), []);
  assert.deepEqual(toggleStream([], streams, 'tw'), []);
});

test('a removed stream drops out of the choices', () => {
  assert.deepEqual(reconcileOn(['yt', 'gone', 'tw'], streams), ['yt']);
});

test('Wide or Tall turns its whole group off, and again brings back the ones that were on', () => {
  const first = toggleGroup(['yt', 'tk'], streams, 'wide');
  assert.deepEqual(first.on, ['tk']);
  assert.deepEqual(first.memory.wide, ['yt']);
  const back = toggleGroup(first.on, streams, 'wide', first.memory);
  assert.deepEqual(back.on, ['yt', 'tk']);
  assert.deepEqual(back.memory.wide, []);
  assert.deepEqual(toggleGroup([], streams, 'tall').on, [], 'nothing to bring back');
  assert.deepEqual(toggleGroup(first.on, streams, 'tall', first.memory).on, [], 'the other group has its own');
});

test('while a broadcast is open, a press changes the stream or the group pressed and no other, whatever the list of streams says', () => {
  const open = { open: true };
  const short = streams.filter((d) => d.id !== 'yt');
  const keyless = streams.map((d) => (d.id === 'yt' ? { ...d, hasKey: false } : d));
  for (const list of [short, keyless]) {
    assert.deepEqual(toggleStream(['yt'], list, 'tk', open).sort(), ['tk', 'yt'], 'one turned on: the other stays');
    assert.deepEqual(toggleStream(['yt', 'tk'], list, 'tk', open), ['yt'], 'one turned off: the other stays');
    assert.deepEqual(toggleGroup(['yt', 'tk'], list, 'tall', {}, open).on, ['yt'], 'a group turned off');
    assert.deepEqual(toggleGroup(['yt'], list, 'tall', { tall: ['tk'] }, open).on.sort(), ['tk', 'yt'], 'and on again');
    assert.deepEqual(pressedSince(['yt'], ['yt'], ['yt', 'tk'], list).sort(), ['tk', 'yt'], 'pressed while the broadcast started');
  }
  assert.deepEqual(toggleStream(['yt', 'tk'], short, 'yt', open), ['tk'], 'the stream pressed can still be turned off');
  assert.deepEqual(toggleStream(['yt'], streams, 'tw', open), ['yt'], 'and one with no key is not turned on');
  assert.deepEqual(pressedSince(['yt', 'tk'], ['yt', 'tk'], ['tk'], streams), ['tk'], 'turned off while it started');
  assert.deepEqual(pressedSince(['yt'], ['yt'], [], streams), []);
  // Off air the choices are tidied as before.
  assert.deepEqual(toggleStream(['yt'], short, 'tk'), ['tk']);
});

test('during a broadcast a press asks before it turns a stream or a group off; turning on, and any press off air, is at once', () => {
  const live = { streams, on: ['yt', 'tk'], open: true };
  assert.equal(pressOf('yt', live), 'ask');
  assert.equal(pressOf('fb', live), 'switch', 'turning one on asks nothing');
  assert.equal(pressOf('tw', live), 'key', 'no key: the key is asked for');
  assert.equal(pressOf('yt', { ...live, open: false }), 'switch', 'off air as before');
  assert.deepEqual(groupStops('wide', live), ['yt'], 'the ones it would stop');
  assert.deepEqual(groupStops('wide', { ...live, on: ['tk'] }), [], 'a group that is off is turned on');
  assert.deepEqual(groupStops('wide', { ...live, open: false }), []);
});

test('on air is from the first stream that is really live until the last one ends (B153)', () => {
  const at = (...states) => ({ open: true, status: states.map((state, i) => ({ id: String(i), state })) });
  assert.equal(onAirNow(false, at()), false, 'open with nothing going');
  assert.equal(onAirNow(false, at('connecting', 'waiting')), false, 'connecting is not on air');
  assert.equal(onAirNow(false, at('reconnecting')), false, 'never got there');
  assert.equal(onAirNow(false, at('connecting', 'live')), true);
  assert.equal(onAirNow(true, at('reconnecting')), true, 'dropped and tried again has not ended');
  assert.equal(onAirNow(true, at('error', 'ended')), false, 'the last one ended');
  assert.equal(onAirNow(true, at()), false, 'all turned off');
  assert.equal(onAirNow(true, { ...at('live'), open: false }), false, 'the broadcast is over');
});

test('the bar says what each stream is doing, and only for streams on the broadcast', () => {
  const m = barModel({
    streams, on: ['yt', 'fb', 'tk'], open: true,
    status: [{ id: 'yt', state: 'live' }, { id: 'fb', state: 'reconnecting' }, { id: 'tk', state: 'error', detail: 'no' }],
  });
  assert.deepEqual(m.tiles.map((x) => x.state), ['live', 'retrying', 'nokey', 'refused']);
  assert.equal(m.air, 'live');
  assert.equal(m.liveCount, 1);
  assert.equal(m.wide.on, true);
  assert.equal(m.tall.tiles.length, 1);
});

test('Go live needs something on; all off during a broadcast is offline, not ended', () => {
  assert.equal(barModel({ streams, on: [] }).canGo, false);
  assert.equal(barModel({ streams, on: [] }).air, 'ready');
  assert.equal(barModel({ streams, on: ['tw'] }).canGo, false, 'a stream with no key is not on');
  assert.equal(barModel({ streams, on: ['yt'] }).canGo, true);
  assert.equal(barModel({ streams, on: [], open: true }).air, 'offline');
  assert.equal(barModel({ streams, on: ['yt'], open: true, status: [{ id: 'yt', state: 'connecting' }] }).air, 'connecting');
  assert.equal(barModel({ streams, on: ['yt'], open: true, status: [{ id: 'yt', state: 'error' }] }).air, 'offline', 'refused and nothing else trying');
});

test('only the shapes with a stream on run an encoder; the upload counts both', () => {
  assert.deepEqual(shapesOn(streams, ['yt']), ['wide']);
  assert.deepEqual(shapesOn(streams, ['yt', 'tk']), ['wide', 'tall']);
  assert.deepEqual(shapesOn(streams, ['tk']), ['tall']);
  assert.deepEqual(shapesOn(streams, ['tw']), []);
  const m = barModel({ streams, on: ['yt', 'tk'] });
  assert.equal(uploadMbps(m.tiles, { wide: 6000, tall: 4000 }).toFixed(1), '11.8');
});

test('what changes when the choices change', () => {
  assert.deepEqual(onChanges(['a', 'b'], ['b', 'c']), { start: ['c'], stop: ['a'] });
});

/* ── the platforms ───────────────────────────────────────────────────── */

test('the platform list: named, marked, and only the three known addresses filled in', () => {
  assert.deepEqual(Object.keys(PLATFORMS), ['youtube', 'facebook', 'twitch', 'tiktok', 'instagram', 'linkedin', 'x', 'kick', 'rumble', 'custom']);
  for (const [id, p] of Object.entries(PLATFORMS)) {
    assert.ok(p.name && p.keyHelp && p.mark && /^#[0-9a-f]{6}$/.test(p.colour), id);
    if (p.url) assert.ok(parseRtmpUrl(p.url)?.secure, `${id} is encrypted`);
  }
  assert.deepEqual(Object.entries(PLATFORMS).filter(([, p]) => p.url).map(([id]) => id), ['youtube', 'facebook', 'twitch']);
  assert.deepEqual(Object.entries(PLATFORMS).filter(([, p]) => p.tall).map(([id]) => id), ['tiktok', 'instagram']);
  assert.equal(PLATFORMS.kick.maxKbps, 8000);
});

test('a line in trouble is written down by the second, with what was let go meanwhile, and a good line not at all (S82)', async () => {
  const notes = [];
  const { b, pubs, stream } = open({ onNote: (what, more) => { if (what === 'line by the second') notes.push(more); } });
  stream('a');
  await tick();
  const [a] = pubs;
  const look = (more) => { b.send({ kind: 'video', timestamp: 33, data: data(), key: true }); a.looks = more; b.tick(); };
  look({ each: [6100, 6000] });
  assert.deepEqual(notes, []);
  a.dropped = 4;
  a.droppedSound = 2;
  look({ dropped: 4, queued: 0.9, held: 0.9, carriedKbps: 400, each: [500, 300] });
  for (let i = 0; i < 4; i += 1) look({ each: [6000, 6200] });
  assert.deepEqual(notes, [{ id: 'a', carriedKbps: [500, 300, 6000, 6200, 6000, 6200, 6000, 6200, 6000, 6200], dropped: 4, droppedSound: 2 }]);
  a.dropped = 9;
  for (let i = 0; i < 20; i += 1) look({ dropped: 4, queued: 0.9, held: 0.9, carriedKbps: 400, each: [500, 300] });
  assert.equal(notes.length, 2, 'long trouble is written down as it goes');
  assert.equal(notes[1].carriedKbps.length, 30);
  assert.deepEqual([notes[1].dropped, notes[1].droppedSound], [5, 0], 'only what went since the last note');
  b.remove('a');
  assert.equal(notes.at(-1).carriedKbps.length, 10, 'and the rest of it as the stream leaves');
  b.close();
});
