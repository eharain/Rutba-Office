// The rate a broadcast starts at, from the upload as the last one saw it (S74):
// packages/stream/src/upload.js, the broadcast that begins there, and the
// service that keeps it. No network: the publishers are stand-ins.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { UploadSeen, startShare, SEEN_FOR_MS } from '../packages/stream/src/upload.js';
import { BitrateGovernor } from '../packages/stream/src/adapt.js';
import { Broadcast } from '../packages/stream/src/broadcast.js';
import { createLiveService } from '../apps/desktop/main/live.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fine = (carriedKbps) => ({ dropped: 0, queued: 0, stalls: 0, stalled: false, held: 0, carriedKbps, stoppedMs: 0 });
const full = (carriedKbps) => ({ ...fine(carriedKbps), queued: 0.6, held: 0.9 });
const tick = () => new Promise((r) => setTimeout(r, 5));

test('a line given more than it takes says what the upload carries, all the streams together', () => {
  const u = new UploadSeen();
  u.look([fine(4100)], { now: 0 });
  assert.equal(u.keep(5), undefined, 'a line that keeps up says nothing of what more it could do');
  u.look([full(1200), fine(1300)], { now: 2000 });
  assert.deepEqual(u.keep(9), { kbps: 2500, at: 9 });
  u.look([fine(1400), fine(1400)], { now: 4000 });
  assert.equal(u.keep(9).kbps, 2800, 'more carried later is more that it can do');
  u.look([{ ...full(100), stalled: true, stalls: 1 }], { now: 6000 });
  assert.equal(u.keep(9).kbps, 2800, 'a line that stopped is no measure of it');
});

test('a minute at the full rate with every line keeping up forgets it; a lowered rate does not', () => {
  const u = new UploadSeen();
  u.look([full(2000)], { now: 0 });
  for (let t = 2000; t <= 90000; t += 2000) u.look([fine(1500)], { now: t, lowered: true });
  assert.equal(u.keep(1).kbps, 2000);
  for (let t = 92000; t < 152000; t += 2000) u.look([fine(4000)], { now: t });
  assert.ok(u.keep(1), 'not before the minute is up');
  u.look([fine(4000)], { now: 152000 });
  assert.equal(u.keep(1), null);
});

test('70% of the upload, shared among the streams, with the sound taken off first', () => {
  const seen = { kbps: 3000, at: 1000 };
  const at = { now: 2000 };
  assert.equal(startShare(seen, [4000], at), (2100 - 128) / 4000);
  assert.equal(startShare(seen, [4000, 4000], at), (2100 - 256) / 8000);
  assert.equal(startShare({ kbps: 9000, at: 1000 }, [4000], at), 1, 'room enough: the full rate');
  assert.equal(startShare({ kbps: 100, at: 1000 }, [4000], at), 0);
  for (const none of [null, undefined, {}, { kbps: 'x', at: 1000 }, { kbps: 3000 }]) assert.equal(startShare(none, [4000], at), 1);
  assert.equal(startShare(seen, [], at), 1);
  assert.equal(startShare(seen, [Infinity], at), 1);
  assert.equal(startShare(seen, [4000], { now: 1000 + SEEN_FOR_MS + 1 }), 1, 'yesterday says nothing of today');
  assert.equal(startShare(seen, [4000], { now: 500 }), 1, 'nor does a time still to come');
});

test('a picture that begins lower goes up by itself to the rate asked for', () => {
  const g = new BitrateGovernor({ target: 4000, start: 1972 });
  assert.equal(g.kbps, 1972);
  assert.equal(g.lowered, true);
  let now = 0;
  while (g.kbps < 4000 && now < 300000) { g.tick([fine(g.kbps)], now); now += 2000; }
  assert.equal(g.kbps, 4000);
  assert.ok(now > 60000, 'step by step');
  assert.equal(new BitrateGovernor({ target: 4000, start: 0 }).kbps, 1000, 'never under the lowest');
  assert.equal(new BitrateGovernor({ target: 4000, start: 9000 }).kbps, 4000);
  assert.equal(new BitrateGovernor({ target: 4000 }).kbps, 4000);
});

class Pub extends EventEmitter {
  constructor(o, made) { super(); this.key = o.key; this.state = 'idle'; this.now = fine(1000); made.push(this); }
  async start() { this.state = 'live'; }
  look() { return this.now; }
  sendMetadata() {} sendVideo() { return true; } sendAudio() { return true; }
  close() { if (this.state !== 'closed') { this.state = 'closed'; this.emit('close'); } }
}

test('a broadcast begins both pictures at that part of their rate and says so', () => {
  const b = new Broadcast({ video: { kbps: 6000 }, tall: { kbps: 4000 }, makePublisher: () => null, tickMs: 1e6, startAt: 0.5 });
  assert.deepEqual(b.rates(), { wide: { kbps: 3000, target: 6000 }, tall: { kbps: 2000, target: 4000 } });
  b.close();
});

function service() {
  const settings = new Map();
  const secrets = new Map();
  const made = [];
  const live = createLiveService({
    stores: {
      settings: { get: (k, f) => (settings.has(k) ? settings.get(k) : f), set: (k, v) => settings.set(k, v) },
      secrets: { available: () => true, get: (k) => secrets.get(k) || null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k) },
    },
    send: () => {},
    makePublisher: (o) => new Pub(o, made),
    write: () => {},
  });
  live.saveDestination({ platform: 'custom', name: 'One', url: 'rtmp://live.example.test/app', key: 'key-aaaa' });
  return { live, settings, made, ids: live.destinations().map((d) => d.id) };
}
const VIDEO = { width: 1280, height: 720, fps: 30, kbps: 4000 };
const AUDIO = { kbps: 128, sampleRate: 48000, channels: 2 };

test('the service keeps what a broadcast saw and starts the next one from it; nothing is sent to find out', async (t) => {
  const { live, settings, made, ids } = service();
  t.mock.timers.enable({ apis: ['setInterval', 'Date'], now: 1_000_000 });
  const first = await live.start({ ids, video: VIDEO, audio: AUDIO }, new EventEmitter());
  assert.deepEqual(first.rates, { wide: { kbps: 4000, target: 4000 } }, 'the first starts as asked');
  await new Promise((r) => setImmediate(r));
  assert.equal(made.length, 1);
  made[0].now = full(3000);
  t.mock.timers.tick(2000);
  await live.stop();
  assert.equal(settings.get('live.upload').kbps, 3000);

  const next = await live.start({ ids, video: VIDEO, audio: AUDIO }, new EventEmitter());
  assert.equal(next.rates.wide.kbps, 1972);
  assert.equal(next.rates.wide.target, 4000);
  assert.equal(made.length, 2, 'one line for each stream, and no other');
  await live.stop();
  assert.equal(settings.get('live.upload').kbps, 3000, 'a short one that saw nothing leaves it as it was');
});

test('a window that closes keeps it too, and a trial never does', async (t) => {
  const { live, settings, made, ids } = service();
  t.mock.timers.enable({ apis: ['setInterval'] });
  const win = new EventEmitter();
  await live.start({ ids, video: VIDEO, audio: AUDIO }, win);
  await new Promise((r) => setImmediate(r));
  made[0].now = full(2000);
  t.mock.timers.tick(2000);
  win.emit('closed');
  assert.equal(settings.get('live.upload').kbps, 2000);
  t.mock.timers.reset();
  await live.start({ ids: [], video: VIDEO, audio: AUDIO, trying: true }, new EventEmitter());
  await tick();
  assert.equal(live.status().rates.wide.kbps, 4000, 'a trial is of this computer, not of the line');
  await live.stop();
  assert.equal(settings.get('live.upload').kbps, 2000);
});

test('the encoder begins at the rate the broadcast gave, not at the one asked for', async () => {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/apps/broadcast/live-session.js')],
    bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
    plugins: [{ name: 'stubs', setup(b) {
      b.onResolve({ filter: /\/live\.js$/ }, () => ({ path: 'live', namespace: 'stub' }));
      b.onLoad({ filter: /^live$/, namespace: 'stub' }, () => ({ loader: 'js', contents: `export const AUDIO_KBPS = 128;
        export class LiveEncoder { static async check(v) { return { video: v, audio: { rates: [128, 96] } }; } constructor() { this.set = []; } async start() {} async stop() {} setBitrate(n) { if (n) this.set.push(n); } askKey() {} }
        export class LiveSound { start() {} async stop() {} setBitrate() {} }` }));
    } }],
  });
  const { LiveSession } = await import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
  const shell = { live: { start: async ({ ids }) => ({ started: ids, skipped: [], rates: { wide: { kbps: 1972, target: 4000 } } }), stop: async () => ({}) } };
  const s = new LiveSession({ shell, media: {}, program: { canvas: { width: 1280, height: 720 } }, fps: 30, kbps: 4000, makeTall: () => null });
  await s.open({ ids: ['a'], streams: [{ id: 'a', shape: 'wide', hasKey: true }] });
  assert.deepEqual(s.encoders.get('wide').set, [1972]);
  await s.end();
});
