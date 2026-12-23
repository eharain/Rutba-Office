// Try it first (S47): the real service, sender and receiver, on 127.0.0.1 alone.
// No saved stream is touched, nothing is called live, and it all closes at the end.
import test from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import { EventEmitter } from 'node:events';
import { createLiveService } from '../apps/desktop/main/live.js';

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const until = async (when, ms = 8000) => { for (let t = 0; t < ms; t += 20) { if (when()) return true; await wait(20); } return false; };
const VIDEO = { width: 1280, height: 720, fps: 30, kbps: 4500, avcC: new Uint8Array([1, 66, 0, 31, 255, 225, 0, 0]) };

function service() {
  const settings = new Map();
  const secrets = new Map();
  const lines = [];
  const said = [];
  const made = [];
  const live = createLiveService({
    stores: {
      settings: { get: (k, f) => (settings.has(k) ? settings.get(k) : f), set: (k, v) => settings.set(k, v) },
      secrets: { available: () => true, get: (k) => secrets.get(k) || null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k) },
    },
    send: (win, channel, payload) => said.push(payload ?? channel),
    makePublisher: (o) => { made.push(o); throw new Error('a saved stream was reached for'); },
    write: (l) => lines.push(l),
  });
  return { live, lines, said, made };
}

/** Every address this process connects to while `run` runs. */
async function connections(run) {
  const was = net.Socket.prototype.connect;
  const to = [];
  net.Socket.prototype.connect = function (...args) {
    const o = Array.isArray(args[0]) ? args[0][0] : args[0];
    to.push(typeof o === 'object' ? { host: o.host, port: o.port } : { host: args[1], port: o });
    return was.apply(this, args);
  };
  try { await run(); } finally { net.Socket.prototype.connect = was; }
  return to;
}

const free = (port) => new Promise((done) => {
  const s = net.connect({ host: '127.0.0.1', port });
  s.once('connect', () => { s.destroy(); done(false); });
  s.once('error', () => done(true));
});

test('a trial goes the whole way to this computer alone, and says what arrived', async () => {
  const { live, lines, said, made } = service();
  live.saveDestination({ platform: 'custom', name: 'Family channel', url: 'rtmp://live.example.test/app', key: 'secret-key-aaaa' });
  const win = new EventEmitter();
  let last;
  const to = await connections(async () => {
    const opened = await live.start({ ids: [], video: VIDEO, trying: true }, win);
    assert.deepEqual(opened, { started: ['try'], skipped: [] });
    assert.ok(await until(() => live.status().destinations[0]?.state === 'live'), 'the sender joined the receiver');
    assert.equal(live.status().trying, true);
    assert.throws(() => live.startOne({ id: live.destinations()[0].id }), /trial/);
    for (let i = 0; i < 12; i++) live.send({ kind: 'video', shape: 'wide', timestamp: i * 33, key: i === 0, data: new Uint8Array(400) });
    last = await live.stop();
  });
  assert.equal(last.tried.seen.pictures, 12);
  assert.equal(last.tried.seen.keyPictures, 1);
  assert.equal(last.tried.dropped, 0);
  assert.equal(last.live, false);
  assert.equal(made.length, 0, 'no saved stream was opened');
  assert.ok(to.length >= 1);
  for (const at of to) assert.equal(at.host, '127.0.0.1');
  assert.ok(await free(to[0].port), 'the receiver is closed');
  assert.ok(said.filter((p) => p?.destinations?.length).every((p) => p.trying === true), 'every status says that it is a trial');
  assert.ok(lines.length && lines.every((l) => l.trying === true));
  assert.doesNotMatch(JSON.stringify(lines), /secret-key|rtmp:|Family/);
  assert.equal(live.status().trying, undefined);
});

test('a window that closes in the middle of a trial closes the receiver too', async () => {
  const { live } = service();
  const win = new EventEmitter();
  const to = await connections(async () => {
    await live.start({ ids: [], video: VIDEO, trying: true }, win);
    await until(() => live.status().destinations[0]?.state === 'live');
    win.emit('closed');
  });
  assert.ok(await until(() => !live.status().live));
  await wait(50);
  assert.ok(await free(to[0].port));
});
