// What a broadcast writes down of itself (B136): enough to say why a stream
// stopped, and never a key, a name or an address.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { Broadcast } from '../packages/stream/src/broadcast.js';
import { cleanWords, createLiveNotes, LIVE_LOG } from '../apps/desktop/main/live-notes.js';
import { createLiveService } from '../apps/desktop/main/live.js';

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

/** A publisher that never touches the network. */
class FakePublisher extends EventEmitter {
  constructor({ key }) { super(); this.key = key; this.sent = 0; this.dropped = 0; this.state = 'idle'; }
  async start() {
    if (this.key.includes('refused')) throw new Error(`The server refused the stream: ${this.key} at rtmp://live.example.test/app/${this.key} is not known`);
    this.state = 'live';
  }
  sendMetadata() { return true; }
  sendVideo(b) { this.sent += b.length; return true; }
  sendAudio() { return true; }
  look() { return { dropped: 0, queued: 0, stalls: 0, stoppedMs: 0 }; }
  close() { this.state = 'closed'; this.emit('close'); }
}

function service() {
  const settings = new Map();
  const secrets = new Map();
  const lines = [];
  const made = [];
  const live = createLiveService({
    stores: {
      settings: { get: (k, f) => (settings.has(k) ? settings.get(k) : f), set: (k, v) => settings.set(k, v) },
      secrets: { available: () => true, get: (k) => secrets.get(k) || null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k) },
    },
    send: () => {},
    makePublisher: (o) => { const p = new FakePublisher(o); made.push(p); return p; },
    write: (l) => lines.push(l),
  });
  return { live, lines, made };
}

test('each stream that joins, drops, is refused or leaves is written down, with what asked for it', async () => {
  const { live, lines, made } = service();
  const save = (name, key) => live.saveDestination({ platform: 'custom', name, url: 'rtmp://live.example.test/private-app-path', key }).at(-1).id;
  const a = save('Family channel', 'secret-key-aaaa');
  const b = save('Second channel', 'secret-key-refused');
  await live.start({ ids: [a], video: { width: 1280, height: 720, fps: 30, kbps: 4500 } }, { once() {} });
  await wait(5);
  live.startOne({ id: b, how: { why: 'stream pressed', asked: [a, b], held: [b], listed: [a, b], keyless: [] } });
  await wait(5);
  live.send({ kind: 'fault', of: 'video', shape: 'wide', message: 'The encoder closed: secret-key-aaaa' });
  made[0].emit('error', new Error('read ECONNRESET'));
  made[0].close();
  live.stopOne({ id: a, how: { why: 'rtmp://live.example.test/secret-key-aaaa', asked: [b] } });
  live.stop();

  const whats = lines.map((l) => l.what);
  for (const what of ['opened', 'joined', 'live', 'asked to join', 'refused', 'encoder error', 'dropped', 'left', 'ended']) assert.ok(whats.includes(what), `${what} in ${whats.join(', ')}`);
  const asked = lines.find((l) => l.what === 'asked to join');
  assert.equal(asked.why, 'stream pressed');
  assert.deepEqual(asked.held, [b.slice(0, 8)], 'the list the window had, which shows a stream that had gone from it');
  assert.equal(lines.find((l) => l.what === 'dropped').detail, 'read ECONNRESET');
  const left = lines.find((l) => l.what === 'left');
  assert.equal(left.state, 'reconnecting', 'how it was before it left');
  assert.equal(left.why, 'other', 'only words known here are kept');
  assert.equal(left.stream, a.slice(0, 8));
  const text = JSON.stringify(lines);
  for (const word of ['secret-key', 'example.test', 'private-app-path', 'rtmp:', 'Family', 'Second', a, b]) assert.ok(!text.includes(word), `${word} is not written`);
});

test('a live stream given no pictures is written down once, and when they come again', async () => {
  const notes = [];
  const pubs = [];
  const b = new Broadcast({ video: { width: 1280, height: 720, fps: 30, kbps: 4500 }, makePublisher: (o) => { const p = new FakePublisher(o); pubs.push(p); return p; }, onNote: (what) => notes.push(what), tickMs: 1e6 });
  b.add({ id: 'a', name: 'A', url: '', key: 'k' });
  await wait(5);
  const realNow = Date.now;
  let ahead = 0;
  Date.now = () => realNow() + ahead;
  try {
    b.tick();
    assert.ok(!notes.includes('no pictures given'), 'not at once');
    ahead = 7000;
    b.tick();
    b.tick();
    assert.equal(notes.filter((n) => n === 'no pictures given').length, 1);
    b.send({ kind: 'video', data: new Uint8Array([1]), key: true });
    b.tick();
    assert.equal(notes.filter((n) => n === 'pictures given again').length, 1);
  } finally {
    Date.now = realNow;
    b.close();
  }
});

test('the pictures made beside those asked for are written after a minute, again only when the share moves, and at the end with those dropped', async () => {
  const notes = [];
  const pubs = [];
  const b = new Broadcast({ video: { width: 1280, height: 720, fps: 30, kbps: 4500 }, makePublisher: (o) => { const p = new FakePublisher(o); pubs.push(p); return p; }, onNote: (what, more) => notes.push({ what, ...more }), tickMs: 1e6 });
  b.add({ id: 'a', name: 'A', url: '', key: 'k' });
  await wait(5);
  const realNow = Date.now;
  let at = realNow();
  Date.now = () => at;
  const seconds = (n, pictures) => {
    for (let i = 0; i < n; i += 1) {
      at += 1000;
      for (let k = 0; k < pictures; k += 1) b.send({ kind: 'video', data: new Uint8Array([1]), timestamp: i * 1000 });
      b.tick();
    }
  };
  try {
    b.tick();
    seconds(120, 30);
    assert.deepEqual(notes.filter((n) => n.what === 'pictures made'), [{ what: 'pictures made', shape: 'wide', made: 30, asked: 30, seconds: 60, dropped: 0 }]);
    pubs[0].dropped = 7;
    seconds(120, 15);
    const slow = notes.filter((n) => n.what === 'pictures made').at(-1);
    assert.equal(slow.made, 15);
    assert.equal(slow.asked, 30);
    assert.equal(slow.dropped, 7);
  } finally {
    b.close('ended');
    Date.now = realNow;
  }
  const all = notes.find((n) => n.what === 'pictures in all');
  assert.equal(all.seconds, 240);
  assert.equal(all.asked, 30);
  assert.equal(all.made, 22.5);
  assert.equal(all.dropped, 7);
  assert.equal(notes.at(-1).what, 'closed');
});

test('a sound turned on or off is written by its kind and place, and only in words known here', async () => {
  const { live, lines } = service();
  const id = live.saveDestination({ platform: 'custom', name: 'Family channel', url: 'rtmp://live.example.test/app', key: 'secret-key-aaaa' }).at(-1).id;
  const said = () => lines.filter((l) => l.what === 'sound').map(({ at, what, ...more }) => more);
  live.send({ kind: 'sounds', turns: [{ of: 'all', state: 'on' }] });
  assert.deepEqual(said(), [], 'nothing with no broadcast open');
  await live.start({ ids: [id], video: { width: 1280, height: 720, fps: 30, kbps: 4500 } }, { once() {} });
  live.send({ kind: 'sounds', turns: [{ of: 'all', state: 'on' }, { of: 'microphone', n: 1, state: 'muted', was: 'on', name: 'My headset' }, { of: 'My headset', n: 1, state: 'on' }, { of: 'computer', n: 1, state: 'secret-key-aaaa' }, null] });
  live.send({ kind: 'sounds', turns: 'My headset' });
  live.stop();
  assert.deepEqual(said(), [{ of: 'all', state: 'on' }, { of: 'microphone', n: 1, state: 'muted', was: 'on' }]);
  assert.ok(!/headset|secret/.test(JSON.stringify(lines)));
});

test('a note that throws never stops a broadcast', async () => {
  const b = new Broadcast({ makePublisher: (o) => new FakePublisher(o), onNote: () => { throw new Error('disk full'); } });
  b.add({ id: 'a', name: 'A', url: '', key: 'k' });
  await wait(5);
  assert.equal(b.status().destinations[0].state, 'live');
  b.close();
});

test('the words from outside are cleaned, and the file stays small', () => {
  assert.equal(cleanWords('no abc-123 at rtmps://x.test/app/abc-123 today', ['abc-123']), 'no (hidden) at (address) today');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'live-notes-'));
  try {
    const write = createLiveNotes({ dir, maxBytes: 2000 });
    for (let i = 0; i < 300; i++) write({ n: i });
    const kept = fs.readFileSync(path.join(dir, LIVE_LOG), 'utf8').trim().split('\n').map((l) => JSON.parse(l).n);
    assert.equal(kept.at(-1), 299, 'the newest is kept');
    assert.ok(fs.statSync(path.join(dir, LIVE_LOG)).size < 2100);
    assert.doesNotThrow(() => createLiveNotes({ dir: path.join(dir, 'gone') })({ n: 1 }));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
