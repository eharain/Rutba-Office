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
