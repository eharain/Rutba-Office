// Try it first (S47): the receiver a trial sends to, with the program's own
// sender at the other end, and what is made of what arrived. Everything stays
// on this computer's loopback.

import test from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import { RtmpPublisher } from '@rutba/stream';
import { Broadcast } from '@rutba/stream/broadcast';
import { openReceiver } from '@rutba/stream/receiver';
import { trialResult } from '@rutba/stream/trial';

const until = async (what, ms = 10000) => {
  const end = Date.now() + ms;
  while (Date.now() < end) { if (what()) return true; await new Promise((r) => setTimeout(r, 10)); }
  return false;
};

const piece = (n, more = {}) => ({ kind: 'video', shape: 'wide', timestamp: n * 33, data: new Uint8Array([0, 0, 0, 1, 0x65]), key: n === 0, ...more });

function broadcastTo(at, key = at.key) {
  const b = new Broadcast({ video: { width: 1280, height: 720, fps: 30, kbps: 4000 }, audio: { kbps: 128, sampleRate: 48000, channels: 2 }, makePublisher: (o) => new RtmpPublisher(o), onChange: () => {} });
  b.add({ id: 'try', name: 'try', url: at.url, key });
  return b;
}

test('the receiver takes a broadcast from the program\'s own sender and counts what came', async () => {
  const at = await openReceiver();
  assert.match(at.url, /^rtmp:\/\/127\.0\.0\.1:\d+\/try$/, 'on this computer alone, on a port the system chose');
  const b = broadcastTo(at);
  try {
    b.send({ kind: 'video', shape: 'wide', timestamp: 0, data: new Uint8Array([1, 0x4d, 0, 0x28]), config: true });
    b.send({ kind: 'audio', timestamp: 0, data: new Uint8Array([0x11, 0x90]), config: true });
    assert.ok(await until(() => b.status().destinations[0].state === 'live'), 'the stream went live');
    for (let n = 0; n < 10; n += 1) { b.send(piece(n)); b.send({ kind: 'audio', timestamp: n * 21, data: new Uint8Array([9, 9]) }); }
    assert.ok(await until(() => at.seen().pictures === 10 && at.seen().soundPieces === 10), JSON.stringify(at.seen()));
    const seen = at.seen();
    assert.equal(seen.keyPictures, 1);
    assert.ok(seen.bytes > 0);
    assert.deepEqual([seen.first, seen.last], [0, 9 * 33], 'the pictures\' own times, not when they came in');
  } finally { b.close(); await at.close(); }
});

test('a stream with another key is turned away, and nothing of it is counted', async () => {
  const at = await openReceiver();
  const b = broadcastTo(at, 'not-the-key');
  try {
    assert.ok(await until(() => b.status().destinations[0].state !== 'waiting' && b.status().destinations[0].state !== 'connecting'), JSON.stringify(b.status().destinations));
    assert.notEqual(b.status().destinations[0].state, 'live');
    b.send(piece(0));
    assert.equal(at.seen().pictures, 0);
  } finally { b.close(); await at.close(); }
});

test('something else that calls and is not a sender is let go, and the receiver carries on', async () => {
  const at = await openReceiver();
  const port = Number(new URL(at.url.replace('rtmp:', 'http:')).port);
  try {
    let gone = false;
    const s = net.connect(port, '127.0.0.1', () => s.write(Buffer.alloc(200000, 0xff)));
    s.on('error', () => {});
    s.on('close', () => { gone = true; });
    s.resume();
    assert.ok(await until(() => gone), 'let go');
    const b = broadcastTo(at);
    assert.ok(await until(() => b.status().destinations[0].state === 'live'));
    b.close();
  } finally { await at.close(); }
});

test('closed, nothing listens any more', async () => {
  const at = await openReceiver();
  const port = Number(new URL(at.url.replace('rtmp:', 'http:')).port);
  await at.close();
  await at.close();
  const refused = await new Promise((resolve) => { const s = net.connect(port, '127.0.0.1', () => { s.destroy(); resolve(false); }); s.on('error', () => resolve(true)); });
  assert.ok(refused);
});

test('what a trial showed: the speed held or not, what was dropped, and the sound', () => {
  const seen = (pictures, seconds, more = {}) => ({ pictures, soundPieces: 100, bytes: 5e6, first: 1000, last: 1000 + seconds * 1000, ...more });
  const trialOf = (o) => trialResult({ until: 11000, ...o });
  const good = trialOf({ fps: 30, seen: seen(300, 10), heard: true });
  assert.deepEqual({ ...good, mbps: Math.round(good.mbps) }, { seconds: 10, enough: true, fps: 30, asked: 30, held: true, mbps: 4, dropped: 0, droppedSound: 0, sound: 'heard' });
  assert.equal(trialOf({ fps: 30, seen: seen(270, 10) }).held, true, 'nine in ten still holds');
  assert.equal(trialOf({ fps: 30, seen: seen(200, 10), dropped: 100 }).held, false);
  assert.equal(trialOf({ fps: 30, seen: seen(200, 10), dropped: 100 }).dropped, 100);
  assert.equal(trialOf({ fps: 30, seen: seen(300, 10), droppedSound: 5 }).droppedSound, 5);
  assert.equal(trialOf({ fps: 30, seen: seen(150, 5) }).held, false, 'pictures that ceased half way did not hold');
  assert.equal(trialOf({ fps: 30, seen: seen(300, 10) }).sound, 'silent', 'sound went, and nothing was heard in it');
  assert.equal(trialOf({ fps: 30, seen: seen(300, 10, { soundPieces: 0 }), heard: true }).sound, 'none');
  assert.equal(trialOf({ fps: 30, seen: seen(60, 2), until: 3000 }).enough, false, 'too short to say');
  const none = trialResult({ fps: 30, until: 8000, seen: { pictures: 0, soundPieces: 0, bytes: 0, first: null, last: null } });
  assert.deepEqual([none.enough, none.held, none.fps, none.mbps], [true, false, 0, 0], 'eight seconds and nothing arrived: it did not hold');
});
