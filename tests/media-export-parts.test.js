// Export goes on from the last finished part (S30): a long encode is made in
// parts, each ending on a key frame with the encoder emptied and the file's
// place marked; after a stall or a stop the file is cut back to the last
// mark and the encode goes on from there with a new encoder, painting none
// of the frames before it again, and the film that comes out has every
// frame and all the sound once. An encoder that writes another stream is
// refused before it writes anything.
import test from 'node:test';
import assert from 'node:assert/strict';
import { Mp4Writer } from '../packages/media/src/mp4-write.js';
import { readMp4 } from '../packages/media/src/mp4-read.js';
import { encodeMovie, PART_SECONDS, notSameError } from '../packages/media/src/export.js';
import { kit, sound, framesIn, AVCC, OTHER } from './fake-encoders.js';


/** A file on "disk" that can be cut back, as shell.fs.cut does. */
function cuttableSink() {
  let buf = new Uint8Array(1 << 16);
  let size = 0;
  const room = (n) => {
    if (n <= buf.length) return;
    let len = buf.length;
    while (len < n) len *= 2;
    const next = new Uint8Array(len);
    next.set(buf.subarray(0, size));
    buf = next;
  };
  return {
    write(bytes) { room(size + bytes.length); buf.set(bytes, size); size += bytes.length; },
    patch(offset, bytes) { buf.set(bytes, offset); },
    cut(n) { assert.ok(n <= size, 'cut back, never out'); size = n; },
    bytes: () => buf.slice(0, size),
    get size() { return size; },
  };
}

const BASE = { width: 640, height: 360, fps: 30, duration: 10, bitrate: 1e6 };
const expected = Array.from({ length: 300 }, (_, i) => Math.round(i * (1e6 / 30)));

test('a writer marked and rewound forgets the samples after the mark and writes on from it', async () => {
  const sink = cuttableSink();
  const w = new Mp4Writer({ sink, video: { codec: 'avc1.640028', width: 640, height: 360, description: AVCC } });
  for (let i = 0; i < 5; i++) await w.add('video', { data: new Uint8Array(10).fill(i), timestamp: i * 33333, duration: 33333, key: i === 0 });
  const mark = await w.mark();
  assert.equal(sink.size, mark.position, 'every byte written out at the mark');
  for (let i = 5; i < 8; i++) await w.add('video', { data: new Uint8Array(10).fill(99), timestamp: i * 33333, duration: 33333, key: false });
  await w.flush();
  sink.cut(mark.position);
  w.rewind(mark, sink);
  for (let i = 5; i < 9; i++) await w.add('video', { data: new Uint8Array(10).fill(i), timestamp: i * 33333, duration: 33333, key: i === 6 });
  await w.finish();
  const file = readMp4(sink.bytes());
  const v = file.tracks[0];
  assert.equal(v.samples.length, 9);
  const bytes = sink.bytes();
  assert.deepEqual(v.samples.map((s) => bytes[s.offset]), [0, 1, 2, 3, 4, 5, 6, 7, 8]);
  assert.deepEqual(v.tables.stss, [1, 7]);
  assert.throws(() => w.rewind(mark), /already finished/);
  assert.throws(() => new Mp4Writer({ sink, video: { codec: 'avc1.640028', width: 2, height: 2 } }).rewind({ tracks: [] }), /not of this file/);
});

test('a long encode is made in parts, each ending on a key frame', async () => {
  assert.equal(PART_SECONDS, 10);
  const k = kit();
  const sink = cuttableSink();
  const parts = [];
  const out = await encodeMovie({ ...BASE, sink, paint: () => ({}), sound: sound(10), partSeconds: 2, onPart: (p) => parts.push(p), ...k });
  assert.deepEqual(parts.map((p) => p.frame), [60, 120, 180, 240]);
  assert.ok(parts.every((p) => k.seen.keys.includes(p.frame)), 'each part starts on a key frame');
  assert.ok(parts.every((p, i) => i === 0 || p.size > parts[i - 1].size));
  assert.deepEqual(parts.map((p) => p.seconds), [2, 4, 6, 8]);
  assert.equal(k.seen.flushes, 5, 'one at each part and one at the end');
  assert.equal(out.resumedFrom, null);
  const { times, a } = framesIn(sink.bytes());
  assert.deepEqual(times, expected);
  assert.ok(Math.abs(a.duration - 10) < 0.03);
  // With no parts asked for, none are made.
  const plain = kit();
  await encodeMovie({ ...BASE, sink: cuttableSink(), paint: () => ({}), ...plain });
  assert.equal(plain.seen.flushes, 1);
});

test('after a stall the encode goes on from the last part with a new encoder, and the film has every frame once', async () => {
  const sink = cuttableSink();
  let last = null;
  await assert.rejects(
    encodeMovie({ ...BASE, sink, paint: () => ({}), sound: sound(10), partSeconds: 2, onPart: (p) => { last = p; }, ...kit({ silentFrom: 200 }), stallMs: 300 }),
    (err) => err.stalled === true,
  );
  assert.equal(last.frame, 180, 'the last part finished before the stall');
  // What was written after the part (none here: the writer holds four megabytes before it writes) is cut away.
  assert.ok(sink.size >= last.size);
  sink.cut(last.size);
  const k = kit();
  const painted = [];
  const progress = [];
  const out = await encodeMovie({ ...BASE, sink, paint: (i) => { painted.push(i); return {}; }, sound: sound(10), partSeconds: 2, resume: last, onProgress: (p) => progress.push(p), ...k });
  assert.equal(painted[0], 180, 'no frame before the part is painted again');
  assert.equal(painted.length, 120);
  assert.equal(k.seen.keys[0], 180);
  assert.equal(progress[0], 0.6, 'the bar starts where the part ends');
  assert.equal(out.resumedFrom, 6);
  const { times, v, a } = framesIn(sink.bytes());
  assert.deepEqual(times, expected);
  assert.deepEqual(v.tables.stss, [1, 61, 121, 181, 241]);
  assert.ok(Math.abs(a.duration - 10) < 0.03, `${a.duration}`);
  // The sound once: each chunk's time after the one before it.
  const at = a.samples.map((s) => s.pts);
  assert.ok(at.every((t, i) => i === 0 || t > at[i - 1]));
});

test('after a stop the encode goes on from the last part too', async () => {
  const sink = cuttableSink();
  const stop = new AbortController();
  let last = null;
  await assert.rejects(
    encodeMovie({ ...BASE, sink, paint: (i) => { if (i === 130) stop.abort(); return {}; }, partSeconds: 2, onPart: (p) => { last = p; }, signal: stop.signal, ...kit() }),
    (err) => err.name === 'AbortError',
  );
  assert.equal(last.frame, 120);
  sink.cut(last.size);
  const out = await encodeMovie({ ...BASE, sink, paint: () => ({}), partSeconds: 2, resume: last, ...kit() });
  assert.equal(out.resumedFrom, 4);
  assert.deepEqual(framesIn(sink.bytes()).times, expected);
});

test('an encoder writing another stream, or a film of another size, is refused before anything is written', async () => {
  const sink = cuttableSink();
  let last = null;
  const stop = new AbortController();
  await assert.rejects(encodeMovie({ ...BASE, sink, paint: (i) => { if (i === 70) stop.abort(); return {}; }, partSeconds: 2, onPart: (p) => { last = p; }, signal: stop.signal, ...kit() }));
  sink.cut(last.size);
  const size = sink.size;
  await assert.rejects(
    encodeMovie({ ...BASE, sink, paint: () => ({}), partSeconds: 2, resume: last, ...kit({ description: OTHER }) }),
    (err) => err.code === 'NOT_SAME_ENCODER' && /describes its stream differently/.test(err.message),
  );
  assert.equal(sink.size, size, 'nothing of the other stream was written');
  await assert.rejects(encodeMovie({ ...BASE, duration: 9, sink, paint: () => ({}), resume: last, ...kit() }), (err) => err.code === 'NOT_SAME_ENCODER');
  await assert.rejects(encodeMovie({ ...BASE, sink, paint: () => ({}), resume: { ...last, codec: 'vp09.00.10.08' }, ...kit() }), (err) => err.code === 'NOT_SAME_ENCODER');
  // The part is still good for an encoder that writes the same stream.
  assert.deepEqual(framesIn((await encodeMovie({ ...BASE, sink, paint: () => ({}), resume: last, ...kit() }), sink.bytes())).times, expected);
  assert.equal(notSameError('x').code, 'NOT_SAME_ENCODER');
});
