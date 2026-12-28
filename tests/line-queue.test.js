// What waits for a live stream's line (B195): nothing older than two seconds is
// sent, the first picture after a drop is a key frame, sound and picture stay
// together, and a stall never comes out as seconds of video in one second. The
// queue is run on a clock of its own, against a line that stops and starts.
import test from 'node:test';
import assert from 'node:assert/strict';
import { LineQueue } from '../packages/stream/src/line-queue.js';

const FPS = 30;
const SOUND_MS = 1024 / 48;

/** `seconds` of a 4.5 Mb/s picture and its sound, over a line whose speed is `bytesPerMs(t)`. */
function run({ seconds, bytesPerMs, keyEveryMs = 2000, held = () => false }) {
  let now = 0;
  const wire = [];
  const got = [];
  const looks = [];
  let wants = 0;
  let forceKey = false;
  const q = new LineQueue({ now: () => now, write: (b, done) => wire.push({ left: b.length, done, item: b.item }), onWantKey: () => { wants += 1; forceKey = true; } });
  const give = q.give.bind(q);
  q.give = (body) => { got.push({ ...body.of, sentAt: now }); give(body); };
  const push = (of, size) => { const body = Buffer.alloc(size); body.of = of; q.push({ ...of, body }); };
  let nextPicture = 0;
  let nextSound = 0;
  let lastKey = -Infinity;
  for (; now < seconds * 1000; now += 5) {
    while (!held(now) && nextPicture <= now) {
      const key = forceKey || nextPicture - lastKey >= keyEveryMs;
      if (key) { lastKey = nextPicture; forceKey = false; }
      push({ kind: 'video', stamp: nextPicture, key }, key ? 60000 : 17000);
      nextPicture += 1000 / FPS;
    }
    while (!held(now) && nextSound <= now) { push({ kind: 'audio', stamp: nextSound }, 340); nextSound += SOUND_MS; }
    let room = bytesPerMs(now) * 5;
    while (room > 0 && wire.length) {
      const n = Math.min(room, wire[0].left);
      wire[0].left -= n;
      room -= n;
      if (!wire[0].left) wire.shift().done();
    }
    q.pump();
    if (now % 2000 === 0 && now) looks.push(q.look());
  }
  q.close();
  const pictures = got.filter((x) => x.kind === 'video');
  const sound = got.filter((x) => x.kind === 'audio');
  /** The most of `list` sent in any one second, as seconds of stream. */
  const most = (list, each) => Math.max(...list.map((x, i) => { let n = 0; for (let j = i; j < list.length && list[j].sentAt < x.sentAt + 1000; j += 1) n += 1; return (n * each) / 1000; }));
  return { q, got, pictures, sound, looks, wants, end: now, mostPictures: most(pictures, 1000 / FPS), mostSound: most(sound, SOUND_MS) };
}

const FAST = 2500; // bytes in a millisecond: 20 Mb/s
const stopped = (from, ms) => (t) => (t >= from && t < from + ms ? 0 : FAST);

/** The first picture after any that were dropped is a key frame. */
function keyAfterEveryGap(pictures) {
  for (let i = 1; i < pictures.length; i += 1) {
    if (pictures[i].stamp - pictures[i - 1].stamp > 1500 / FPS) assert.ok(pictures[i].key, `a key frame first after ${pictures[i - 1].stamp}`);
  }
}

test('a line that keeps up is given everything at once, and nothing is let go', () => {
  const r = run({ seconds: 10, bytesPerMs: () => FAST });
  assert.equal(r.q.dropped + r.q.droppedSound, 0);
  assert.ok(r.got.every((x) => x.sentAt - x.stamp <= 60), 'nothing waits');
  assert.ok(r.looks.every((l) => !l.stalls && l.queued < 0.1 && l.dropped === 0));
});

test('a stall of one second loses nothing, and is made up a little faster than it was made', () => {
  const r = run({ seconds: 15, bytesPerMs: stopped(5000, 1000) });
  assert.equal(r.q.dropped + r.q.droppedSound, 0);
  assert.ok(r.mostPictures < 1.6 && r.mostSound < 1.6, `at most ${r.mostPictures} s of pictures and ${r.mostSound} s of sound in one second`);
  assert.ok(r.end - r.pictures.at(-1).stamp < 100, 'and it is level again');
});

for (const s of [3, 8, 20]) {
  test(`a stall of ${s} seconds never comes out as a burst: the old goes, a key frame is first, sound and picture together`, () => {
    const r = run({ seconds: s + 17, bytesPerMs: stopped(5000, s * 1000) });
    assert.ok(r.q.dropped > 0, 'old pictures let go');
    assert.ok(r.mostPictures < 1.6 && r.mostSound < 1.6, `at most ${r.mostPictures} s of pictures and ${r.mostSound} s of sound in one second`);
    keyAfterEveryGap(r.pictures);
    // What the socket already held when the line stopped may be older; it is a fifth of a second at most.
    const after = r.got.filter((x) => x.sentAt >= 5000 + s * 1000);
    assert.ok(after.every((x) => x.sentAt - x.stamp <= 2100), 'nothing older than two seconds is sent');
    const back = 5000 + s * 1000;
    const firstPicture = r.pictures.find((x) => x.sentAt >= back).stamp;
    const firstSound = r.sound.find((x) => x.sentAt >= back).stamp;
    assert.ok(Math.abs(firstPicture - firstSound) <= 2000, `both begin again near each other: ${firstPicture} and ${firstSound}`);
    assert.ok(r.end - r.pictures.at(-1).stamp < 100 && r.end - r.sound.at(-1).stamp < 100, 'both level at the end');
    assert.ok(Math.max(...r.looks.map((l) => l.stoppedMs)) > 1500, 'seen as stopped');
  });
}

test('with every waiting picture too old, one key frame is asked for, and only when the line moves', () => {
  const r = run({ seconds: 20, bytesPerMs: stopped(5000, 6000), keyEveryMs: 60000 });
  assert.equal(r.wants, 1);
  const first = r.pictures.find((x) => x.sentAt > 11000);
  // The two seconds of sound that were kept go before it, at their pace.
  assert.ok(first.key && first.sentAt < 13000, `at ${first.sentAt}`);
  keyAfterEveryGap(r.pictures);
});

test('a line slower than the picture never falls more than two seconds behind', () => {
  const r = run({ seconds: 40, bytesPerMs: () => 300 }); // 2.4 Mb/s
  assert.ok(r.got.every((x) => x.sentAt - x.stamp <= 2400), `${Math.max(...r.got.map((x) => x.sentAt - x.stamp))} ms`);
  keyAfterEveryGap(r.pictures);
  const look = r.looks[0]; // the first look shows what the line carries
  assert.ok(!look.stalled && look.held > 0.5 && look.carriedKbps > 2000 && look.carriedKbps < 2800, JSON.stringify(look));
});

test('on a line too slow for the picture the pictures make room, and the sound has no break and is never sent ahead (S82)', () => {
  for (const bytesPerMs of [100, 200, 300]) { // 0.8, 1.6 and 2.4 Mb/s, for a picture of 4.5
    const r = run({ seconds: 40, bytesPerMs: () => bytesPerMs });
    assert.ok(r.q.dropped > 0, 'pictures let go');
    assert.equal(r.q.droppedSound, 0, `no sound let go at ${bytesPerMs * 8} kb/s`);
    const longest = Math.max(...r.sound.slice(1).map((x, i) => x.stamp - r.sound[i].stamp));
    assert.ok(longest < SOUND_MS + 1, `no break: ${longest} ms`);
    // As it was made, and so in the order of its time stamps, within one sound's length.
    let latest = 0;
    for (const x of r.got) { assert.ok(x.stamp > latest - SOUND_MS - 1, `${x.kind} ${x.stamp} after ${latest}`); latest = Math.max(latest, x.stamp); }
  }
});

test('a program held up for some seconds is no stopped line, and what it then gives is not one burst', () => {
  const r = run({ seconds: 20, bytesPerMs: () => FAST, held: (t) => t >= 5000 && t < 10000 });
  assert.ok(r.looks.every((l) => !l.stalls), 'no stall');
  assert.ok(r.mostPictures < 1.6 && r.mostSound < 1.6, `at most ${r.mostPictures} s of pictures and ${r.mostSound} s of sound in one second`);
});

test('pictures before the first key frame are not sent, and are no fault of the line', () => {
  let now = 0;
  const q = new LineQueue({ now: () => now, write: (b, done) => done() });
  assert.equal(q.push({ kind: 'video', stamp: 0, key: false, body: Buffer.alloc(10) }), false);
  assert.equal(q.dropped, 1);
  assert.equal(q.push({ kind: 'video', stamp: 0, config: true, body: Buffer.alloc(10) }), true);
  now = 30;
  assert.equal(q.push({ kind: 'video', stamp: 30, key: true, body: Buffer.alloc(10) }), true);
  assert.equal(q.look().dropped, 0);
  q.close();
});

test('a look says what the line carried in each of its seconds, and they add up to what it carried in all (S82)', () => {
  const { looks } = run({ seconds: 14, bytesPerMs: stopped(6000, 1000) });
  for (const look of looks) {
    assert.equal(look.each.length, 2);
    assert.ok(Math.abs((look.each[0] + look.each[1]) / 2 - look.carriedKbps) <= 5, `${look.each} beside ${look.carriedKbps}`);
  }
  assert.equal(looks[3].each[0], 0, 'the second it stood still');
  assert.ok(looks[3].each[1] > 4000, 'and the one it moved again in');
});

const soundLost = ({ q }) => (q.droppedSound * SOUND_MS) / 1000;

test('a stop on a good line costs what it did: a short one nothing, and after a long one the sound goes with the pictures (S82)', () => {
  const short = run({ seconds: 16, bytesPerMs: stopped(6000, 1500) });
  assert.deepEqual([short.q.dropped, short.q.droppedSound], [0, 0]);
  assert.equal(short.looks.at(-1).behind, false);
  const long = run({ seconds: 20, bytesPerMs: stopped(6000, 4000) });
  assert.equal(long.q.slow, false);
  const firstPicture = long.pictures.find((p) => p.sentAt >= 10000);
  const firstSound = long.sound.find((s) => s.sentAt >= 10000);
  assert.ok(Math.abs(firstPicture.stamp - firstSound.stamp) < 2100, `${firstPicture.stamp} ${firstSound.stamp}`);
});

test('on a line that stops and is slow, or stops again and again, the voice is kept and the pictures make room (S82)', () => {
  const lines = {
    'a stop, then 250 kb/s': [(t) => (t < 6000 || t >= 19500 ? FAST : t < 7500 ? 0 : 31), 3],
    'one second on, one off': [(t) => (t < 6000 || t >= 30000 ? FAST : t % 2000 < 1000 ? 0 : 156), 0.5],
  };
  for (const [name, [bytesPerMs, most]] of Object.entries(lines)) {
    const r = run({ seconds: 40, bytesPerMs });
    assert.ok(soundLost(r) <= most, `${name}: ${soundLost(r).toFixed(1)} s of sound lost`);
    assert.ok(r.q.dropped > 100, `${name}: ${r.q.dropped} pictures made room`);
    keyAfterEveryGap(r.pictures);
    for (const list of [r.pictures, r.sound]) for (let i = 1; i < list.length; i += 1) assert.ok(list[i].stamp > list[i - 1].stamp);
    for (const s of r.sound) assert.ok(s.sentAt - s.stamp < 3600, `${name}: sound sent ${s.sentAt - s.stamp} ms late`);
    assert.deepEqual([r.q.behind, r.q.slow, r.looks.at(-1).dropped], [false, false, 0], `${name}: all well again at the end`);
  }
});
