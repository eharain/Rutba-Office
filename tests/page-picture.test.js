// A web page's picture on its way to the studio window: one at a time, the
// newest waiting behind it, and every texture let go of once (B188).

import { test, mock } from 'node:test';
import assert from 'node:assert/strict';
import { SharedPicture, PixelPicture, unionOf, DRAWN_MS, FAILURES } from '../apps/desktop/main/page-picture.js';
import { toStraightRgba } from '../apps/desktop/renderer/studio/web-source.js';

const settle = async () => { for (let i = 0; i < 10; i++) await Promise.resolve(); };
/** A texture that counts how often it is let go of. */
const texture = (n) => ({ n, textureInfo: { n }, released: 0, release() { this.released += 1; } });
/** A window that takes a texture when it is told to. */
function slowWindow() {
  const got = [];
  return { got, send: (info, done) => new Promise((resolve, reject) => { got.push({ n: info.n, take: () => { done(); resolve(); }, refuse: () => { done(); reject(new Error('no answer')); } }); }) };
}

test('a window that is busy is handed one texture at a time, and only the newest after it', async () => {
  const w = slowWindow();
  const p = new SharedPicture({ send: w.send });
  const all = [1, 2, 3, 4].map(texture);
  for (const t of all) p.painted(t);
  assert.deepEqual(w.got.map((g) => g.n), [1]);
  // The ones in between go straight back to Chromium; the one the window has is kept for it.
  assert.deepEqual(all.map((t) => t.released), [0, 1, 1, 0]);
  w.got[0].take();
  await settle();
  assert.deepEqual(w.got.map((g) => g.n), [1, 4]);
  assert.deepEqual(all.map((t) => t.released), [1, 1, 1, 0]);
  w.got[1].take();
  await settle();
  assert.equal(all[3].released, 0, 'the newest is kept, to show the page again');
  p.again();
  assert.deepEqual(w.got.map((g) => g.n), [1, 4, 4]);
  w.got[2].take();
  await settle();
  p.close();
  assert.deepEqual(all.map((t) => t.released), [1, 1, 1, 1]);
  const late = texture(5);
  p.painted(late);
  assert.equal(late.released, 1, 'painted after the page is closed');
});

test('a page closed while the window has its texture lets go of it when the window does', async () => {
  const w = slowWindow();
  const p = new SharedPicture({ send: w.send });
  const t = texture(1);
  p.painted(t);
  p.close();
  assert.equal(t.released, 0);
  w.got[0].take();
  await settle();
  assert.equal(t.released, 1);
});

test('a page that is not to be shown keeps its newest texture until it is', async () => {
  const w = slowWindow();
  let ready = false;
  const p = new SharedPicture({ send: w.send, ready: () => ready });
  p.painted(texture(1));
  assert.equal(w.got.length, 0);
  ready = true;
  p.again();
  assert.deepEqual(w.got.map((g) => g.n), [1]);
  const old = texture(2);
  p.painted(old);
  p.forget();
  assert.equal(old.released, 1);
  w.got[0].take();
  await settle();
  assert.equal(w.got.length, 1, 'what was painted before the page went elsewhere is not shown');
  p.close();
});

test('a computer that cannot share is told after a few tries, and one that has shared tries again', async (t) => {
  mock.timers.enable({ apis: ['setTimeout'] });
  t.after(() => { mock.timers.reset(); SharedPicture.proven = false; });
  SharedPicture.proven = false;
  let cannot = 0;
  let tries = 0;
  const p = new SharedPicture({ send: () => { tries += 1; throw new Error('not here'); }, onCannot: () => { cannot += 1; } });
  const one = texture(1);
  p.painted(one);
  for (let i = 0; i < FAILURES + 3; i++) { await settle(); mock.timers.tick(200); }
  assert.deepEqual({ tries, cannot }, { tries: FAILURES, cannot: 1 });
  p.close();
  assert.equal(one.released, 1);

  SharedPicture.proven = true;
  const w = slowWindow();
  const q = new SharedPicture({ send: w.send, onCannot: () => { cannot += 1; } });
  q.painted(texture(2));
  for (let i = 0; i < FAILURES + 3; i++) { w.got.at(-1).refuse(); await settle(); mock.timers.tick(200); }
  assert.equal(w.got.length, FAILURES + 4);
  assert.equal(cannot, 1);
  q.close();
});

/** A page's picture as Electron gives it. */
const image = (n) => ({ crop: (r) => ({ toBitmap: () => Buffer.alloc(r.width * r.height * 4, n), getSize: () => ({ width: r.width, height: r.height }) }) });

test('as pixels, one part is on its way at a time, and what changed meanwhile goes together', () => {
  mock.timers.enable({ apis: ['setTimeout'] });
  try {
    const sent = [];
    const p = new PixelPicture({ send: (f) => sent.push(f) });
    const at = (x, y, width, height) => ({ x, y, width, height });
    p.painted(image(1), at(0, 0, 10, 10));
    p.painted(image(2), at(2, 2, 2, 2));
    p.painted(image(3), at(6, 1, 2, 2));
    assert.equal(sent.length, 1);
    p.drawn();
    assert.deepEqual(sent.map(({ bytes, ...f }) => ({ ...f, of: bytes[0], length: bytes.length })), [
      { x: 0, y: 0, w: 10, h: 10, of: 1, length: 400 },
      { x: 2, y: 1, w: 6, h: 3, of: 3, length: 72 },
    ]);
    p.drawn();
    assert.equal(sent.length, 2, 'a page that sits still sends nothing');
    // A window that never answers is sent the next one all the same.
    p.painted(image(4), at(0, 0, 1, 1));
    p.painted(image(5), at(0, 0, 1, 1));
    assert.equal(sent.length, 3);
    mock.timers.tick(DRAWN_MS);
    assert.equal(sent.length, 4);
    p.close();
    p.painted(image(6), at(0, 0, 1, 1));
    assert.equal(sent.length, 4);
  } finally { mock.timers.reset(); }
});

test('the smallest rectangle that holds two', () => {
  assert.deepEqual(unionOf(null, { x: 1, y: 2, width: 3, height: 4 }), { x: 1, y: 2, width: 3, height: 4 });
  assert.deepEqual(unionOf({ x: 5, y: 5, width: 5, height: 5 }, { x: 0, y: 8, width: 2, height: 10 }), { x: 0, y: 5, width: 10, height: 13 });
});

test('the colours come out the same wherever the pixels lie in memory', () => {
  const page = [10, 20, 30, 255, 0, 0, 0, 0, 40, 60, 80, 128, 1, 2, 3, 255];
  const wanted = [30, 20, 10, 255, 0, 0, 0, 0, 159, 120, 80, 128, 3, 2, 1, 255];
  for (const from of [0, 1, 4]) {
    const room = new ArrayBuffer(page.length + 8);
    const px = new Uint8ClampedArray(room, from, page.length);
    px.set(page);
    assert.deepEqual([...toStraightRgba(px)], wanted);
  }
});
