// An export made in a browser tab (O4). A browser gives a hidden tab almost no
// time and may take its encoder away, so the export waits while its tab is
// hidden, goes on when it is back, and never leaves half a film behind.

import test from 'node:test';
import assert from 'node:assert/strict';
import { FrontClock, whileInFront, onlyInFront } from '../apps/desktop/renderer/apps/video/front.js';
import { keepSources } from '../apps/desktop/renderer/apps/video/online.js';

/** A page whose tab is put behind another and brought back, and a clock moved by hand. */
function tab() {
  const page = Object.assign(new EventTarget(), { visibilityState: 'visible' });
  const time = { at: 1000 };
  const said = [];
  const front = new FrontClock({ page, now: () => time.at, onHidden: () => said.push('hidden'), onFront: () => said.push('front') });
  const show = (state) => { page.visibilityState = state; page.dispatchEvent(new Event('visibilitychange')); };
  return { front, time, said, hide: () => show('hidden'), back: () => show('visible') };
}
const soon = () => new Promise((resolve) => setImmediate(resolve));

test('the time a tab spent hidden is not counted, so nothing is taken for a stall', () => {
  const { front, time, said, hide, back } = tab();
  time.at += 50;
  const before = front.now();
  hide();
  time.at += 600000;
  assert.equal(front.now(), before);
  back();
  assert.equal(front.now(), before);
  time.at += 20;
  assert.equal(front.now(), before + 20);
  assert.deepEqual(said, ['hidden', 'front']);
});

test('a frame waits while the tab is hidden, goes on when it is back, and a cancel ends the wait', async () => {
  const { front, hide, back } = tab();
  await front.hold();
  hide();
  let went = false;
  const waiting = front.hold().then(() => { went = true; });
  await soon();
  assert.equal(went, false);
  back();
  await waiting;
  assert.equal(went, true);
  hide();
  const stop = new AbortController();
  const cancelled = assert.rejects(front.hold(stop.signal), { name: 'AbortError' });
  stop.abort();
  await cancelled;
});

test('an encoder lost while the tab was hidden is made again once it is back', async () => {
  const { front, hide, back } = tab();
  const goes = [];
  let backs = 0;
  const made = whileInFront(front, null, async (go) => {
    goes.push(go);
    if (go === 0) {
      hide();
      throw new Error('Codec reclaimed due to inactivity.');
    }
    return 'film';
  }, { onBack: () => { backs += 1; } });
  await soon();
  assert.deepEqual(goes, [0]); // Not tried again behind another tab.
  back();
  assert.equal(await made, 'film');
  assert.deepEqual(goes, [0, 1]);
  assert.equal(backs, 1);
});

test('a real fault is said the first time, and so are a cancel and a full disk', async () => {
  const { front, hide, back } = tab();
  let goes = 0;
  await assert.rejects(whileInFront(front, null, async () => { goes += 1; throw new Error('no such codec'); }), /no such codec/);
  for (const err of [new DOMException('stopped', 'AbortError'), Object.assign(new Error('full'), { code: 'no-space' })]) {
    await assert.rejects(whileInFront(front, null, async () => { goes += 1; hide(); back(); throw err; }), (e) => e === err);
  }
  assert.equal(goes, 3);
  // On the desktop there is no clock, and work is work.
  await assert.rejects(whileInFront(null, null, async () => { goes += 1; throw new Error('once'); }), /once/);
  assert.equal(goes, 4);
});

test('a recording cannot wait: it is stopped when the tab is hidden, with the reason', async () => {
  const { front, hide, back } = tab();
  const record = (signal) => new Promise((resolve, reject) => signal.addEventListener('abort', () => reject(new DOMException('x', 'AbortError'))));
  const making = assert.rejects(onlyInFront(front, null, record, () => 'keep it in front'), { code: 'HIDDEN', message: 'keep it in front' });
  hide();
  await making;
  // Hidden before it began: not begun as if all was well.
  await assert.rejects(onlyInFront(front, null, async () => 'film', () => 'keep it in front'), { code: 'HIDDEN' });
  back();
  assert.equal(await onlyInFront(front, null, async () => 'film', () => ''), 'film');
  // The person's own cancel is a cancel.
  const stop = new AbortController();
  const cancelled = assert.rejects(onlyInFront(front, stop.signal, record, () => 'x'), { name: 'AbortError' });
  stop.abort();
  await cancelled;
});

test('a save puts the page\'s files beside the project, and one too large stays, named', async () => {
  const sizes = { '/local/a1/clip.mp4': 10, '/local/a2/long.mp4': 101, '/local/a3/song.mp3': 10, '/local/a4/logo.png': 5 };
  const doc = {
    patches: [{ url: '/local/a1/clip.mp4' }, { url: '/local/a1/clip.mp4' }, { url: '/local/a2/long.mp4' }, { url: '/f/9/kept.mp4' }, { url: '/local/a3/song.mp3' }],
    intro: { brand: { logo: { url: '/local/a4/logo.png' } } },
  };
  const moved = [];
  const stayed = await keepSources(doc, '/new/film.rvid', (from, to) => moved.push([from, to]), {
    limit: 100,
    read: async (at) => ({ size: sizes[at] }),
    keep: async (at, target) => {
      assert.equal(target, '/new/film.rvid');
      if (at.endsWith('song.mp3')) throw new Error('refused');
      return `/f/7/${at.split('/').pop()}`;
    },
  });
  assert.deepEqual(moved, [['/local/a1/clip.mp4', '/f/7/clip.mp4'], ['/local/a4/logo.png', '/f/7/logo.png']]);
  assert.deepEqual(stayed, ['long.mp4', 'song.mp3']);
});
