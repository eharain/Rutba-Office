// Sharing a screen or a window whose choice cannot be used (B251). The
// system's callback takes one answer: a second one throws "One-time callback
// was called more than once". The stand-in callback here does as the real one
// did when asked: it throws at {}, throws at a source it cannot use, and
// counts either as the answer.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { t } from '@rutba/office-ui/messages';
import { displayAnswerer } from '../packages/office-shell/src/electron/display-answer.js';
import { screenToShare } from '../apps/desktop/renderer/apps/talk/screen-share.js';

const SCREEN = { id: 'screen:1:0', name: 'Screen 1' };

function oneTime({ refuses = false } = {}) {
  const given = [];
  const callback = (answer) => {
    given.push(answer);
    if (given.length > 1) throw new Error('One-time callback was called more than once');
    if (answer == null) return;
    if (!answer.video) throw new TypeError('Video was requested, but no video stream was provided');
    if (refuses) throw new TypeError('video must be a WebFrameMain or DesktopCapturerSource');
  };
  return { given, callback };
}

const answerer = (over = {}) => {
  const notes = [];
  const handler = displayAnswerer({
    take: () => ({ id: SCREEN.id, audio: false }),
    withheld: () => false,
    standIn: () => undefined,
    sources: async () => [SCREEN],
    loopback: true,
    note: (err) => notes.push(err.message),
    ...over,
  });
  return { handler, notes };
};

test('an answer the system throws at is the only one given, and the fault is noted', async () => {
  for (const standIn of [() => undefined, () => ({ id: 'screen:-3:0', name: 'ours' })]) {
    const { handler, notes } = answerer({ standIn });
    const { given, callback } = oneTime({ refuses: true });
    await handler({ audioRequested: false }, callback);
    assert.equal(given.length, 1);
    assert.deepEqual(notes, ['video must be a WebFrameMain or DesktopCapturerSource']);
  }
});

test('every refusal is one answer, and one the system takes without a throw', async () => {
  const cases = {
    'nothing chosen': { take: () => null },
    'in a call since': { withheld: () => true },
    'a stand-in that is gone': { standIn: () => null },
    'a source that is gone': { sources: async () => [] },
    'the asking window gone': { take: () => { throw new Error('gone'); } },
    'the list refused': { sources: async () => { throw new Error('no list'); } },
    'the stand-in failed': { standIn: () => { throw new Error('destroyed'); } },
  };
  for (const [name, over] of Object.entries(cases)) {
    const { given, callback } = oneTime();
    const { handler, notes } = answerer(over);
    await handler({ audioRequested: true }, callback);
    assert.deepEqual(given, [null], name);
    assert.ok(!notes.some((n) => /One-time|no video stream/.test(n)), name);
  }
});

test('what was chosen is given, with the computer\'s sound only when it was chosen, asked for and there', async () => {
  const kinds = [];
  const ask = async (choice, audioRequested, over = {}) => {
    const { given, callback } = oneTime();
    await answerer({ take: () => choice, sources: async (kind) => { kinds.push(kind); return [SCREEN, { id: 'window:9:0' }]; }, ...over }).handler({ audioRequested }, callback);
    assert.equal(given.length, 1);
    return given[0];
  };
  assert.deepEqual(await ask({ id: SCREEN.id, audio: true }, true), { video: SCREEN, audio: 'loopback' });
  assert.deepEqual(await ask({ id: SCREEN.id, audio: true }, false), { video: SCREEN });
  assert.deepEqual(await ask({ id: 'window:9:0', audio: false }, true), { video: { id: 'window:9:0' } });
  assert.deepEqual(await ask({ id: SCREEN.id, audio: true }, true, { loopback: false }), { video: SCREEN });
  assert.deepEqual(kinds, ['screen', 'screen', 'window', 'screen']);
});

test('a window the list left out is asked for again, and given in one answer', async () => {
  const WINDOW = { id: 'window:9:0', name: 'Report' };
  const waits = [];
  const ask = async (lists, over = {}) => {
    let n = 0;
    const { given, callback } = oneTime();
    const { handler, notes } = answerer({
      take: () => ({ id: WINDOW.id, audio: false }),
      sources: async () => { const next = lists[n++]; if (next instanceof Error) throw next; return next; },
      wait: async (ms) => { waits.push(ms); },
      ...over,
    });
    await handler({ audioRequested: false }, callback);
    return { given, notes, asked: n };
  };
  assert.deepEqual(await ask([[SCREEN], [SCREEN, WINDOW]]), { given: [{ video: WINDOW }], notes: [], asked: 2 });
  assert.deepEqual(await ask([[SCREEN], [SCREEN], [SCREEN], [WINDOW]]), { given: [null], notes: [], asked: 3 });
  // A later lookup that throws is still one answer, a refusal, and the reason is noted.
  assert.deepEqual(await ask([[SCREEN], new Error('no list')]), { given: [null], notes: ['no list'], asked: 2 });
  assert.equal(waits.length, 4);
  // In a call or a meeting since the wait began: refused, though the window is there again.
  let inCall = false;
  const joined = await ask([[SCREEN], [WINDOW]], { withheld: () => inCall, wait: async () => { inCall = true; } });
  assert.deepEqual(joined, { given: [null], notes: [], asked: 1 });
});

test('a window that joins a call while the list is made is refused', async () => {
  let inCall = false;
  const { given, callback } = oneTime();
  const { handler } = answerer({ withheld: () => inCall, sources: async () => { inCall = true; return [SCREEN]; } });
  await handler({ audioRequested: false }, callback);
  assert.deepEqual(given, [null]);
});

test('the shell answers through it, and nowhere else', () => {
  const ipc = fs.readFileSync(new URL('../packages/office-shell/src/electron/ipc.js', import.meta.url), 'utf8');
  assert.equal(ipc.split('setDisplayMediaRequestHandler(').length, 2);
  assert.ok(ipc.includes('setDisplayMediaRequestHandler(displayAnswerer({'));
});

test('Talk says in words that there is no screen to share when the choice could not be used', async () => {
  const chose = [];
  const capture = { sources: async () => [{ id: 'window:9:0', kind: 'window' }, { ...SCREEN, kind: 'screen' }], choose: async (c) => { chose.push(c); } };
  const plain = { message: t('talk.no-screen-share') };
  for (const said of ['Invalid capture constraints', 'Could not start video source']) {
    await assert.rejects(screenToShare(capture, async () => { throw new Error(said); }), plain);
  }
  await assert.rejects(screenToShare({ ...capture, sources: async () => [] }, async () => 'stream'), plain);
  // The shell's own reason is in words already.
  await assert.rejects(screenToShare({ ...capture, choose: async () => { throw new Error('That window is in a call.'); } }, async () => 'stream'), { message: 'That window is in a call.' });
  chose.length = 0;
  assert.equal(await screenToShare(capture, async () => 'stream'), 'stream');
  assert.deepEqual(chose, [{ id: SCREEN.id, audio: false }]);
});
