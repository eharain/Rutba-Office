// Live Broadcast's streams turned on and off while a broadcast runs (B6):
// each change is made after the last has been made, from where it left the
// streams, so a second stream turned on while the first change is still under
// way never stops the first, and a stream left on is never stopped. The window
// module is bundled with its encoders stubbed, as no encoder runs in Node.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const here = path.dirname(fileURLToPath(import.meta.url));

async function loadSession() {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/apps/broadcast/live-session.js')],
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    plugins: [{
      name: 'stubs',
      setup(b) {
        b.onResolve({ filter: /\/live\.js$/ }, () => ({ path: 'live', namespace: 'stub' }));
        b.onLoad({ filter: /^live$/, namespace: 'stub' }, () => ({
          contents: `export const AUDIO_KBPS = 128;
            export class LiveEncoder { static async check(v) { return { video: v, audio: { rates: [128, 96] } }; } constructor(o) { this.o = o; } async start() {} async stop() {} setBitrate(...to) { this.to = to; } askKey() {} }
            export class LiveSound { start() {} async stop() {} setBitrate(to) { this.to = to; } }`,
          loader: 'js',
        }));
      },
    }],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
}

/** A main process that answers each call after `ms`, keeping the order the calls arrive in. */
function fakeShell(ms = 20) {
  const calls = [];
  const later = (v) => new Promise((r) => setTimeout(() => r(v), ms));
  return {
    calls,
    live: {
      start: async ({ ids }) => { calls.push(['start', ...ids]); return later({ started: ids, skipped: [] }); },
      startOne: async ({ id }) => { calls.push(['startOne', id]); return later({}); },
      stopOne: async ({ id }) => { calls.push(['stopOne', id]); return later({}); },
      stop: async () => { calls.push(['stop']); return later({}); },
    },
  };
}

const STREAMS = [{ id: 'a', shape: 'wide', hasKey: true }, { id: 'b', shape: 'wide', hasKey: true }, { id: 'c', shape: 'wide', hasKey: true }];
const program = { canvas: { width: 1280, height: 720 } };

test('Try it first opens the wide picture alone, asks for no stream, and its end is handed back', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const asked = [];
  shell.live.start = async (o) => { asked.push(o); return { started: ['try'], skipped: [] }; };
  shell.live.stop = async () => ({ live: false, tried: { seen: { pictures: 3 }, dropped: 0 } });
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500, makeTall: () => ({ canvas: { width: 720, height: 1280 } }) });
  await s.open({ trying: true });
  assert.equal(asked.length, 1);
  assert.equal(asked[0].trying, true);
  assert.equal(asked[0].tall, null);
  assert.deepEqual(asked[0].ids, []);
  assert.deepEqual([...s.encoders.keys()], ['wide']);
  assert.equal((await s.end()).tried.seen.pictures, 3);
  // A broadcast never says that it is a trial.
  const real = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await real.open({ ids: ['a'], streams: STREAMS });
  assert.ok(!('trying' in asked[1]));
});

test('the broadcast is told the sound rates this computer makes, and the encoders follow what it says back (S73, S82)', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell(0);
  let asked = null;
  shell.live.start = async (o) => { asked = o; return { started: ['a'], skipped: [] }; };
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  assert.deepEqual(asked.audio, { kbps: 128, sampleRate: 48000, channels: 2, rates: [128, 96] });
  s.onStatus({ rates: { wide: { kbps: 560, every: 2 } }, sound: { kbps: 96, target: 128 } });
  assert.deepEqual(s.encoders.get('wide').to, [560, 2]);
  assert.equal(s.sound.to, 96);
  await s.end();
});

test('a second stream turned on while the first change is still being made leaves the first going', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  shell.calls.length = 0;
  // B on, then C on before B's change is through: each from where the last left it.
  const one = s.setOn(['a', 'b'], STREAMS);
  const two = s.setOn(['a', 'b', 'c'], STREAMS);
  await Promise.all([one, two]);
  assert.deepEqual(shell.calls, [['startOne', 'b'], ['startOne', 'c']]);
  assert.ok(!shell.calls.some((c) => c[0] === 'stopOne'), 'nothing that stays on is stopped');
  assert.deepEqual(s.on, ['a', 'b', 'c']);
});

test('a list that comes without a stream that stays on, or without its key, stops neither the stream nor its pictures (B136)', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500, makeTall: () => ({ canvas: { width: 720, height: 1280 } }) });
  const tall = { id: 't', shape: 'tall', hasKey: true };
  await s.open({ ids: ['a'], streams: [...STREAMS, tall] });
  const wide = s.encoders.get('wide');
  assert.ok(wide);
  shell.calls.length = 0;
  await s.setOn(['a', 't'], [tall]);
  assert.equal(s.encoders.get('wide'), wide, 'its encoder goes on');
  await s.setOn(['a'], [{ ...STREAMS[0], hasKey: false }, tall]);
  assert.equal(s.encoders.get('wide'), wide, 'and without its key');
  assert.deepEqual([...s.encoders.keys()], ['wide'], 'while the one turned off stops its own');
  assert.deepEqual(shell.calls, [['startOne', 't'], ['stopOne', 't']]);
});

test('off and on again quickly: stopped, then started, in that order', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a', 'b'], streams: STREAMS });
  shell.calls.length = 0;
  await Promise.all([s.setOn(['b'], STREAMS), s.setOn(['a', 'b'], STREAMS)]);
  assert.deepEqual(shell.calls, [['stopOne', 'a'], ['startOne', 'a']]);
});

test('a change that fails does not hold up the next', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  shell.live.startOne = async ({ id }) => { if (id === 'b') throw new Error('That stream has no key yet.'); shell.calls.push(['startOne', id]); };
  shell.calls.length = 0;
  const one = s.setOn(['a', 'b'], STREAMS);
  const two = s.setOn(['a', 'b', 'c'], STREAMS);
  await assert.rejects(one, /no key/);
  await two;
  assert.deepEqual(shell.calls, [['startOne', 'c']]);
});

test('End broadcast while a change is under way, or while it starts: nothing is left running after it', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  const change = s.setOn(['a', 'b'], STREAMS);
  await s.end();
  await change.catch(() => {});
  assert.equal(s.encoders.size, 0, 'no encoder left');
  assert.deepEqual(shell.calls.at(-1), ['stop'], 'the streams are closed last');

  const t = new LiveSession({ shell: fakeShell(), media: {}, program, fps: 30, kbps: 4500 });
  const opening = t.open({ ids: ['a'], streams: STREAMS });
  await t.end();
  await opening;
  assert.equal(t.encoders.size, 0, 'the window closed while it started: no encoder');
  assert.equal(t.sound ?? null, null, 'and no sound');

  // Ended while the main process is still starting the streams.
  const shell3 = fakeShell(30);
  const u = new LiveSession({ shell: shell3, media: {}, program, fps: 30, kbps: 4500 });
  const opening3 = u.open({ ids: ['a'], streams: STREAMS });
  while (!shell3.calls.some((c) => c[0] === 'start')) await new Promise((r) => setTimeout(r, 1));
  await Promise.all([u.end(), opening3]);
  assert.equal(u.encoders.size, 0, 'no encoder');
  assert.equal(u.sound ?? null, null, 'no sound');
  const afterStart = shell3.calls.slice(shell3.calls.findIndex((c) => c[0] === 'start') + 1);
  assert.deepEqual(afterStart, [['stop'], ['stop']], 'End closes the streams, and the start, once it is back, closes what it opened after that');
});

test('while live, a click is worked out from what the broadcast was last asked to send, so a window list put back to nothing cannot stop the first', async () => {
  const { LiveSession } = await loadSession();
  const { toggleStream } = await import('../packages/stream/src/bar.js');
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  assert.deepEqual(s.wanted, ['a'], 'what Go live sent is what is wanted');
  shell.calls.length = 0;
  // B on, asked at once and not yet made: wanted already says so.
  const one = s.setOn(toggleStream(s.wanted, STREAMS, 'b'), STREAMS);
  assert.deepEqual(s.wanted, ['a', 'b'], 'set the moment it is asked');
  // The window's own list is now nothing, a step behind; the next click, B off, is worked out from wanted.
  const windowList = [];
  const two = s.setOn(toggleStream(s.wanted || windowList, STREAMS, 'b'), STREAMS);
  await Promise.all([one, two]);
  assert.deepEqual(shell.calls, [['startOne', 'b'], ['stopOne', 'b']]);
  assert.deepEqual(s.on, ['a'], 'the first is still on');
});

test('Try again waits for the change before it, and does nothing for a stream that change turned off or once the broadcast has ended', async () => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell();
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a', 'b'], streams: STREAMS });
  shell.calls.length = 0;
  await Promise.all([s.setOn(['a', 'b', 'c'], STREAMS), s.restart('a')]);
  assert.deepEqual(shell.calls, [['startOne', 'c'], ['stopOne', 'a'], ['startOne', 'a']], 'in order');
  shell.calls.length = 0;
  await Promise.all([s.setOn(['b', 'c'], STREAMS), s.restart('a')]);
  assert.deepEqual(shell.calls, [['stopOne', 'a']], 'turned off, it is not started again');
  await s.end();
  shell.calls.length = 0;
  await s.restart('b');
  assert.deepEqual(shell.calls, [], 'nothing starts after the end');
});

test('End closes the streams and stops the sound first when a picture encoder never answers (B235)', async (ctx) => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell(0);
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  shell.calls.length = 0;
  s.encoders.get('wide').stop = () => { shell.calls.push(['pictures']); return new Promise(() => {}); };
  s.sound.stop = async () => { shell.calls.push(['sound']); };
  ctx.mock.timers.enable({ apis: ['setTimeout'] });
  const ended = s.end();
  for (let i = 0; i < 40; i += 1) { await Promise.resolve(); await new Promise((r) => setImmediate(r)); ctx.mock.timers.tick(500); }
  await ended;
  assert.deepEqual(shell.calls, [['sound'], ['pictures'], ['stop']]);
  assert.equal(s.sound, null);
});

test('End closes the streams when the sound or a change still being made never answers (B235)', async (ctx) => {
  const { LiveSession } = await loadSession();
  const shell = fakeShell(0);
  const s = new LiveSession({ shell, media: {}, program, fps: 30, kbps: 4500 });
  await s.open({ ids: ['a'], streams: STREAMS });
  shell.calls.length = 0;
  s.sound.stop = () => new Promise(() => {});
  s.queue = new Promise(() => {});
  ctx.mock.timers.enable({ apis: ['setTimeout'] });
  const ended = s.end();
  for (let i = 0; i < 40; i += 1) { await Promise.resolve(); await new Promise((r) => setImmediate(r)); ctx.mock.timers.tick(500); }
  await ended;
  assert.deepEqual(shell.calls, [['stop']]);
  assert.equal(s.encoders.size, 0);
});
