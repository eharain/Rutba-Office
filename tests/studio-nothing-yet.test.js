// A recording that gives nothing is told while it runs (B266): only when a
// good one would have given something by then, at any number of frames a
// second and in either container, and nothing is stopped by the telling. The
// good recordings below are the ones measured on Electron 45, 26 Dec 2026.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { nothingYet, NOTHING_YET, LEAST_BYTES } from '../packages/studio/src/recorder.js';

const here = path.dirname(fileURLToPath(import.meta.url));

async function loadProgram() {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/studio/program.js')],
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    plugins: [{
      name: 'ui-kit',
      setup(b) {
        b.onResolve({ filter: /^@rutba\/office-ui$/ }, () => ({ path: 'ui-kit', namespace: 'stub' }));
        b.onLoad({ filter: /.*/, namespace: 'stub' }, () => ({ contents: "export { t } from './messages.js';", resolveDir: path.join(here, '../packages/office-ui/src'), loader: 'js' }));
      },
    }],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
}

test('a good recording is never said to have given nothing, however few its frames', () => {
  // [frames a second, when its first piece came, how big it was]
  const good = [
    ['WebM', 30, 1016, 900], ['WebM', 15, 1022, 900], ['WebM', 6, 1022, 900], ['WebM', 1, 1504, 900], ['WebM 1080p', 30, 3888, 1],
    ['MP4', 60, 1440, 1221], ['MP4', 30, 1081, 1221], ['MP4', 15, 1977, 1221], ['MP4', 6, 2999, 1221], ['MP4', 3, 7500, 1221],
    ['MP4', 2, 12000, 1221], ['MP4', 1, 25555, 1221], ['MP4 1080p', 30, 1319, 36],
  ];
  for (const [kind, fps, first, size] of good) {
    let bytes = 0;
    for (let ms = 0; ms <= 120_000; ms += 250) {
      // A piece of a byte is followed by a whole one a second later.
      if (ms >= first) bytes = size;
      if (ms >= first + 1200) bytes = Math.max(size, 5000);
      assert.equal(nothingYet({ ms, bytes, frames: Math.floor((ms / 1000) * fps) }), false, `${kind} at ${fps} frames a second, ${ms} ms in`);
    }
  }
});

test('one that gives nothing is told ten seconds in, and later only where few frames were drawn', () => {
  const toldAt = (fps) => { for (let ms = 0; ms <= 120_000; ms += 250) if (nothingYet({ ms, bytes: 0, frames: Math.floor((ms / 1000) * fps) })) return ms; return null; };
  assert.equal(toldAt(0), 10_000, 'no frame drawn at all');
  assert.equal(toldAt(60), 10_000);
  assert.equal(toldAt(30), 10_000);
  assert.equal(toldAt(15), 10_000);
  assert.equal(toldAt(6), 25_000);
  assert.equal(toldAt(3), 40_000);
  assert.equal(toldAt(1), 40_000);
});

test('sound alone is judged by the time, and a byte or two is still nothing', () => {
  assert.equal(nothingYet({ ms: 9999, bytes: 0 }), false);
  assert.equal(nothingYet({ ms: 10_000, bytes: 0 }), true);
  assert.equal(nothingYet({ ms: 10_000, bytes: LEAST_BYTES - 1 }), true);
  assert.equal(nothingYet({ ms: 10_000, bytes: LEAST_BYTES }), false);
});

test('a source on its own that shows one still picture is not a fault: only frames that came and were not kept are', () => {
  assert.equal(nothingYet({ ms: 600_000, bytes: 0, frames: 0, still: true }), false);
  assert.equal(nothingYet({ ms: 600_000, bytes: 0, frames: 1, still: true }), false);
  assert.equal(nothingYet({ ms: 10_000, bytes: 0, frames: NOTHING_YET.frames, still: true }), true);
  assert.equal(nothingYet({ ms: 9000, bytes: 0, frames: 500, still: true }), false);
});

/** A recorder told what to do and nothing more; `gives` hands it a piece. */
class FakeRecorder {
  constructor(stream) { this.stream = stream; this.state = 'inactive'; this.calls = []; this.heard = {}; }
  addEventListener(name, fn) { this.heard[name] = fn; }
  start(every) { this.state = 'recording'; this.calls.push(`start ${every}`); }
  pause() { this.state = 'paused'; this.calls.push('pause'); }
  resume() { this.state = 'recording'; this.calls.push('resume'); }
  stop() { this.state = 'inactive'; this.calls.push('stop'); this.heard.stop?.(); }
  gives(size) { this.ondataavailable({ data: new Blob([new Uint8Array(size)]) }); }
}

/** A Program recording its takes through stand-in recorders, on a clock the test turns. */
async function recordingTakes(t, frames) {
  const { Program } = await loadProgram();
  let now = 1000;
  t.mock.method(performance, 'now', () => now);
  const p = Object.create(Program.prototype);
  p.frames = 0;
  const track = { stats: { deliveredFrames: 40 } };
  const recs = frames.map((has) => new FakeRecorder({ getVideoTracks: () => (has ? [track] : []) }));
  await p.record({ shell: { fs: { append: async () => {} } }, takes: recs.map((rec, i) => ({ rec, path: `D:/films/${i}.webm`, role: i ? 'voice' : 'camera' })) });
  return { p, recs, track, pass: (ms, drawn = 0) => { now += ms; p.frames += drawn; track.stats.deliveredFrames += drawn; } };
}

test('the sources kept on their own: told once none of them gave anything, taken back when one does, and none is touched', async (t) => {
  const { p, recs, pass } = await recordingTakes(t, [true, false]);
  assert.equal(p.nothingYet, false, 'as it begins');
  pass(9000, 270);
  assert.equal(p.nothingYet, false, 'nine seconds in');
  pass(1500, 45);
  assert.equal(p.nothingYet, true);
  recs[1].gives(1);
  assert.equal(p.nothingYet, true, 'a byte is not a recording');
  recs[1].gives(400);
  assert.equal(p.nothingYet, false, 'the voice came after all');
  assert.deepEqual(recs.map((r) => r.calls.join()), ['start 1000', 'start 1000'], 'nothing was stopped by it');
});

test('the frames a source gave before Record are not counted as recorded', async (t) => {
  const { p, pass } = await recordingTakes(t, [true]);
  pass(20_000, 120);
  assert.equal(p.nothingYet, false, '120 since Record, 160 in all');
  pass(1000, 30);
  assert.equal(p.nothingYet, true);
});

test('a recording of the whole: the time and the frames of a pause are left out', async (t) => {
  const { p, recs, pass } = await recordingTakes(t, [true]);
  // The same recorder as the file of the whole, as an ordinary Record has it.
  const r = p.recording;
  r.main = r.side[0];
  r.side = [];
  pass(8000, 100);
  p.pause();
  pass(60_000, 1800);
  assert.equal(p.nothingYet, false, 'held: nothing is expected of it');
  p.resume();
  assert.equal(p.nothingYet, false, 'eight seconds recorded');
  pass(3000, 40);
  assert.equal(p.nothingYet, false, '140 frames in eleven seconds: an MP4 may still be waiting for its own');
  pass(1000, 20);
  assert.equal(p.nothingYet, true);
  recs[0].gives(1221);
  assert.equal(p.nothingYet, false);
  p.recording = null;
  assert.equal(p.nothingYet, false, 'nothing is running');
});
