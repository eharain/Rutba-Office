// The Recorder's Stop when the disk stopped taking the recording part way:
// what reached it is kept and said, nothing at all is an error, and each
// take's own count is its own (second review, 10 Nov 2026). The window's
// program module is bundled here with the UI kit's t() taken from its messages
// module alone, as the kit brings React with it: a label named by its key
// reads as its English.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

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
  const code = out.outputFiles[0].text;
  return import(`data:text/javascript;base64,${Buffer.from(code).toString('base64')}`);
}

/** A recorder already stopped, and its writer's answer. */
const partOf = (done, take = null) => ({
  rec: { state: 'inactive', stop() {} },
  stopped: Promise.resolve(),
  writer: { done: async () => done, written: done.written },
  take,
});
const takeOf = (role) => ({ role, path: `D:/films/${role}.webm`, contentType: 'video/webm', hasAudio: false, width: 1280, height: 720 });

function stopped(Program, { main = null, side = [] }) {
  const p = Object.create(Program.prototype);
  const parts = [...(main ? [main] : []), ...side];
  p.recording = { parts, main, side, clock: { elapsed: () => 12_000, paused: false }, path: main ? 'D:/films/program.webm' : null, heard: true, type: 'video/webm;codecs=vp9', soundOnly: false };
  return p.stop();
}

test('a disk that stopped part way: Stop keeps what was written and says why it ends there', async () => {
  const { Program } = await loadProgram();
  const r = await stopped(Program, { main: partOf({ written: 5_000_000, failed: new Error('There is not enough space on the disk.') }) });
  assert.equal(r.path, 'D:/films/program.webm');
  assert.equal(r.written, 5_000_000);
  assert.equal(r.seconds, 12);
  assert.equal(r.failed, 'There is not enough space on the disk.');
});

test('nothing written at all is an error, not an empty recording', async () => {
  const { Program } = await loadProgram();
  await assert.rejects(stopped(Program, { main: partOf({ written: 0, failed: new Error('Access is denied.') }) }), /could not be kept: Access is denied/);
});

test('a clean Stop says nothing failed', async () => {
  const { Program } = await loadProgram();
  const r = await stopped(Program, { main: partOf({ written: 900, failed: null }) });
  assert.equal(r.failed, null);
  assert.equal(r.written, 900);
});

test('takes kept on their own: each keeps its own count, one that failed and one that did not', async () => {
  const { Program } = await loadProgram();
  const r = await stopped(Program, { side: [partOf({ written: 0, failed: new Error('gone') }, takeOf('camera')), partOf({ written: 4200, failed: null }, takeOf('screen'))] });
  assert.deepEqual(r.takes.map((k) => [k.role, k.written, k.duration]), [['camera', 0, 12], ['screen', 4200, 12]]);
  assert.equal(r.failed, 'gone', 'and the failure is said');
});

test('a recorder that stopped as it should and gave nothing is an error, never a recording said to be saved', async () => {
  const { Program } = await loadProgram();
  await assert.rejects(stopped(Program, { main: partOf({ written: 0, failed: null }) }), /could not be kept: the video encoder gave no data/);
  await assert.rejects(stopped(Program, { side: [partOf({ written: 0, failed: null }, takeOf('camera')), partOf({ written: 0, failed: null }, takeOf('screen'))] }), /could not be kept/);
});

test('a file of a byte or two, too short for any player, is not a recording either', async () => {
  const { Program } = await loadProgram();
  for (const written of [1, 15]) await assert.rejects(stopped(Program, { main: partOf({ written, failed: null }) }), /could not be kept: the video encoder gave no data/);
  assert.equal((await stopped(Program, { main: partOf({ written: 16, failed: null }) })).failed, null);
});

test('the whole came out empty and a take beside it did not: the take is kept and the empty one is said', async () => {
  const { Program } = await loadProgram();
  const r = await stopped(Program, { main: partOf({ written: 0, failed: null }), side: [partOf({ written: 4200, failed: null }, takeOf('camera'))] });
  assert.deepEqual(r.takes.map((k) => [k.role, k.written]), [['camera', 4200]]);
  assert.equal(r.failed, 'the recorder did not answer in time');
});

test('one take that gave nothing beside one that did is not a failure of the recording', async () => {
  const { Program } = await loadProgram();
  const r = await stopped(Program, { side: [partOf({ written: 0, failed: null }, takeOf('camera')), partOf({ written: 4200, failed: null }, takeOf('screen'))] });
  assert.equal(r.failed, null);
});

/** A recorder that is told to stop and never says it has; `gives` is what it hands over later. */
const silentPart = (written, take = null) => {
  const pushed = [];
  const p = { rec: { state: 'recording', stop() { this.state = 'inactive'; } }, stopped: new Promise(() => {}), writer: { push: (b) => pushed.push(b), done: async () => ({ written, failed: null }), written }, take, pushed };
  p.rec.ondataavailable = (e) => p.writer.push(e.data);
  return p;
};
const stoppedSoon = async (Program, parts) => {
  Program.prototype.stopWithin = 40;
  let timer;
  const hung = new Promise((_, no) => { timer = setTimeout(() => no(new Error('Stop never answered')), 3000); });
  try { return await Promise.race([stopped(Program, parts), hung]); } finally { clearTimeout(timer); }
};

test('a recorder that never says it has stopped: Stop answers all the same, keeps what was written and says it may be cut short', async () => {
  const { Program } = await loadProgram();
  const main = silentPart(7_000_000);
  const r = await stoppedSoon(Program, { main });
  assert.equal(r.path, 'D:/films/program.webm');
  assert.equal(r.written, 7_000_000);
  assert.equal(r.failed, 'the recorder did not answer in time', 'and the window says so');
  assert.equal(main.rec.ondataavailable, null, 'nothing that comes later is written behind the finished file');
});

test('one take that never answers does not lose the others', async () => {
  const { Program } = await loadProgram();
  const good = partOf({ written: 4200, failed: null }, takeOf('screen'));
  good.rec.ondataavailable = () => {};
  const r = await stoppedSoon(Program, { side: [silentPart(100, takeOf('camera')), good] });
  assert.deepEqual(r.takes.map((k) => [k.role, k.written]), [['camera', 100], ['screen', 4200]]);
  assert.ok(r.failed);
  assert.ok(good.rec.ondataavailable, 'one that answered is left as it was');
});

test('a recorder that never answers and gave nothing is an error, not an empty recording', async () => {
  const { Program } = await loadProgram();
  await assert.rejects(stoppedSoon(Program, { main: silentPart(0) }), /could not be kept/);
});

test('a recording no player opens is kept and named, and one nobody can judge is not complained of', async () => {
  const { Program } = await loadProgram();
  const asked = [];
  const answers = new Map([['whole', false], ['screen', true], ['camera', false], ['voice', null]]);
  const part = (name, written, take) => ({ ...partOf({ written }, take), start: [name] });
  const run = (parts) => {
    const p = Object.create(Program.prototype);
    p.startPlays = async ([name], type) => { asked.push(type); return answers.get(name); };
    p.recording = { ...parts, parts: [...(parts.main ? [parts.main] : []), ...parts.side], clock: { elapsed: () => 9000, paused: false }, path: parts.main ? 'D:/films/program.webm' : null, heard: true, type: 'video/webm;codecs=vp9', soundOnly: false };
    return p.stop();
  };
  const r = await run({ main: part('whole', 5000), side: [part('screen', 5000, takeOf('screen')), part('camera', 5000, takeOf('camera')), part('voice', 5000, takeOf('voice'))] });
  assert.deepEqual(r.unplayable, ['D:/films/program.webm', 'D:/films/camera.webm']);
  assert.equal(r.written, 5000, 'the file is still there');
  assert.equal(r.failed, null);
  assert.deepEqual(asked, Array(4).fill('video/webm;codecs=vp9'));
  const fine = await run({ main: part('screen', 5000), side: [] });
  assert.deepEqual(fine.unplayable, []);
  const tiny = await run({ main: part('screen', 5000), side: [part('camera', 3, takeOf('camera'))] });
  assert.deepEqual(tiny.unplayable, [], 'nothing written is a fault of its own, said elsewhere');
});
