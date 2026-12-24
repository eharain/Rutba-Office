// A camera that stops while the studio shows it (B234): one that goes, as a
// camera does when a Remote Desktop session closes or its driver starts again,
// and one that is there and sends no more pictures. Its button said On and the
// picture stayed black until it was put Off and On. The window's media module
// is bundled for Node, its camera a stand-in.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { addItem, emptyStack } from '../packages/studio/src/stack.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const built = esbuild.build({
  entryPoints: [path.join(here, '../apps/desktop/renderer/studio/media.js')],
  bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent', loader: { '.js': 'jsx' }, jsx: 'automatic', external: ['react', 'react-dom'],
  outfile: 'media.mjs',
});
const media = built.then((out) => import(`data:text/javascript;base64,${Buffer.from(out.outputFiles.find((f) => f.path.endsWith('.mjs')).text.replace(/from "(react[^"]*)"/g, (m, n) => `from "${import.meta.resolve(n)}"`)).toString('base64')}`));

let clock = 1000;
Object.defineProperty(globalThis, 'performance', { configurable: true, value: { now: () => clock } });

/** A computer with one camera; `tracks` are those it has given, the last one the open one. */
function computer() {
  const tracks = [];
  const give = () => {
    const heard = {};
    const track = {
      kind: 'video', label: 'Camera', readyState: 'live', getSettings: () => ({ deviceId: 'cam-1' }), stop() { this.readyState = 'ended'; },
      addEventListener(name, fn) { (heard[name] ||= []).push(fn); }, says(name) { for (const fn of heard[name] || []) fn(); },
      goes() { this.readyState = 'ended'; this.says('ended'); },
    };
    tracks.push(track);
    return { get active() { return track.readyState === 'live'; }, getTracks: () => [track], getVideoTracks: () => [track], getAudioTracks: () => [] };
  };
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { mediaDevices: {
    enumerateDevices: async () => [{ kind: 'videoinput', deviceId: 'cam-1', label: 'Camera', groupId: 'g' }],
    getUserMedia: async () => give(),
  } } });
  globalThis.document = { getElementById: () => null, createElement: (tag) => ({ tag, style: {}, appendChild() {}, setAttribute() {}, addEventListener() {}, play: async () => {}, remove() {}, videoWidth: 640, videoHeight: 480, getContext: () => ({ drawImage() {} }) }), body: { appendChild() {} } };
  return tracks;
}
const settled = async () => { for (let i = 0; i < 20; i++) await new Promise((r) => { setImmediate(r); }); };
const OPTS = { fps: 30, size: 1080 };

async function showing() {
  const { StudioMedia } = await media;
  const tracks = computer();
  const { stack } = addItem(emptyStack(), { kind: 'camera', ref: 'cam-1', name: 'Camera', on: true, live: true });
  const m = new StudioMedia({ shell: { on: () => () => {}, capture: {}, fs: {} } });
  m.sync(stack, [], OPTS);
  await settled();
  const later = async (ms) => { clock += ms; m.revive(stack, OPTS); await settled(); };
  return { m, tracks, stack, cam: stack.items[0], later };
}

test('a camera that goes is opened again, and its last picture is drawn until it is back', async () => {
  const { m, tracks, cam, later } = await showing();
  assert.equal(m.drawable(cam).tag, 'video');
  await later(90_000);
  tracks[0].goes();
  assert.equal(m.drawable(cam).tag, 'canvas', 'not the video, which is black once its camera has gone');
  assert.equal(m.stateOf(cam), 'error', 'and the row says so meanwhile');
  await later(30);
  assert.equal(tracks.length, 2, 'asked for again at the next frame');
  assert.equal(m.stateOf(cam), 'live');
  assert.equal(m.drawable(cam).tag, 'video');
  m.dispose();
});

test('a camera that goes again as soon as it is back is waited for longer each time, and never given up', async () => {
  const { m, tracks, later } = await showing();
  await later(90_000);
  const gone = async () => { const n = tracks.length; tracks.at(-1).goes(); let waited = 0; while (tracks.length === n && waited < 60_000) { await later(500); waited += 500; } return waited; };
  const waits = [];
  for (let i = 0; i < 8; i++) waits.push(await gone());
  assert.ok(waits[0] <= 500 && waits[1] > 2000 && waits[2] > waits[1], JSON.stringify(waits));
  assert.ok(waits.every((w) => w <= 20_500), JSON.stringify(waits));
  m.dispose();
});

test('a camera that sends no more pictures is opened again after three seconds', async () => {
  const { m, tracks, cam, later } = await showing();
  await later(90_000);
  tracks[0].says('mute');
  await later(2000);
  assert.equal(tracks.length, 1, 'a short gap is waited out');
  await later(1500);
  assert.equal(tracks.length, 2);
  assert.equal(tracks[0].readyState, 'ended', 'the old one is let go');
  assert.equal(m.stateOf(cam), 'live');
  m.dispose();
});

test('a camera that sends pictures again by itself is left alone, and one that never does is not opened for ever', async () => {
  const { m, tracks, later } = await showing();
  tracks[0].says('mute');
  await later(1000);
  tracks[0].says('unmute');
  await later(20_000);
  assert.equal(tracks.length, 1);
  for (let i = 0; i < 20; i++) { tracks.at(-1).says('mute'); await later(21_000); }
  assert.equal(tracks.length, 6, 'five times more');
  m.dispose();
});
