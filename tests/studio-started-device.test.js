// A camera or microphone nobody chose is kept with its source from its first
// start (B191): by the id and name of the one that started, which need not be
// the first the computer lists, and with the same capture going on. The
// window's media module is bundled for Node, its devices stand-ins.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { addItem, emptyStack, normaliseStack } from '../packages/studio/src/stack.js';
import { cleanSetup, emptyHistory, historyMap, historyPush, historyUndo, keepDevice, rematch } from '../packages/studio/src/setup.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const built = esbuild.build({
  entryPoints: [path.join(here, '../apps/desktop/renderer/studio/media.js')],
  bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent', loader: { '.js': 'jsx' }, jsx: 'automatic', external: ['react', 'react-dom'],
  outfile: 'media.mjs',
});
const media = built.then((out) => import(`data:text/javascript;base64,${Buffer.from(out.outputFiles.find((f) => f.path.endsWith('.mjs')).text.replace(/from "(react[^"]*)"/g, (m, n) => `from "${import.meta.resolve(n)}"`)).toString('base64')}`));

const CAMERAS = [
  { kind: 'videoinput', deviceId: 'cam-ir', label: 'Integrated IR Camera', groupId: 'g1' },
  { kind: 'videoinput', deviceId: 'cam-hd', label: 'Integrated Camera', groupId: 'g1' },
];
const MICS = [
  { kind: 'audioinput', deviceId: 'default', label: 'Default - Desk Microphone', groupId: 'g3' },
  { kind: 'audioinput', deviceId: 'mic-array', label: 'Microphone Array', groupId: 'g2' },
  { kind: 'audioinput', deviceId: 'mic-desk', label: 'Desk Microphone', groupId: 'g3' },
];

/** The browser's devices, stood in for: a camera with none chosen is the second, a microphone the computer's default. */
function browser({ list = [...CAMERAS, ...MICS] } = {}) {
  const asked = [];
  const stopped = [];
  const stream = (kind, d) => {
    const track = { kind, label: d.label, readyState: 'live', getSettings: () => ({ deviceId: d.deviceId, groupId: d.groupId }), addEventListener() {}, stop() { this.readyState = 'ended'; stopped.push(d.deviceId); } };
    return { active: true, getTracks: () => [track], getVideoTracks: () => (kind === 'video' ? [track] : []), getAudioTracks: () => (kind === 'audio' ? [track] : []) };
  };
  const node = () => ({ connect() {}, disconnect() {}, gain: { value: 1 }, offset: {}, start() {}, stream: null });
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { mediaDevices: {
    enumerateDevices: async () => list,
    getUserMedia: async ({ video, audio }) => {
      const want = (video || audio)?.deviceId?.exact || '';
      asked.push(`${video ? 'camera' : 'mic'}:${want}`);
      return video ? stream('video', list.find((d) => d.deviceId === (want || 'cam-hd'))) : stream('audio', list.find((d) => d.deviceId === (want || 'default')));
    },
  } } });
  globalThis.MediaStream = class { constructor(tracks) { this.tracks = tracks; } };
  globalThis.document = { getElementById: () => null, createElement: () => ({ style: {}, appendChild() {}, setAttribute() {}, addEventListener() {}, play: async () => {}, remove() {}, videoWidth: 640, videoHeight: 480, getContext: () => ({ drawImage() {} }) }), body: { append() {}, appendChild() {} } };
  globalThis.window = { AudioContext: class { constructor() { this.state = 'running'; } createGain() { return node(); } createAnalyser() { return node(); } createConstantSource() { return node(); } createMediaStreamDestination() { return node(); } createMediaStreamSource() { return node(); } } };
  return { asked, stopped };
}

const settled = async () => { for (let i = 0; i < 20; i++) await new Promise((r) => { setImmediate(r); }); };
const shell = { on: () => () => {}, capture: {}, fs: {} };

function stackOf() {
  const s = addItem(emptyStack(), { kind: 'camera', ref: '', name: '', on: true, live: true }).stack;
  return normaliseStack({ ...s, sounds: [{ id: 'mic-1', kind: 'mic', ref: '', name: '', live: true, muted: false, gain: 1 }] });
}

test('the camera and microphone that start are the ones kept, not the first in the list, and neither is opened again', async () => {
  const { StudioMedia } = await media;
  const seen = browser();
  let stack = stackOf();
  const told = [];
  const m = new StudioMedia({ shell, onStarted: (d) => { told.push(d); stack = keepDevice(stack, d); } });
  m.sync(stack, []);
  await m.syncSounds(stack);
  await settled();
  assert.deepEqual([stack.items[0].ref, stack.items[0].name], ['cam-hd', 'Integrated Camera']);
  assert.deepEqual([stack.sounds[0].ref, stack.sounds[0].name], ['mic-desk', 'Desk Microphone']);
  assert.equal(told.length, 2);
  assert.equal(m.stateOf(stack.items[0]), 'live');
  assert.ok(m.drawable(stack.items[0]));

  // The stack with the device's own id is the same source: nothing is closed, and nothing opened.
  m.sync(stack, []);
  await m.syncSounds(stack);
  await settled();
  assert.deepEqual(seen.asked, ['camera:', 'mic:']);
  assert.deepEqual(seen.stopped, []);
  assert.equal(m.soundState('mic-1'), 'live');

  // A new size opens it again by its own id, and it is still the one capture.
  m.sync(stack, [], { size: 720 });
  await settled();
  m.sync(stack, [], { size: 720 });
  await settled();
  assert.deepEqual(seen.asked, ['camera:', 'mic:', 'camera:cam-hd']);
  assert.equal(m.captures.size, 1);

  // Switched off, its last picture stands in.
  m.sync({ ...stack, items: stack.items.map((it) => ({ ...it, live: false })) }, []);
  assert.equal(m.stateOf(stack.items[0]), 'stopped');
  m.dispose();
});

test('a camera let go under its first key leaves its last picture to the source it was kept with', async () => {
  const { StudioMedia } = await media;
  browser();
  let stack = stackOf();
  const m = new StudioMedia({ shell, onStarted: (d) => { stack = keepDevice(stack, d); } });
  m.sync(stack, []);
  await settled();
  m.sync({ ...stack, items: [{ ...stack.items[0], live: false }] }, []);
  assert.equal(m.stateOf(stack.items[0]), 'stopped');
  m.dispose();
});

test('one device chosen by the person is not told of, and a device that cannot be named is not guessed', async () => {
  const { StudioMedia, startedDevice } = await media;
  browser();
  const told = [];
  const stack = keepDevice(stackOf(), { kind: 'camera', id: 'cam-ir', name: 'Integrated IR Camera' });
  const m = new StudioMedia({ shell, onStarted: (d) => told.push(d) });
  m.sync(stack, []);
  await settled();
  assert.deepEqual(told, []);
  m.dispose();
  const track = { label: 'Something else', getSettings: () => ({ deviceId: 'default' }) };
  assert.equal(startedDevice('mic', track, { mics: [{ id: 'a', name: 'One', group: 'g' }, { id: 'b', name: 'Two', group: 'g' }] }), null);
});

test('the kept device is found again however the list is ordered, and what Undo goes back to has it too', () => {
  const d = { kind: 'camera', id: 'cam-hd', name: 'Integrated Camera' };
  const before = stackOf();
  const doc = { ...cleanSetup({ name: 'New session' }), stack: keepDevice(before, d) };
  const cameras = [{ id: 'usb', name: 'USB' }, { id: 'cam-hd', name: 'Integrated Camera' }];
  assert.equal(rematch(doc, [], { cameras, mics: [{ id: 'x', name: 'X' }] }).setup.stack.items[0].ref, 'cam-hd');
  // Windows gave it a new id: its name finds it.
  assert.equal(rematch(doc, [], { cameras: [cameras[0], { id: 'new', name: 'Integrated Camera' }], mics: [{ id: 'x', name: 'X' }] }).setup.stack.items[0].ref, 'new');
  const history = historyMap(historyPush(emptyHistory(), before), (s) => keepDevice(s, d));
  assert.equal(historyUndo(history, doc.stack).stack.items[0].ref, 'cam-hd');
  // Nothing to fill in is the same stack, so nothing is written for it.
  assert.equal(keepDevice(doc.stack, { ...d, id: 'usb' }), doc.stack);
  assert.equal(keepDevice(before, { kind: 'mic', id: 'x', name: 'X', sound: 'mic-9' }), before);
});
