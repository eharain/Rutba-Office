// A title's lines read again every so many minutes while live (S83): off
// until it is asked for, counted from the end of the last reading, never over
// another line, never with nobody to hear it, stopped by End broadcast, and
// the microphone lowered while it speaks. The renderer modules are bundled
// for Node, the browser's sound a stand-in.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { normaliseSpoken, AGAIN_MAX } from '../packages/studio/src/spoken.js';
import { addItem, emptyStack, updateItem, normaliseStack } from '../packages/studio/src/stack.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const studio = path.join(here, '../apps/desktop/renderer/studio');
const load = async (contents) => {
  const out = await esbuild.build({
    stdin: { contents, resolveDir: studio, loader: 'js' }, outfile: 'm.mjs',
    bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent', loader: { '.js': 'jsx' }, jsx: 'automatic', external: ['react', 'react-dom'],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles.find((f) => f.path.endsWith('.mjs')).text.replace(/from "(react[^"]*)"/g, (m, n) => `from "${import.meta.resolve(n)}"`)).toString('base64')}`);
};
const modules = load("export * from './read-again.js'; export { StudioMedia } from './media.js';");

const MIN = 60000;
const title = (id, again, more = {}) => ({ id, kind: 'title', on: true, lines: 'One\nTwo', spoken: { ...normaliseSpoken({ again }), ...more } });
const settled = () => new Promise((r) => { setImmediate(r); });

/** The rules with a reading that goes on until it is let end. */
async function reader(fail = null) {
  const { ReadAgain } = await modules;
  const did = [];
  let done = null;
  const r = new ReadAgain({
    start: (id) => { did.push(`read ${id}`); return fail ? Promise.reject(new Error(fail)) : new Promise((ok) => { done = ok; }); },
    stop: () => { did.push('stop'); done?.(false); },
    lower: (on) => did.push(on ? 'lower' : 'back'),
    failed: (e) => did.push(`failed ${e.message}`),
  });
  const look = (now, items, { reading = null, sound = 'on' } = {}) => r.look({ now, items, reading, sound });
  return { r, did, look, finish: async () => { done?.(true); await settled(); } };
}

test('a title keeps the minutes it is read again after, and none is off', () => {
  assert.equal(normaliseSpoken({ again: 10 }).again, 10);
  for (const again of [undefined, 0, -5, 'soon', AGAIN_MAX + 1]) assert.equal('again' in normaliseSpoken({ again }), false, String(again));
  let { stack } = addItem(emptyStack(), { kind: 'title', text: 'T' });
  const { id } = stack.items.find((it) => it.kind === 'title');
  stack = updateItem(stack, id, { lines: 'A', spoken: { ...normaliseSpoken(), again: 5 } });
  const kept = normaliseStack(JSON.parse(JSON.stringify(stack))).items.find((it) => it.id === id);
  assert.equal(kept.spoken.again, 5, 'saved and opened again');
  assert.equal('again' in updateItem(stack, id, { spoken: { ...kept.spoken, again: undefined } }).items.find((it) => it.id === id).spoken, false);
});

test('nothing is read by itself until a title is given its minutes, and never one with no lines', async () => {
  const { look, did } = await reader();
  const items = [title('a', 0), { ...title('b', 2), lines: ' \n ' }, { id: 'cam', kind: 'camera', spoken: { again: 2 } }];
  for (let m = 0; m <= 300; m += 1) assert.equal(look(m * MIN, items), null);
  assert.deepEqual(did, []);
});

test('it is read once its minutes are up, then again counted from the end of that reading', async () => {
  const { look, did, finish } = await reader();
  const items = [title('a', 5)];
  look(0, items);
  assert.equal(look(5 * MIN - 1, items), null);
  assert.equal(look(5 * MIN, items), 'a');
  // The reading takes two minutes.
  for (let s = 0; s <= 120; s += 1) assert.equal(look(5 * MIN + s * 1000, items, { reading: 'a' }), null);
  await finish();
  assert.deepEqual(did, ['lower', 'read a', 'back']);
  assert.equal(look(12 * MIN - 1, items), null, 'five minutes from its end, not from its start');
  assert.equal(look(12 * MIN, items), 'a');
});

test('it waits while anything is being read, leaves a moment, and a reading by hand starts its count again', async () => {
  const { look } = await reader();
  const items = [title('a', 5), title('b', 60)];
  look(0, items);
  assert.equal(look(5 * MIN, items, { reading: 'typed' }), null, 'words being said by hand are never cut off');
  assert.equal(look(5 * MIN + 1000, items), null, 'nor followed at once');
  assert.equal(look(5 * MIN + 3000, items), 'a');
  const second = await reader();
  second.look(0, items);
  second.look(4 * MIN, items, { reading: 'a' });
  assert.equal(second.look(6 * MIN, items), null, 'read by hand at four minutes');
  assert.equal(second.look(9 * MIN, items), 'a');
});

test('with Sound not on, a voice waits for it; lines only shown do not', async () => {
  const { look } = await reader();
  look(0, [title('a', 5)]);
  assert.equal(look(6 * MIN, [title('a', 5)], { sound: 'music' }), null);
  assert.equal(look(7 * MIN, [title('a', 5)], { sound: 'on' }), 'a');
  const shown = await reader();
  shown.look(0, [title('a', 5, { play: false })]);
  assert.equal(shown.look(5 * MIN, [title('a', 5, { play: false })], { sound: 'off' }), 'a');
});

test('two due together are read one after the other, the one waiting longest first', async () => {
  const { look, finish } = await reader();
  const items = [title('a', 5), title('b', 3)];
  look(0, items);
  assert.equal(look(6 * MIN, items), 'b');
  assert.equal(look(6 * MIN + 1000, items), null);
  await finish();
  assert.equal(look(6 * MIN + 5000, items), 'a');
});

test('End broadcast stops a reading this began, puts the microphone back, and never stops one a person began', async () => {
  const one = await reader();
  one.look(0, [title('a', 5)]);
  one.look(5 * MIN, [title('a', 5)]);
  one.r.end();
  await settled();
  assert.deepEqual(one.did, ['lower', 'read a', 'back', 'stop']);
  const two = await reader();
  two.look(0, [title('a', 5)]);
  two.look(MIN, [title('a', 5)], { reading: 'a' });
  two.r.end();
  assert.deepEqual(two.did, []);
});

test('a reading that cannot be made says so once, and is tried again at its next time', async () => {
  const { look, did } = await reader('no voice');
  const items = [title('a', 5)];
  look(0, items);
  assert.equal(look(5 * MIN, items), 'a');
  await settled();
  look(5 * MIN + 1000, items);
  assert.equal(look(10 * MIN + 1000, items), 'a');
  await settled();
  assert.equal(did.filter((x) => x === 'failed no voice').length, 1);
  assert.equal(did.at(-1), 'back');
});

test('the microphones go to half while lowered, whatever is changed meanwhile, and come back to their own level', async () => {
  const { StudioMedia } = await modules;
  const node = () => { const gain = { value: 1, setTargetAtTime(v) { this.value = v; } }; return { gain, connect() {}, disconnect() {} }; };
  const m = Object.create(StudioMedia.prototype);
  const mic = { kind: 'mic', ref: '', gain: node() };
  const system = { kind: 'system', ref: '', gain: node() };
  Object.assign(m, { ctx: { currentTime: 0 }, sounds: new Map([['m', mic], ['s', system]]), audio() { return this.ctx; }, syncMusic: async () => {}, changed() {}, guests: { playing: false }, out: {} });
  const stack = (gain, muted = false) => ({ sound: 'on', sounds: [{ id: 'm', kind: 'mic', ref: '', live: true, gain, muted }, { id: 's', kind: 'system', ref: '', live: true, gain: 1, muted: false }] });
  await m.syncSounds(stack(0.8));
  assert.equal(mic.gain.gain.value, 0.8);
  m.lowerMics(true);
  assert.equal(mic.gain.gain.value, 0.4);
  assert.equal(system.gain.gain.value, 1, 'only microphones');
  await m.syncSounds(stack(0.6));
  assert.equal(mic.gain.gain.value, 0.3, 'moved by hand while lowered');
  await m.syncSounds(stack(0.6, true));
  assert.equal(mic.gain.gain.value, 0);
  await m.syncSounds(stack(0.6));
  m.lowerMics(false);
  assert.equal(mic.gain.gain.value, 0.6);
});
