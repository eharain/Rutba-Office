// A voice on a computer without Microsoft's Visual C++ runtime (B270): what
// the speech engine's native files ask Windows for is read from the files, and
// looked for before a voice is offered. The files here are made by the test:
// just enough of a Windows program file to hold the names it asks for. This
// computer's own System32 is never looked in, so the answer is the same on
// one that has the runtime.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { importsOf, isRuntimeFile, runtimeMissing, runtimeNeeds, windowsLooksIn } from '../apps/desktop/main/native-needs.js';
import { loadEngine, NEEDS_RUNTIME } from '../apps/desktop/main/engine-host.js';
import { closeAddonsFolder } from '../packages/office-shell/src/electron/pack-resolve.js';
import KEYS from '../packages/office-ui/src/catalogues/keys.js';
import { CONTRACT_FILE } from '../tools/make-addon-vectors.mjs';
import { removeTree } from '../packages/office-shell/src/electron/remove-tree.js';

const contract = JSON.parse(fs.readFileSync(CONTRACT_FILE, 'utf8'));
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-native-needs-'));
const addonsDir = path.join(tmp, 'addons');
fs.mkdirSync(addonsDir, { recursive: true });
closeAddonsFolder(addonsDir);
test.after(() => removeTree(tmp));

/** A 64-bit Windows program file that asks for the libraries named: one section, mapped at 0x1000 from 0x400. */
function programFile(names) {
  const b = Buffer.alloc(0x1400);
  b.write('MZ', 0, 'latin1');
  b.writeUInt32LE(0x80, 0x3c);
  b.write('PE\0\0', 0x80, 'latin1');
  b.writeUInt16LE(0x8664, 0x84);
  b.writeUInt16LE(1, 0x86);
  b.writeUInt16LE(240, 0x94);
  const optional = 0x98;
  b.writeUInt16LE(0x20b, optional);
  b.writeUInt32LE(0x1000, optional + 120);
  const section = optional + 240;
  b.writeUInt32LE(0x1000, section + 12);
  b.writeUInt32LE(0x1000, section + 16);
  b.writeUInt32LE(0x400, section + 20);
  let text = 0x800;
  names.forEach((name, i) => {
    b.writeUInt32LE(0x1000 + text - 0x400, 0x400 + i * 20 + 12);
    text += b.write(`${name}\0`, text, 'latin1');
  });
  return b;
}

const FOUR = ['MSVCP140.dll', 'MSVCP140_1.dll', 'VCRUNTIME140.dll', 'VCRUNTIME140_1.dll'];
const BIN = 'node_modules/onnxruntime-node/bin/napi-v3/win32/x64';
let n = 0;
/** An engine as the pack is laid out, whose `say` fails with the message given, or speaks. */
function engineWith({ native = { 'binding.node': ['onnxruntime.dll', 'KERNEL32.dll', 'MSVCP140.dll', 'VCRUNTIME140.dll', 'VCRUNTIME140_1.dll'], 'onnxruntime.dll': ['KERNEL32.dll', ...FOUR] } } = {}) {
  const dir = path.join(addonsDir, `e${(n += 1)}`);
  const bin = path.join(dir, ...BIN.split('/'));
  fs.mkdirSync(bin, { recursive: true });
  fs.writeFileSync(path.join(dir, 'main.mjs'), `export function register() { return { speech: { voices: async () => [{ id: 'voice-a' }], cancel: async () => ({}), status: async () => ({}),
    say: async () => { if (globalThis.__refuse) throw new Error(globalThis.__refuse); return { samples: new Float32Array(3), rate: 24000 }; } } }; }`);
  for (const [name, asks] of Object.entries(native)) fs.writeFileSync(path.join(bin, name), programFile(asks));
  const files = Object.fromEntries(['main.mjs', ...Object.keys(native).map((f) => `${BIN}/${f}`)].map((f) => [f, { size: 1, sha512: 'x' }]));
  const engine = { id: 'speech-engine', kind: 'engine', dir, manifest: { id: 'speech-engine', name: 'Test engine', kind: 'engine', main: 'main.mjs', files } };
  return { bin, dir, files: Object.keys(files), registry: { list: () => [engine], find: () => engine, engine: () => engine } };
}
const emptyFolder = () => fs.mkdtempSync(path.join(tmp, 'windows-'));

test('the libraries a program file asks for are read from it', () => {
  const file = path.join(tmp, 'a.node');
  fs.writeFileSync(file, programFile(['KERNEL32.dll', 'MSVCP140.dll']));
  assert.deepEqual(importsOf(file), ['KERNEL32.dll', 'MSVCP140.dll']);
  fs.writeFileSync(file, 'not a program at all, only words that go on for longer than its head would');
  assert.throws(() => importsOf(file), /not a Windows program file/);
});

test('only the Visual C++ runtime counts, not what is part of Windows', () => {
  assert.deepEqual([...FOUR, 'concrt140.dll'].map(isRuntimeFile), [true, true, true, true, true]);
  assert.deepEqual(['msvcp_win.dll', 'KERNEL32.dll', 'api-ms-win-crt-heap-l1-1-0.dll', 'onnxruntime.dll', 'msvcrt.dll'].map(isRuntimeFile), [false, false, false, false, false]);
});

test('the runtime is found beside the engine or in Windows, and named when it is in neither', () => {
  const e = engineWith();
  const needs = runtimeNeeds(e.dir, e.files);
  const windows = emptyFolder();
  assert.deepEqual(runtimeMissing(needs, [windows]).sort(), FOUR);
  for (const f of FOUR.slice(1)) fs.writeFileSync(path.join(windows, f), '');
  assert.deepEqual(runtimeMissing(needs, [windows]), ['MSVCP140.dll'], 'one of the four is enough to stop it');
  for (const f of FOUR) fs.writeFileSync(path.join(e.bin, f), '');
  assert.deepEqual(runtimeMissing(needs, [emptyFolder()]), [], 'beside the engine, Windows needs none');
});

test('Windows looks in its own folders and those of the PATH that are on a drive', () => {
  const looked = windowsLooksIn({ SystemRoot: 'C:\\Windows', Path: 'D:\\tools;\\\\server\\share;relative' });
  assert.ok(looked.includes(path.join('C:\\Windows', 'System32')));
  if (process.platform === 'win32') assert.deepEqual(looked.slice(3), ['D:\\tools']);
});

test('without the runtime no added voice is offered, and what is missing is said; installed, they speak with no restart', { skip: process.platform !== 'win32' && 'the speech engine is for Windows' }, async () => {
  const windows = emptyFolder();
  const logged = [];
  const r = await loadEngine({ registry: engineWith().registry, contract, libraries: () => [windows], log: (l) => logged.push(l) });
  assert.deepEqual([r.problem, r.runtime], [NEEDS_RUNTIME, true]);
  const { speech } = r.namespaces;
  await assert.rejects(speech.voices(), { message: NEEDS_RUNTIME });
  await assert.rejects(speech.say({ text: 'Hello', voice: 'voice-a' }), { message: NEEDS_RUNTIME });
  assert.equal(logged.length, 1, 'the files are named once in the log');
  for (const f of FOUR) assert.ok(logged[0].includes(f));
  for (const f of FOUR) fs.writeFileSync(path.join(windows, f), '');
  assert.deepEqual([r.problem, r.runtime], [null, false]);
  assert.deepEqual(await speech.voices(), [{ id: 'voice-a' }]);
  assert.ok((await speech.say({ text: 'Hello', voice: 'voice-a' })).samples.length);
});

test('any other reason a voice does not load keeps its own words', { skip: process.platform !== 'win32' && 'the speech engine is for Windows' }, async () => {
  const windows = emptyFolder();
  for (const f of FOUR) fs.writeFileSync(path.join(windows, f), '');
  const r = await loadEngine({ registry: engineWith().registry, contract, libraries: () => [windows], log: () => {} });
  const { say, voices } = r.namespaces.speech;
  try {
    for (const words of ['The specified module could not be found.\r\nC:\\addons\\onnxruntime_binding.node', 'the voice voice-a is not added']) {
      globalThis.__refuse = words;
      await assert.rejects(say({ text: 'Hello', voice: 'voice-a' }), { message: words });
      assert.deepEqual([r.problem, r.runtime], [null, false]);
      assert.deepEqual(await voices(), [{ id: 'voice-a' }]);
    }
  } finally {
    globalThis.__refuse = null;
  }
});

test('the message is a label, and the windows know it by its English when it is shown in another language', () => {
  assert.ok(Object.values(KEYS).includes(NEEDS_RUNTIME));
  const note = fs.readFileSync(new URL('../apps/desktop/renderer/read-aloud/runtime-note.js', import.meta.url), 'utf8');
  const label = /NEEDS_RUNTIME = msg\('([^']+)'\)/.exec(note)?.[1];
  assert.equal(KEYS[label] ?? label, NEEDS_RUNTIME);
  assert.ok(note.includes('err?.original'));
});
