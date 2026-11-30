// Export says which step it is at, and a step that never ends is a stall
// that names it, with a code a script can read (B85, S30). A relative path
// goes under the project's folder (B97).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { withDeadline, chooseVideo, chooseAudio, encodeMovie } from '@rutba/media/export';
import { runStep, exportEnding, exportTarget, folderOf, EXIT_CODES, EXPORT_CODES } from '../apps/desktop/renderer/apps/video/export-steps.js';
import { asEnglish } from './label-english.js';

const never = () => new Promise(() => {});

test('withDeadline answers the work, or a stall naming what it waited on', async () => {
  assert.equal(await withDeadline(Promise.resolve(7), 50, 'x'), 7);
  await assert.rejects(withDeadline(never(), 5, 'sound mixer'), (err) => err.stalled === true && err.what === 'sound mixer' && /sound mixer/.test(err.message));
});

test('a machine that never says whether it has an encoder is a stall, not a wait for ever', async () => {
  const Encoder = { isConfigSupported: never };
  await assert.rejects(chooseVideo({ width: 640, height: 360, Encoder, askMs: 5 }), (err) => err.stalled && err.what === 'video encoder check');
  await assert.rejects(chooseAudio({ Encoder, askMs: 5 }), (err) => err.stalled && err.what === 'sound encoder check');
  // One that answers "no" is still no encoder, as before.
  assert.equal(await chooseVideo({ width: 640, height: 360, Encoder: { isConfigSupported: async () => ({ supported: false }) } }), null);
});

test('no encoder at all ends with the code NO_ENCODER, the step said first', async () => {
  const steps = [];
  const err = await encodeMovie({
    sink: { write() {}, patch() {} }, width: 64, height: 36, duration: 1, paint: () => null,
    VideoEncoderCtor: { isConfigSupported: async () => ({ supported: false }) },
    onStep: (s) => steps.push(s),
  }).catch((e) => e);
  assert.equal(err.code, 'NO_ENCODER');
  assert.deepEqual(steps, ['encoder']);
  assert.equal(exportEnding(err, 'encoder').exit, EXIT_CODES.NO_ENCODER);
});

test('runStep says the step with its count, and a step past its deadline stalls with its name', async () => {
  const said = [];
  const out = await runStep('sources', async () => 'read', { onStep: (s, d) => said.push([s, d]), detail: { at: 2, of: 5 } });
  assert.equal(out, 'read');
  assert.deepEqual(said, [['sources', { at: 2, of: 5 }]]);
  await assert.rejects(runStep('sources', never, { ms: 5 }), (err) => err.stalled && err.what === 'source reader');
  await assert.rejects(runStep('mix', never, { ms: 5 }), (err) => err.what === 'sound mixer');
  // Frames have the encoder's own watch: no deadline of a step's.
  assert.equal(await runStep('frames', async () => 1), 1);
});

test('every ending has a code and an exit code a script can read', () => {
  const stall = Object.assign(new Error('the source reader sent nothing for 180 seconds'), { stalled: true, what: 'source reader' });
  assert.deepEqual(exportEnding(stall, 'sources'), { code: 'STALLED', step: 'sources', reason: stall.message, exit: 3 });
  assert.equal(exportEnding(new DOMException('Export cancelled', 'AbortError')).code, EXPORT_CODES.CANCELLED);
  assert.equal(exportEnding(Object.assign(new Error('x'), { code: 'no-picture' })).exit, EXIT_CODES.NO_PICTURE);
  assert.equal(exportEnding(new Error('disk full')).exit, EXIT_CODES.FAILED);
  assert.equal(exportEnding(null, 'keep').exit, 0);
  assert.equal(new Set(Object.values(EXIT_CODES)).size, Object.keys(EXIT_CODES).length);
});

test('a relative path goes under the folder given; a whole one is kept (B97)', () => {
  assert.equal(exportTarget('out\\film.mp4', 'D:\\videos\\howto'), 'D:\\videos\\howto\\out\\film.mp4');
  assert.equal(exportTarget('../film.mp4', 'D:\\videos\\howto'), 'D:\\videos\\film.mp4');
  assert.equal(exportTarget('./film.mp4', '/home/sam/films'), '/home/sam/films/film.mp4');
  assert.equal(exportTarget('C:/x/film.mp4', 'D:\\videos'), 'C:/x/film.mp4');
  assert.equal(exportTarget('\\\\server\\share\\film.mp4', null), '\\\\server\\share\\film.mp4');
  assert.throws(() => exportTarget('film.mp4', null), (err) => err.code === 'BAD_INPUT');
  assert.throws(() => exportTarget('  ', 'D:\\x'), (err) => err.code === 'BAD_INPUT');
  assert.equal(folderOf('D:\\videos\\howto\\film.rvid'), 'D:\\videos\\howto');
});

test('the box names each step before the first frame, not "Starting the encoder" for all of them', () => {
  const src = asEnglish(fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/export.js', import.meta.url), 'utf8'));
  for (const words of ['Reading the pictures…', 'Mixing the sound…', 'Encoding the sound…', 'Moving the film into place…']) assert.ok(src.includes(words), words);
  assert.match(src, /stepLine \|\| t\('Starting the encoder…'\)/);
  const index = fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/index.js', import.meta.url), 'utf8');
  assert.match(index, /data-export-error=/);
  assert.match(index, /exportTarget\(target, path \? folderOf\(path\) : null\)/);
});
