// Export in the window goes on from its last finished part (S30): a pass
// that stalls or is stopped after a part keeps its scratch file, the Export
// box says where it stopped, and the next go of the same film cuts the file
// back and goes on from there; another film, a fresh start asked for, or an
// encoder that writes another stream lets the part go. The shell cuts only
// its own scratch files back, and never makes one longer.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { encodeMovie, FILM_KEY_SECONDS, PART_SECONDS } from '../packages/media/src/export.js';
import { exportKey, unfinishedExport, forgetUnfinished, passFromParts } from '../apps/desktop/renderer/apps/video/export-parts.js';
import { readMp4 } from '../packages/media/src/mp4-read.js';
import { kit, framesIn, OTHER } from './fake-encoders.js';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

/** A shell with scratch files in memory: temp, append, patch, cut, stat, dropTemp. */
function fakeShell({ cut = true } = {}) {
  const files = new Map();
  let n = 0;
  const bytesOf = (p) => {
    const f = files.get(p);
    if (!f) throw new Error(`no scratch file ${p}`);
    return f;
  };
  const fsApi = {
    temp: async () => { const p = `scratch-${++n}.mp4`; files.set(p, { buf: new Uint8Array(0) }); return { path: p }; },
    append: async ({ path: p, bytes }) => {
      const f = bytesOf(p);
      const next = new Uint8Array(f.buf.length + bytes.length);
      next.set(f.buf);
      next.set(bytes, f.buf.length);
      f.buf = next;
      return { size: f.buf.length };
    },
    patch: async ({ path: p, offset, bytes }) => { bytesOf(p).buf.set(bytes, offset); return { size: bytesOf(p).buf.length }; },
    stat: async ({ path: p }) => ({ size: bytesOf(p).buf.length }),
    dropTemp: async ({ path: p }) => { files.delete(p); },
  };
  if (cut) {
    fsApi.cut = async ({ path: p, size }) => {
      const f = bytesOf(p);
      assert.ok(size <= f.buf.length, 'cut back, never out');
      f.buf = f.buf.slice(0, size);
      return { size };
    };
  }
  return { fs: fsApi, files };
}

const doc = { patches: [{ id: 'a', type: 'video', url: 'C:/films/take.mp4', timing: { start: 0, duration: 10 } }], options: { fps: 30 } };
const otherDoc = { ...doc, patches: [{ ...doc.patches[0], timing: { start: 0, duration: 9 } }] };
const expected = Array.from({ length: 300 }, (_, i) => Math.round(i * (1e6 / 30)));

/** One pass of a ten-second film, made in parts of two seconds. */
function pass(shell, { key = 'film-1', d = doc, encoders = kit(), stopAt = null, stallMs = 300, onResume = null, was = null } = {}) {
  const stop = new AbortController();
  return passFromParts(shell, {
    key, docKey: exportKey(d), of: 10, was, onResume,
    encode: ({ sink, resume, onPart }) => encodeMovie({
      sink, width: 640, height: 360, fps: 30, duration: 10, bitrate: 1e6,
      paint: (i) => { if (i === stopAt) stop.abort(); return {}; },
      signal: stop.signal, partSeconds: 2, resume, onPart, stallMs, ...encoders,
    }),
  });
}

test('the fingerprint is the same for the same film and another for another', () => {
  assert.equal(exportKey(doc), exportKey(JSON.parse(JSON.stringify(doc))));
  assert.notEqual(exportKey(doc), exportKey(otherDoc));
  assert.notEqual(exportKey({ a: 1 }), exportKey({ a: 2 }));
  const loop = {};
  loop.self = loop;
  assert.equal(exportKey(loop), null);
  assert.equal(exportKey(undefined), null);
});

test('a stall after a part keeps the file; the next go of the same film goes on from that part', async () => {
  const shell = fakeShell();
  await assert.rejects(pass(shell, { encoders: kit({ silentFrom: 200 }) }), (err) => err.stalled === true);
  assert.equal(shell.files.size, 1, 'the scratch file is kept');
  const [kept] = shell.files.keys();
  assert.deepEqual(unfinishedExport(doc), { at: 6, of: 10 });
  assert.equal(unfinishedExport(otherDoc), null, 'said only for this project');
  const said = [];
  const made = await pass(shell, { onResume: (p) => said.push(p) });
  assert.deepEqual(said, [{ at: 6, of: 10 }]);
  assert.equal(made.temp, kept, 'in the file it was writing');
  assert.equal(made.movie.resumedFrom, 6);
  assert.deepEqual(framesIn(shell.files.get(made.temp).buf).times, expected);
  // Made: nothing is kept to go on from any more.
  assert.equal(unfinishedExport(doc), null);
});

test('a stop after a part keeps it too; a stop before any part keeps nothing', async () => {
  const shell = fakeShell();
  await assert.rejects(pass(shell, { stopAt: 100 }), (err) => err.name === 'AbortError');
  assert.deepEqual(unfinishedExport(doc), { at: 2, of: 10 });
  await forgetUnfinished(shell);
  assert.equal(unfinishedExport(doc), null);
  assert.equal(shell.files.size, 0, 'let go of with its file');
  await assert.rejects(pass(shell, { stopAt: 30 }), (err) => err.name === 'AbortError');
  assert.equal(unfinishedExport(doc), null);
  assert.equal(shell.files.size, 0);
});

test('another film lets the part go and starts from the beginning', async () => {
  const shell = fakeShell();
  await assert.rejects(pass(shell, { stopAt: 130 }));
  const said = [];
  const made = await pass(shell, { key: 'film-2', d: otherDoc, onResume: (p) => said.push(p) });
  assert.deepEqual(said, []);
  assert.equal(made.movie.resumedFrom, null);
  assert.equal(shell.files.size, 1, 'the old file is gone');
  assert.equal(unfinishedExport(doc), null);
});

test('an encoder that writes another stream starts the film again in a new file', async () => {
  const shell = fakeShell();
  await assert.rejects(pass(shell, { stopAt: 130 }));
  const [old] = shell.files.keys();
  const said = [];
  const made = await pass(shell, { encoders: kit({ description: OTHER }), onResume: (p) => said.push(p) });
  assert.deepEqual(said, [{ at: 4, of: 10 }, null], 'going on said, then starting again said');
  assert.notEqual(made.temp, old);
  assert.equal(shell.files.has(old), false);
  assert.equal(made.movie.resumedFrom, null);
  assert.deepEqual(framesIn(shell.files.get(made.temp).buf).times, expected);
});

test('a stall on the part that went on keeps the part for the go after', async () => {
  const shell = fakeShell();
  await assert.rejects(pass(shell, { stopAt: 70 }));
  assert.deepEqual(unfinishedExport(doc), { at: 2, of: 10 });
  await assert.rejects(pass(shell, { encoders: kit({ silentFrom: 250 }) }), (err) => err.stalled === true);
  assert.deepEqual(unfinishedExport(doc), { at: 8, of: 10 }, 'the later part, made on the second go');
  const made = await pass(shell);
  assert.equal(made.movie.resumedFrom, 8);
  assert.deepEqual(framesIn(shell.files.get(made.temp).buf).times, expected);
});

test('a shell that cannot cut a file back starts again, and an earlier pass\'s file is let go of', async () => {
  const shell = fakeShell({ cut: false });
  await assert.rejects(pass(shell, { stopAt: 130 }));
  const made = await pass(shell);
  assert.equal(made.movie.resumedFrom, null);
  assert.equal(shell.files.size, 1);
  const again = await pass(shell, { key: 'film-3', was: made.temp });
  assert.equal(shell.files.has(made.temp), false);
  assert.equal(shell.files.size, 1);
  assert.ok(shell.files.has(again.temp));
});

test('a film has a key frame every five seconds, parts stay ten seconds, and going on from one gives the same frames and keys', async () => {
  assert.equal(PART_SECONDS % FILM_KEY_SECONDS, 0, 'a part ends on a key frame at its own length');
  const film = (shell, stopAt = null) => {
    const stop = new AbortController();
    return passFromParts(shell, {
      key: 'film-keys', docKey: exportKey(doc), of: 25, was: null,
      encode: ({ sink, resume, onPart }) => encodeMovie({
        sink, width: 640, height: 360, fps: 30, duration: 25, bitrate: 1e6,
        paint: (i) => { if (i === stopAt) stop.abort(); return {}; },
        signal: stop.signal, keySeconds: FILM_KEY_SECONDS, partSeconds: PART_SECONDS, resume, onPart, ...kit(),
      }),
    });
  };
  const keysOf = (shell, made) => readMp4(shell.files.get(made.temp).buf).tracks.find((k) => k.kind === 'video').tables.stss;
  const whole = fakeShell();
  assert.deepEqual(keysOf(whole, await film(whole)), [1, 151, 301, 451, 601]);
  const stopped = fakeShell();
  await assert.rejects(film(stopped, 400), (err) => err.name === 'AbortError');
  assert.deepEqual(unfinishedExport(doc), { at: 10, of: 25 });
  const made = await film(stopped);
  assert.equal(made.movie.resumedFrom, 10);
  assert.deepEqual(keysOf(stopped, made), [1, 151, 301, 451, 601]);
});

test('a part made with another gap between key frames is not gone on from: the gap is in the key', () => {
  const src = read('apps/desktop/renderer/apps/video/export.js');
  assert.match(src, /const key = exportKey\(\{ source, quality, bitrate, audioBitrate, keySeconds: FILM_KEY_SECONDS, /);
  assert.match(src, /encodeMovie\(\{ [^\n]*keySeconds: FILM_KEY_SECONDS, partSeconds: PART_SECONDS, resume, onPart \}\)/);
  // A reversed copy is scrubbed on the timeline: it keeps the short gap.
  assert.doesNotMatch(read('apps/desktop/renderer/apps/video/reverse.js'), /keySeconds|FILM_KEY_SECONDS/);
});

test('Export uses the parts, says where it goes on from, and tries a new graphics encoder from the part before the processor', () => {
  const src = read('apps/desktop/renderer/apps/video/export.js');
  assert.match(src, /partSeconds: PART_SECONDS, resume, onPart/);
  assert.match(src, /passFromParts\(shell, \{/);
  // The from-part go comes before the processor's, and a fresh start asked for is not asked again.
  const fromPart = src.indexOf('options.onFromPart?.(');
  const software = src.indexOf('options.onSoftware?.(');
  assert.ok(fromPart > 0 && software > fromPart);
  assert.match(src, /err\?\.stalled && err\?\.what === 'graphics encoder' && at/);
  assert.match(src, /const fast = \(opts\) => whileInFront\(front, options\.signal, \(go\) => exportMp4\(doc, media, shell, target, \{ \.\.\.opts, front, /);
  assert.match(src, /await fast\(\{ \.\.\.options, fresh: false \}\)/);
  assert.match(src, /if \(fresh\) await forgetUnfinished\(shell\);/);
  // The Export box: where the last export stopped, and a way to start again.
  assert.match(src, /unfinishedExport\(doc\)/);
  assert.match(src, /className="vd-export-fresh"/);
  assert.match(src, /fresh: Boolean\(stopped && fresh\)/);
  const win = read('apps/desktop/renderer/apps/video/index.js');
  assert.match(win, /onResume: \(part\) =>/);
  assert.match(win, /onFromPart: \(\{ at \}\) =>/);
  assert.match(win, /cover = null, fresh = false, cuts = null \}\) => \{/);
  const job = read('apps/desktop/renderer/apps/video/render-job.js');
  assert.match(job, /event: 'again', on: 'part'/);
  assert.match(job, /event: 'resume'/);
});

test('the shell cuts back only a scratch file of its own, and never makes it longer', () => {
  const contract = read('packages/office-shell/src/contract.js');
  assert.match(contract, /'cut',\s+\/\/ \(\{ path, size \}\)/);
  const ipc = read('packages/office-shell/src/electron/ipc.js');
  const at = ipc.indexOf('    cut: async ({ path: p, size }) => {');
  assert.ok(at > 0);
  const body = ipc.slice(at, ipc.indexOf('\n    },', at));
  assert.match(body, /if \(!temps\.has\(p\) \|\| takes\.has\(p\)\) throw/);
  assert.match(body, /n > was\) throw/);
  assert.match(body, /fsp\.truncate\(p, n\)/);
});
