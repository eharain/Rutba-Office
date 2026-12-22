// One person's document engine as a process that is shut in to their folder,
// and the folder itself.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Engine } from '../packages/office-online/src/engine.js';
import { Scratch, personKey } from '../packages/office-online/src/scratch.js';
import { limitsFrom } from '../packages/office-online/src/limits.js';

const data = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-engine-'));
test.after(() => fs.rmSync(data, { recursive: true, force: true }));

function engineFor(person, limits = {}, more = {}) {
  const scratch = new Scratch({ data, person });
  const engine = new Engine({ scratch, person: { id: person, name: 'Ann Example' }, limits: limitsFrom(limits), mount: '/office', keep: async () => null, ...more });
  return { scratch, engine };
}

test('it works on a document, asks where a saved file is kept, and reads nothing outside its folder', async () => {
  const kept = [];
  const { scratch, engine } = engineFor('ann', {}, { keep: async (file, bytes, id) => { kept.push({ file, size: bytes.length, id }); return null; } });
  const other = new Scratch({ data, person: 'ben' });
  const theirs = other.add({ kind: 'f', id: 'x1', name: 'private.csv' });
  fs.writeFileSync(other.pathOf(theirs), 'a,b\n1,2\n');
  try {
    const doc = await engine.call('new', { kind: 'word' }, 1, { long: true });
    await engine.call('apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Kept apart' }] }, 1);
    const entry = scratch.add({ kind: 'new', name: 'Report.docx' });
    const saved = await engine.call('saveAsync', { id: doc.id, path: scratch.pathOf(entry) }, 1, { long: true });
    assert.equal(kept.length, 1);
    assert.equal(kept[0].id, doc.id);
    assert.equal(saved.dirty, false);

    const sheet = await engine.call('new', { kind: 'sheets' }, 1);
    const mine = scratch.add({ kind: 't', id: 'm1', name: 'mine.csv' });
    fs.writeFileSync(scratch.pathOf(mine), 'a,b\n1,2\n');
    const read = (file) => engine.call('apply', { id: sheet.id, ops: [{ op: 'previewQuery', source: { kind: 'csv', path: file } }] }, 1);
    await read(scratch.pathOf(mine));
    for (const file of [other.pathOf(theirs), path.join(data, 'people', 'x.csv'), '\\\\localhost\\share\\a.csv', path.join(os.homedir(), 'a.csv')]) {
      await assert.rejects(read(file), (err) => err.code === 'ERR_ACCESS_DENIED', file);
    }
    const print = await engine.call('printSource', { id: doc.id }, 1);
    assert.equal(Buffer.from(print.pdf.slice(0, 5)).toString(), '%PDF-');
    assert.equal((await engine.cut(print.pdf, [1])).pages, 1);
  } finally {
    await engine.stop();
  }
  await assert.rejects(engine.call('meta', { id: 'd1' }, 1), (err) => err.code === 'engine-stopped');
});

test('a call that never ends stops that engine, and says so to everything waiting', async () => {
  const said = [];
  const { engine } = engineFor('cat', {}, { log: (line) => said.push(line) });
  await engine.ready;
  engine.limits.callMs = 300;
  const gone = new Promise((resolve) => engine.once('gone', resolve));
  // A process that is stopped by the system answers nothing: the same as a loop, without one.
  engine.child.removeAllListeners('message');
  const both = await Promise.allSettled([engine.call('gallery', {}, 1), engine.call('gallery', {}, 1)]);
  for (const r of both) assert.equal(r.reason?.code, 'timed-out');
  assert.equal((await gone).code, 'timed-out');
  await engine.exited;
  assert.equal(said.length, 1);
});

test('a small file that unpacks to a very large one is refused, and the engine lives on', async () => {
  const { deflateRawSync, crc32 } = await import('node:zlib');
  const { scratch, engine } = engineFor('dan', { unpack: { total: 2 ** 20, part: 2 ** 20 } });
  try {
    const raw = Buffer.alloc(8 * 2 ** 20);
    const body = deflateRawSync(raw);
    const name = Buffer.from('word/document.xml');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4); local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc32(raw), 14); local.writeUInt32LE(body.length, 18); local.writeUInt32LE(raw.length, 22); local.writeUInt16LE(name.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(20, 4); central.writeUInt16LE(20, 6); central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc32(raw), 16); central.writeUInt32LE(body.length, 20); central.writeUInt32LE(raw.length, 24); central.writeUInt16LE(name.length, 28);
    const end = Buffer.alloc(22);
    end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(1, 8); end.writeUInt16LE(1, 10);
    end.writeUInt32LE(46 + name.length, 12); end.writeUInt32LE(30 + name.length + body.length, 16);
    const entry = scratch.add({ kind: 'f', id: 'bomb', name: 'bomb.docx' });
    fs.writeFileSync(scratch.pathOf(entry), Buffer.concat([local, name, body, central, name, end]));
    await assert.rejects(engine.call('openAsync', { path: scratch.pathOf(entry), kind: 'doc' }, 1, { long: true }));
    assert.ok((await engine.call('new', { kind: 'word' }, 1, { long: true })).id);
  } finally {
    await engine.stop();
  }
});

test('the folder says where a file is only by its token', () => {
  const scratch = new Scratch({ data, person: 'eve/../ann' });
  assert.equal(path.basename(scratch.root), personKey('eve/../ann'));
  assert.notEqual(personKey('eve'), personKey('ann'));
  const entry = scratch.add({ kind: 'f', id: 'abc', name: 'Plan "2".docx' });
  const file = scratch.pathOf(entry);
  assert.ok(file.startsWith(scratch.files));
  assert.equal(scratch.shows(file), '/f/abc/Plan "2".docx');
  assert.match(scratch.shows(`Cannot read ${file}: busy`, { words: true }), /^Cannot read .*Plan.*: busy$/);
  assert.doesNotMatch(String(scratch.shows(`in ${path.join(scratch.root, 'recovery', 'x')}`)), new RegExp(personKey('eve/../ann')));
  // The next server starts with an empty folder.
  assert.ok(fs.existsSync(path.dirname(file)));
  assert.equal(new Scratch({ data, person: 'eve/../ann' }).entryAt(file) ?? null, null);
  assert.ok(!fs.existsSync(file));
});
