// The small seams in the document engine that let it be served: where it hears
// its calls, who keeps a saved file, a window that was lost, and how much a
// file may unpack to. On the desktop every one of them is left as it was.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { docLink } from '../apps/desktop/main/doc-link.js';
import { readZip, writeZip, ZipEntry, setZipBudget } from '@rutba/ooxml';

const holdBlob = () => ({ id: 'b', url: 'x', size: 0 });
const folder = (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-seam-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
};
const type = (service, id, text) => service.apply({ id, ops: [{ op: 'insertText', text }] });

test('a thread keeps the port it was given, and a process uses its own channel', () => {
  const given = { port: {}, signal: 1 };
  assert.equal(docLink(given, {}), given);
  const sent = [];
  const link = docLink(null, { send: (m) => sent.push(m), on: () => {}, env: { RUTBA_BLOB_PREFIX: '/blob/', RUTBA_BLOB_GENERATION: 'g' } });
  link.port.postMessage({ t: 'x' }, []);
  assert.deepEqual([sent, link.blobPrefix, link.generation], [[{ t: 'x' }], '/blob/', 'g']);
  assert.throws(() => docLink(null, { env: {} }), /started with a channel/);
});

test('a save is done only when whoever keeps the file has taken it', async (t) => {
  const dir = folder(t);
  let answer = () => { throw Object.assign(new Error('Somebody else has it.'), { code: 'lease-lost' }); };
  const kept = [];
  const service = createDocumentService({ holdBlob, keepFile: async (file, bytes, id) => { kept.push([path.basename(file), bytes.length, id]); return answer(); } });
  const { id } = service.new({ kind: 'word' }, { id: 1 });
  type(service, id, 'Hello');
  const to = path.join(dir, 'a.docx');
  await assert.rejects(service.saveAsync({ id, path: to }), { code: 'lease-lost' });
  assert.equal(service.meta({ id }).dirty, true, 'a refused save leaves the document unsaved');
  assert.equal(fs.existsSync(to), false);

  const other = path.join(dir, 'a (2).docx');
  answer = () => other;
  const done = await service.saveAsync({ id, path: to });
  assert.equal(done.path, other, 'the name it was kept under is the name it has');
  assert.equal(service.meta({ id }).dirty, false);
  assert.ok(kept[1][1] > 1000 && kept[1][2] === id);

  const sheet = service.new({ kind: 'sheets' }, { id: 1 });
  answer = () => { throw new Error('No room.'); };
  await assert.rejects(service.saveAsync({ id: sheet.id, path: path.join(dir, 'b.csv') }), /No room/);
  answer = () => null;
  const csv = await service.saveAsync({ id: sheet.id, path: path.join(dir, 'b.csv') });
  assert.equal(path.basename(csv.path), 'b.csv');
});

test('a lost window leaves copies of its unsaved documents, and only its own', (t) => {
  const dir = folder(t);
  const service = createDocumentService({ holdBlob, recoveryDir: dir });
  const a = service.new({ kind: 'word' }, { id: 'one' });
  const b = service.new({ kind: 'word' }, { id: 'two' });
  type(service, a.id, 'First');
  type(service, b.id, 'Second');
  assert.deepEqual(service.leaveWindow('one'), [a.id]);
  assert.equal(service.recoverable().length, 1);
  assert.throws(() => service.meta({ id: a.id }));
  assert.equal(service.meta({ id: b.id }).dirty, true);
  assert.deepEqual(service.closeWindow('two'), [b.id]);
  assert.equal(service.recoverable().length, 1, 'closed on purpose, it leaves none');
});

test('a server can say how much a file may unpack to, and the file may not lie about it', (t) => {
  t.after(() => setZipBudget(null));
  const entry = (name, size) => { const e = new ZipEntry({ name, method: 8 }); e.data = Buffer.alloc(size); return e; };
  const zip = writeZip([entry('a.xml', 4000), entry('b.xml', 4000)]);
  setZipBudget({ total: 8000, part: 4000, parts: 2 });
  assert.equal(readZip(zip).entries[1].data.length, 4000);
  setZipBudget({ total: 7999 });
  assert.throws(() => readZip(zip), /This file unpacks to more/);
  setZipBudget({ part: 3999 });
  assert.throws(() => readZip(zip), /a\.xml unpacks to more/);
  setZipBudget({ parts: 1 });
  assert.throws(() => readZip(zip), /more parts/);
  // The directory says ten bytes; the part holds four thousand.
  const lie = Buffer.from(zip);
  lie.writeUInt32LE(10, lie.indexOf(Buffer.from([0x50, 0x4b, 1, 2])) + 24);
  setZipBudget({ total: 8000 });
  assert.throws(() => readZip(lie).entries[0].data, /unpacks to more/);
  setZipBudget(null);
  assert.equal(readZip(lie).entries[0].data.length, 4000, 'with no budget a file reads as it always has');
});
