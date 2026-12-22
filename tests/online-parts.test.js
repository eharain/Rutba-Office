// The parts a host brings, in the simple form the development server and the
// checks use: files in a folder, leases in memory, one person.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { developmentIdentity, developmentParts, folderSettings, folderStorage, memoryLeases } from '../packages/office-online/src/parts.js';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-parts-'));
test.after(() => fs.rmSync(top, { recursive: true, force: true }));
const ann = { id: 'ann', name: 'Ann Example' };
const ben = { id: 'ben', name: 'Ben Example' };
const bytes = (s) => new TextEncoder().encode(s);
const text = (b) => Buffer.from(b).toString();
const code = (c) => (err) => err.code === c;

test('files are listed, made, saved over and found again by an id, never by a path', async () => {
  const folder = path.join(top, 'one');
  const { storage, leases } = developmentParts({ folder });
  const made = await storage.create({ person: ann, name: 'Report.docx', bytes: bytes('one') });
  assert.equal(made.name, 'Report.docx');
  const second = await storage.create({ person: ann, name: 'Report.docx', bytes: bytes('other') });
  assert.equal(second.name, 'Report (2).docx', 'a name that is taken is not written over');

  const { lease } = await leases.take({ person: ann, id: made.id });
  const saved = await storage.save({ person: ann, id: made.id, bytes: bytes('two!'), base: made.version, lease });
  assert.notEqual(saved.version, made.version);
  assert.equal(text((await storage.open({ person: ann, id: made.id })).bytes), 'two!');
  const versions = await storage.versions({ person: ann, id: made.id });
  assert.deepEqual(versions.map((v) => v.version), [saved.version, made.version]);
  const older = await storage.open({ person: ann, id: made.id, version: made.version });
  assert.equal(text(older.bytes), 'one');
  assert.equal(older.file.readOnly, true);

  await assert.rejects(storage.save({ person: ann, id: made.id, bytes: bytes('x'), base: made.version, lease }), code('conflict'));
  leases.takeAway(made.id, ben);
  await assert.rejects(storage.save({ person: ann, id: made.id, bytes: bytes('x'), base: saved.version, lease }), code('lease-lost'));
  assert.equal(text((await storage.open({ person: ann, id: made.id })).bytes), 'two!');

  // The ids are the same after a restart.
  const again = folderStorage({ folder });
  assert.deepEqual((await again.list({ person: ann })).files.map((f) => f.id).sort(), [made.id, second.id].sort());
});

test('what is not a plain file of the folder is not there', async () => {
  const folder = path.join(top, 'two');
  const storage = folderStorage({ folder });
  fs.writeFileSync(path.join(top, 'outside.docx'), 'secret');
  const made = await storage.create({ person: ann, name: '../../outside.docx', bytes: bytes('mine') });
  assert.equal(text(fs.readFileSync(path.join(top, 'outside.docx'))), 'secret');
  assert.ok(fs.existsSync(path.join(folder, made.name)));
  fs.writeFileSync(path.join(folder, '.hidden.docx'), 'x');
  fs.writeFileSync(path.join(folder, '~$Report.docx'), 'x');
  fs.mkdirSync(path.join(folder, 'Folder.docx'));
  try { fs.symlinkSync(path.join(top, 'outside.docx'), path.join(folder, 'link.docx')); } catch { /* links need a right this account may not have */ }
  assert.deepEqual((await storage.list({ person: ann })).files.map((f) => f.name), [made.name]);
  for (const id of ['', '..', '../outside.docx', 'outside.docx', made.name, 'index', null, {}]) {
    await assert.rejects(storage.stat({ person: ann, id }), code('not-found'), String(id));
  }
  for (const version of ['..', '../../index.json', 'x']) await assert.rejects(storage.open({ person: ann, id: made.id, version }), code('not-found'));
});

test('with a folder each, the id of somebody else’s file finds nothing', async () => {
  const storage = folderStorage({ folder: path.join(top, 'three'), each: true });
  const made = await storage.create({ person: ann, name: 'Private.docx', bytes: bytes('private') });
  assert.deepEqual((await storage.list({ person: ben })).files, []);
  for (const call of ['stat', 'open', 'versions']) await assert.rejects(storage[call]({ person: ben, id: made.id }), code('not-found'));
  await assert.rejects(storage.save({ person: ben, id: made.id, bytes: bytes('x'), base: made.version }), code('not-found'));
});

test('a long list comes in parts, and is searched by name', async () => {
  const storage = folderStorage({ folder: path.join(top, 'four') });
  for (let i = 0; i < 5; i++) await storage.create({ person: ann, name: `File ${i}.docx`, bytes: bytes('x') });
  const first = await storage.list({ person: ann, limit: 3 });
  const rest = await storage.list({ person: ann, limit: 3, cursor: first.next });
  assert.equal(new Set([...first.files, ...rest.files].map((f) => f.id)).size, 5);
  assert.equal(rest.next, null);
  assert.deepEqual((await storage.list({ person: ann, query: 'file 3' })).files.map((f) => f.name), ['File 3.docx']);
});

test('a lease is one person’s until it runs out', async () => {
  let clock = 1000;
  const leases = memoryLeases({ ms: 100, now: () => clock });
  const mine = await leases.take({ person: ann, id: 'x' });
  assert.deepEqual(await leases.take({ person: ben, id: 'x' }), { heldBy: ann });
  assert.equal(await leases.renew({ person: ben, id: 'x', lease: mine.lease }), null);
  clock += 60;
  assert.equal((await leases.renew({ person: ann, id: 'x', lease: mine.lease })).until, 1160);
  clock += 101;
  assert.equal(leases.holds('x', mine.lease), false);
  const theirs = await leases.take({ person: ben, id: 'x' });
  assert.ok(theirs.lease);
  await leases.release({ person: ann, id: 'x', lease: mine.lease });
  assert.equal(leases.holds('x', theirs.lease), true, 'an old lease lets nothing go');
});

test('settings are one person’s, and the stand-in for sign-in says that it is one', async () => {
  const settings = folderSettings({ data: path.join(top, 'data') });
  await settings.set({ person: ann, settings: { theme: 'dark' } });
  assert.deepEqual(await settings.get({ person: ann }), { theme: 'dark' });
  assert.deepEqual(await settings.get({ person: ben }), {});
  const identity = developmentIdentity({ name: 'Ann' });
  assert.equal(identity.development, true);
  assert.deepEqual(await identity.who({}), { id: 'me', name: 'Ann' });
});
