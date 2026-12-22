// The parts a host brings, in the simple form the development server and the
// checks use: a drive in a folder, leases in memory, one person. The drive has
// tests of its own in online-drive.test.js.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { developmentIdentity, developmentParts, folderSettings, memoryLeases } from '../packages/office-online/src/parts.js';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-parts-'));
test.after(() => fs.rmSync(top, { recursive: true, force: true }));
const ann = { id: 'ann', name: 'Ann Example' };
const ben = { id: 'ben', name: 'Ben Example' };
const bytes = (s) => new TextEncoder().encode(s);
const text = (b) => Buffer.from(b).toString();
const code = (c) => (err) => err.code === c;

test('the simple parts work together: a drive, and leases it asks before it saves', async () => {
  const { storage, leases } = developmentParts({ folder: path.join(top, 'one') });
  test.after(() => storage.close());
  const { id: folder } = await storage.root({ person: ann });
  const made = await storage.create({ person: ann, folder, name: 'Report.docx', bytes: bytes('one') });
  const { lease } = await leases.take({ person: ann, id: made.id });
  const saved = await storage.save({ person: ann, id: made.id, bytes: bytes('two!'), base: made.version, lease });
  assert.notEqual(saved.version, made.version);
  leases.takeAway(made.id, ben);
  await assert.rejects(storage.save({ person: ann, id: made.id, bytes: bytes('x'), base: saved.version, lease }), code('lease-lost'));
  assert.equal(text((await storage.open({ person: ann, id: made.id })).bytes), 'two!');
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
  assert.deepEqual(await identity.who({}), { issuer: 'this computer', subject: 'me', name: 'Ann' });
});
