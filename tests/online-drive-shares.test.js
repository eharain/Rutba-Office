// The drive with other people in it: shares, links to accept, and what
// somebody may not do. Then its copy, its check and its upgrade.

import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { driveStorage } from '@rutba/office-online/drive';
import { memoryLeases } from '@rutba/office-online/parts';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-shares-'));
const drives = [];
after(async () => {
  for (const d of drives) try { d.close(); } catch { /* closed already */ }
  await removeTree(top);
});

const amy = { id: 'amy', name: 'Amy' };
const ben = { id: 'ben', name: 'Ben' };
const cat = { id: 'cat', name: 'Cat' };
const DAY = 24 * 60 * 60 * 1000;
const bytes = (text) => new TextEncoder().encode(text);
const text = (b) => new TextDecoder().decode(b);
const code = (c) => (err) => err.code === c || assert.fail(`${err.code}: ${err.stack}`);
let made = 0;
const place = () => path.join(top, String(made += 1));
const drive = (more = {}) => {
  const d = driveStorage({ folder: place(), ...more });
  drives.push(d);
  return d;
};
const soon = (ms = DAY) => Date.now() + ms;

/** Amy's top folder, a folder in it, one in that, and a file in each. */
async function amys(d) {
  const { id: root } = await d.root({ person: amy });
  const work = await d.makeFolder({ person: amy, folder: root, name: 'Work' });
  const deep = await d.makeFolder({ person: amy, folder: work.id, name: 'Deep' });
  const secret = await d.create({ person: amy, folder: root, name: 'secret.docx', bytes: bytes('secret') });
  const plan = await d.create({ person: amy, folder: work.id, name: 'plan.docx', bytes: bytes('plan') });
  const note = await d.create({ person: amy, folder: deep.id, name: 'note.docx', bytes: bytes('note') });
  return { root, work, deep, secret, plan, note };
}
const join = async (d, from, id, who, may = 'edit') => {
  const { secret } = await d.invite({ person: from, id, may, until: soon() });
  return d.accept({ person: who, secret });
};

test('a link brings one person in, once, and then the owner sees their name', async () => {
  const d = drive();
  const { work, plan } = await amys(d);
  const link = await d.invite({ person: amy, id: work.id, may: 'edit', until: soon() });
  assert.match(link.secret, /^[A-Za-z0-9_-]{43}$/);
  const { links, people } = await d.sharing({ person: amy, id: work.id });
  assert.deepEqual(people, []);
  assert.deepEqual(links, [{ id: link.id, may: 'edit', made: link.made, until: link.until }], 'the link itself is shown once only');

  assert.deepEqual(await d.invitation({ person: ben, secret: link.secret }), { name: 'Work', kind: 'folder', may: 'edit', until: link.until, owner: 'Amy', id: null });
  await assert.rejects(d.stat({ person: ben, id: work.id }), code('not-found'), 'looking at an invitation gives nothing');

  const got = await d.accept({ person: ben, secret: link.secret });
  assert.equal(got.id, work.id);
  assert.equal(got.may, 'edit');
  assert.equal(got.folder, null, 'where Amy keeps it is not said');
  const now = await d.sharing({ person: amy, id: work.id });
  assert.deepEqual(now.links, []);
  assert.deepEqual(now.people.map(({ at, ...p }) => p), [{ id: 'ben', name: 'Ben', may: 'edit', from: null }]);
  assert.deepEqual((await d.sharing({ person: amy, id: plan.id })).people[0].from, { id: work.id, name: 'Work' });
  await assert.rejects(d.accept({ person: cat, secret: link.secret }), code('not-found'));
  await assert.rejects(d.invitation({ person: ben, secret: link.secret }), code('not-found'));
});

test('a link that is withdrawn, over, wrong or for something trashed all give one answer', async () => {
  let at = 1_700_000_000_000;
  const d = drive({ now: () => at });
  const { work, plan } = await amys(d);
  const make = (id, days = 1) => d.invite({ person: amy, id, may: 'view', until: at + days * DAY });
  const said = [];
  const tried = async (secret) => {
    for (const call of ['invitation', 'accept']) await d[call]({ person: ben, secret }).then(() => assert.fail('it worked'), (err) => said.push(`${err.code} ${err.message}`));
  };
  const withdrawn = await make(work.id);
  await d.withdraw({ person: amy, id: work.id, link: withdrawn.id });
  await tried(withdrawn.secret);
  const trashed = await make(plan.id);
  await d.trash({ person: amy, id: plan.id });
  await tried(trashed.secret);
  const over = await make(work.id);
  at += DAY;
  await tried(over.secret);
  for (const wrong of ['', 'x', 'A'.repeat(43), 'x'.repeat(5000), null, 7, { toString: () => over.secret }]) await tried(wrong);
  assert.equal(new Set(said).size, 1, [...new Set(said)].join('\n'));
  await assert.rejects(make(work.id, 91), code('forbidden'));
  await assert.rejects(make(work.id, 0), code('forbidden'));
  await assert.rejects(d.invite({ person: amy, id: work.id, may: 'own', until: at + DAY }), code('forbidden'));
});

test('the secret of a link is nowhere on the disk', async () => {
  const folder = place();
  const d = driveStorage({ folder });
  drives.push(d);
  const { work } = await amys(d);
  const { secret } = await d.invite({ person: amy, id: work.id, may: 'view', until: soon() });
  d.close();
  for (const e of fs.readdirSync(folder, { recursive: true, withFileTypes: true })) {
    if (e.isFile()) assert.ok(!fs.readFileSync(path.join(e.parentPath, e.name)).includes(secret), e.name);
  }
});

test('a shared folder does not show what is above it or beside it', async () => {
  const d = drive();
  const { root, work, deep, secret, note } = await amys(d);
  await join(d, amy, deep.id, ben);
  for (const id of [root, work.id, secret.id]) {
    for (const call of ['stat', 'list', 'open', 'sharing', 'leave']) await assert.rejects(d[call]({ person: ben, id, folder: id }), code('not-found'), `${call} ${id}`);
  }
  const listed = await d.list({ person: ben, folder: deep.id });
  assert.deepEqual(listed.path.map((p) => p.name), ['Deep']);
  const said = JSON.stringify([listed, await d.stat({ person: ben, id: deep.id }), await d.stat({ person: ben, id: note.id }), await d.shared({ person: ben }), await d.find({ person: ben, text: '' })]);
  for (const hidden of ['Work', 'secret', work.id, root]) assert.ok(!said.includes(hidden), hidden);
});

test('only the owner says who else has it', async () => {
  const d = drive();
  const { work, plan } = await amys(d);
  await join(d, amy, work.id, ben, 'edit');
  const { id: link } = await d.invite({ person: amy, id: work.id, may: 'edit', until: soon() });
  const tries = [
    ['sharing', {}], ['share', { with: 'cat', may: 'edit' }], ['unshare', { with: 'ben' }], ['invite', { may: 'edit', until: soon() }], ['withdraw', { link }],
  ];
  for (const [call, more] of tries) {
    await assert.rejects(d[call]({ person: ben, id: work.id, ...more }), code('forbidden'), call);
    await assert.rejects(d[call]({ person: cat, id: work.id, ...more }), code('not-found'), call);
  }
  assert.equal((await d.sharing({ person: amy, id: work.id })).links.length, 1);
  // The link of one thing is not withdrawn by way of another.
  await d.withdraw({ person: amy, id: plan.id, link });
  assert.equal((await d.sharing({ person: amy, id: work.id })).links.length, 1);
});

test('a viewer reads and changes nothing, and a link to view does not lower an editor', async () => {
  const d = drive({ leases: memoryLeases() });
  const { work, plan } = await amys(d);
  await join(d, amy, work.id, ben, 'view');
  assert.equal(text((await d.open({ person: ben, id: plan.id })).bytes), 'plan');
  await assert.rejects(d.save({ person: ben, id: plan.id, bytes: bytes('mine'), base: plan.version, lease: 'none' }), code('forbidden'));
  await assert.rejects(d.create({ person: ben, folder: work.id, name: 'new.docx', bytes: bytes('x') }), code('forbidden'));
  await assert.rejects(d.trash({ person: ben, id: plan.id }), code('forbidden'));
  await d.share({ person: amy, id: work.id, with: 'ben', may: 'edit' });
  const low = await d.invite({ person: amy, id: work.id, may: 'view', until: soon() });
  assert.equal((await d.invitation({ person: ben, secret: low.secret })).id, work.id);
  assert.equal((await d.accept({ person: ben, secret: low.secret })).may, 'edit');
  assert.equal((await d.accept({ person: amy, secret: low.secret })).may, 'own');
  assert.equal((await d.sharing({ person: amy, id: work.id })).links.length, 1, 'the link is still there for the one it was meant for');
  assert.equal((await d.accept({ person: cat, secret: low.secret })).may, 'view');
});

test('taken off, lowered, or gone by themselves: a person no longer holds the file', async () => {
  const leases = memoryLeases();
  const d = drive({ leases });
  const { root, work, plan } = await amys(d);
  const ends = {
    unshare: () => d.unshare({ person: amy, id: work.id, with: 'ben' }),
    lower: () => d.share({ person: amy, id: work.id, with: 'ben', may: 'view' }),
    leave: () => d.leave({ person: ben, id: work.id }),
    move: () => d.move({ person: amy, id: plan.id, folder: root }),
  };
  for (const [how, end] of Object.entries(ends)) {
    if (!(await d.sharing({ person: amy, id: work.id })).people.length) await join(d, amy, work.id, ben, 'edit');
    await d.share({ person: amy, id: work.id, with: 'ben', may: 'edit' });
    const { lease } = await leases.take({ person: ben, id: plan.id });
    const { version } = await d.save({ person: ben, id: plan.id, bytes: bytes(how), base: (await d.stat({ person: ben, id: plan.id })).version, lease });
    await end();
    assert.equal(leases.holds(plan.id, lease), false, how);
    await assert.rejects(d.save({ person: ben, id: plan.id, bytes: bytes('after'), base: version, lease }), (err) => ['forbidden', 'not-found', 'lease-lost'].includes(err.code), how);
    assert.ok((await leases.take({ person: amy, id: plan.id })).lease, `${how}: Amy can have it at once`);
    for (const h of leases.held()) leases.takeAway(h.id);
  }
});

test('leaving is done where it was shared, and what a person put there stays the owner’s', async () => {
  const d = drive({ total: 100 });
  const { root, work, deep } = await amys(d);
  await join(d, amy, work.id, ben);
  const his = await d.create({ person: ben, folder: work.id, name: 'his.docx', bytes: bytes('from ben') });
  assert.equal((await d.quota({ person: ben })).used, 0);
  await assert.rejects(d.leave({ person: ben, id: deep.id }), code('forbidden'));
  await assert.rejects(d.leave({ person: amy, id: root }), code('forbidden'));
  await d.leave({ person: ben, id: work.id });
  await assert.rejects(d.stat({ person: ben, id: his.id }), code('not-found'));
  assert.equal(text((await d.open({ person: amy, id: his.id })).bytes), 'from ben');
  await assert.rejects(d.invite({ person: amy, id: root, may: 'view', until: soon() }), code('forbidden'), 'everything at once is not shared');
});

test('a copy made while people work is one moment, whole, and a drive of its own', async () => {
  const folder = place();
  const d = driveStorage({ folder });
  drives.push(d);
  const { root, plan, secret } = await amys(d);
  for (let i = 0; i < 40; i += 1) await d.create({ person: amy, folder: root, name: `n${i}.docx`, bytes: bytes(`number ${i}`) });
  const to = path.join(top, 'copies', 'one');
  const making = d.copy({ to });
  // While it is made: a file goes for good, another changes, a third comes.
  await d.trash({ person: amy, id: secret.id });
  await d.purge({ person: amy, id: secret.id });
  await d.save({ person: amy, id: plan.id, bytes: bytes('changed'), base: plan.version });
  await d.create({ person: amy, folder: root, name: 'late.docx', bytes: bytes('late') });
  const said = await making;
  assert.equal(said.files, 43);
  assert.deepEqual(said.damaged, []);
  assert.deepEqual(await d.check(), [], 'and the drive let go of what it had held back');

  const again = await d.copy({ to: path.join(top, 'copies', 'two'), before: to });
  assert.equal(again.linked, 42);
  await assert.rejects(d.copy({ to }), /already/);
  await assert.rejects(d.copy({ to: path.join(folder, 'bytes', 'in') }), /itself/);
  assert.deepEqual(fs.readdirSync(path.join(top, 'copies')).sort(), ['one', 'two']);

  const c = driveStorage({ folder: to });
  drives.push(c);
  assert.deepEqual(await c.check(), []);
  assert.equal(text((await c.open({ person: amy, id: plan.id })).bytes), 'plan');
  assert.equal(text((await c.open({ person: amy, id: secret.id })).bytes), 'secret');
});

test('the check names what is damaged, and a damaged file is not opened as if it were good', async () => {
  const folder = place();
  const d = driveStorage({ folder });
  drives.push(d);
  const { plan, note, secret, root } = await amys(d);
  const all = new Map(fs.readdirSync(path.join(folder, 'bytes'), { recursive: true, withFileTypes: true }).filter((e) => e.isFile()).map((e) => [fs.readFileSync(path.join(e.parentPath, e.name), 'utf8'), path.join(e.parentPath, e.name)]));
  fs.writeFileSync(all.get('plan'), 'plax');
  fs.rmSync(all.get('note'));
  fs.writeFileSync(path.join(path.dirname(all.get('secret')), 'f'.repeat(64)), 'nobody’s');
  const found = await d.check();
  assert.deepEqual(found.map((f) => f.what).sort(), ['damaged', 'left-over', 'missing']);
  assert.ok(found.find((f) => f.what === 'damaged').text.includes(plan.id));
  assert.equal(fs.readFileSync(all.get('plan'), 'utf8'), 'plax', 'the check mends nothing');
  for (const f of [plan, note]) await assert.rejects(d.open({ person: amy, id: f.id }), code('unavailable'));
  assert.equal(text((await d.open({ person: amy, id: secret.id })).bytes), 'secret');
  assert.deepEqual((await d.copy({ to: path.join(top, 'copies', 'hurt') })).damaged.length, 2);
  // The same content put in again mends it.
  await d.create({ person: amy, folder: root, name: 'again.docx', bytes: bytes('plan') });
  assert.equal(text((await d.open({ person: amy, id: plan.id })).bytes), 'plan');
});

test('a drive of the first layout is taken forward, with a copy beside it, and a later one is refused', async () => {
  const folder = place();
  const now = driveStorage({ folder });
  const { work, plan } = await amys(now);
  await join(now, amy, work.id, ben);
  now.close();
  // Back to the first layout, as step one of the program left it.
  const db = new DatabaseSync(path.join(folder, 'drive.db'));
  db.exec('DROP TABLE links; ALTER TABLE shares DROP COLUMN at; PRAGMA user_version = 0');
  db.close();
  const d = driveStorage({ folder });
  assert.equal(text((await d.open({ person: ben, id: plan.id })).bytes), 'plan');
  await d.invite({ person: amy, id: work.id, may: 'view', until: soon() });
  assert.deepEqual(await d.check(), []);
  d.close();
  assert.ok(fs.readdirSync(folder).some((f) => f.startsWith('drive.db.before-')));
  const later = new DatabaseSync(path.join(folder, 'drive.db'));
  later.exec('PRAGMA user_version = 99');
  later.close();
  assert.throws(() => driveStorage({ folder }), /later version/);
});
