// The drive that comes with the online version: folders, files, versions, the
// trash, shares and the room each person has.

import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { driveStorage } from '@rutba/office-online/drive';
import { memoryLeases } from '@rutba/office-online/parts';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-drive-'));
const drives = [];
after(async () => {
  for (const d of drives) try { d.close(); } catch { /* closed already */ }
  await removeTree(top);
});

const amy = { id: 'amy', name: 'Amy' };
const ben = { id: 'ben', name: 'Ben' };
const cat = { id: 'cat', name: 'Cat' };
const bytes = (text) => new TextEncoder().encode(text);
const text = (b) => new TextDecoder().decode(b);
const code = (c) => (err) => err.code === c || assert.fail(`${err.code}: ${err.stack}`);
let made = 0;
const drive = (more = {}) => {
  const d = driveStorage({ folder: path.join(top, String(made += 1)), ...more });
  drives.push(d);
  return d;
};
const names = ({ nodes }) => nodes.map((n) => n.name);
const kept = (folder) => fs.readdirSync(path.join(folder, 'bytes'), { recursive: true, withFileTypes: true }).filter((e) => e.isFile()).length;

test('a new person has an empty drive, and the same one the next time', async () => {
  const d = drive();
  const root = await d.root({ person: amy });
  assert.equal(root.kind, 'folder');
  assert.equal(root.folder, null);
  assert.equal(root.may, 'own');
  assert.equal((await d.root({ person: amy })).id, root.id);
  assert.notEqual((await d.root({ person: ben })).id, root.id);
  assert.deepEqual(await d.list({ person: amy, folder: root.id }), { nodes: [], next: null, path: [{ id: root.id, name: root.name }] });
});

test('folders come before files, both by name, and a long folder comes a page at a time', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  for (const name of ['b.docx', 'A.docx', 'c.xlsx']) await d.create({ person: amy, folder, name, bytes: bytes(name) });
  for (const name of ['Zoo', 'house']) await d.makeFolder({ person: amy, folder, name });
  const seen = [];
  let cursor = null;
  do {
    const got = await d.list({ person: amy, folder, cursor, limit: 2 });
    assert.ok(got.nodes.length <= 2);
    seen.push(...names(got));
    cursor = got.next;
  } while (cursor);
  assert.deepEqual(seen, ['house', 'Zoo', 'A.docx', 'b.docx', 'c.xlsx']);
  await assert.rejects(d.list({ person: amy, folder, cursor: 'what?' }), code('not-found'));
});

test('a file’s name is never a name on the disk', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  const file = await d.create({ person: amy, folder, name: '../../../up.docx', bytes: bytes('x') });
  assert.doesNotMatch(file.name, /[/\\]/);
  const con = await d.create({ person: amy, folder, name: 'CON.docx', bytes: bytes('y') });
  assert.equal(con.name, 'CON.docx');
  const all = fs.readdirSync(path.join(top, String(made)), { recursive: true }).map(String);
  assert.ok(all.every((n) => !/up|CON/.test(n)), all.join());
});

test('a name already there gets a number, whatever its capitals, and a folder is refused', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  const first = await d.create({ person: amy, folder, name: 'Report.docx', bytes: bytes('1') });
  assert.equal((await d.create({ person: amy, folder, name: 'report.docx', bytes: bytes('2') })).name, 'report (2).docx');
  assert.equal((await d.named({ person: amy, folder, name: 'REPORT.docx' })).id, first.id);
  assert.equal(await d.named({ person: amy, folder, name: 'Other.docx' }), null);
  await d.makeFolder({ person: amy, folder, name: 'Letters' });
  await assert.rejects(d.makeFolder({ person: amy, folder, name: 'letters' }), code('exists'));
  await assert.rejects(d.rename({ person: amy, id: first.id, name: 'Report (2).docx' }), code('exists'));
  assert.equal((await d.rename({ person: amy, id: first.id, name: 'REPORT.docx' })).name, 'REPORT.docx');
});

test('a save makes a version, an old one can be read, and only the newest are kept', async () => {
  const leases = memoryLeases();
  const d = drive({ leases, keeps: 3 });
  const { id: folder } = await d.root({ person: amy });
  let file = await d.create({ person: amy, folder, name: 'a.docx', bytes: bytes('0') });
  const { id } = file;
  await assert.rejects(d.save({ person: amy, id, bytes: bytes('no'), base: file.version, lease: 'none' }), code('lease-lost'));
  const { lease } = await leases.take({ person: amy, id });
  const first = file.version;
  for (const n of [1, 2]) file = await d.save({ person: amy, id, bytes: bytes(String(n)), base: file.version, lease });
  await assert.rejects(d.save({ person: amy, id, bytes: bytes('no'), base: first, lease }), code('conflict'));
  const old = await d.open({ person: amy, id, version: first });
  assert.equal(text(old.bytes), '0');
  assert.equal(old.file.may, 'view');
  file = await d.save({ person: amy, id, bytes: bytes('3'), base: file.version, lease });
  const versions = await d.versions({ person: amy, id });
  assert.equal(versions.length, 3);
  assert.equal(versions[0].version, file.version);
  assert.equal(versions[0].by, 'Amy');
  await assert.rejects(d.open({ person: amy, id, version: first }), code('not-found'));
  assert.equal(kept(path.join(top, String(made))), 3);
  assert.equal(text((await d.open({ person: amy, id })).bytes), '3');
});

test('nobody reaches what is somebody else’s by its id', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  await d.root({ person: ben });
  const { id } = await d.create({ person: amy, folder, name: 'secret.docx', bytes: bytes('s') });
  const binned = await d.create({ person: amy, folder, name: 'old.docx', bytes: bytes('o') });
  await d.trash({ person: amy, id: binned.id });
  const own = (await d.root({ person: ben })).id;
  const tries = {
    stat: { id }, open: { id }, versions: { id }, rename: { id, name: 'x' }, trash: { id }, restore: { id: binned.id }, purge: { id: binned.id },
    save: { id, bytes: bytes('x'), base: '1', lease: 'x' }, list: { folder }, named: { folder, name: 'secret.docx' },
    create: { folder, name: 'x', bytes: bytes('x') }, makeFolder: { folder, name: 'x' }, share: { id, with: 'ben', may: 'edit' }, unshare: { id, with: 'amy' },
  };
  for (const [call, args] of Object.entries(tries)) await assert.rejects(d[call]({ person: ben, ...args }), code('not-found'), call);
  await assert.rejects(d.move({ person: ben, id, folder: own }), code('not-found'));
  const mine = await d.create({ person: ben, folder: own, name: 'mine.docx', bytes: bytes('m') });
  await assert.rejects(d.move({ person: ben, id: mine.id, folder }), code('not-found'));
  assert.deepEqual(names(await d.find({ person: ben, query: 'secret' })), []);
  assert.deepEqual(names(await d.shared({ person: ben })), []);
  assert.deepEqual(names(await d.trashed({ person: ben })), []);
  for (const odd of [null, undefined, '', '../a', {}, "' OR 1=1 --", 7]) await assert.rejects(d.stat({ person: ben, id: odd }), code('not-found'));
});

test('a share to view reads and a share to edit writes, for everything below it', async () => {
  const d = drive();
  const { id: root } = await d.root({ person: amy });
  const work = await d.makeFolder({ person: amy, folder: root, name: 'Work' });
  const plans = await d.makeFolder({ person: amy, folder: work.id, name: 'Plans' });
  const file = await d.create({ person: amy, folder: plans.id, name: 'plan.docx', bytes: bytes('p') });
  await d.root({ person: ben });
  await d.share({ person: amy, id: work.id, with: 'ben', may: 'view' });

  assert.deepEqual(names(await d.shared({ person: ben })), ['Work']);
  const seen = await d.list({ person: ben, folder: plans.id });
  assert.deepEqual(names(seen), ['plan.docx']);
  assert.deepEqual(seen.path.map((p) => p.name), ['Work', 'Plans'], 'the way starts at what was shared');
  const [node] = seen.nodes;
  assert.equal(node.may, 'view');
  assert.equal(node.owner, 'Amy');
  assert.equal((await d.stat({ person: ben, id: work.id })).folder, null, 'the folder above it is not named');
  assert.equal(text((await d.open({ person: ben, id: file.id })).bytes), 'p');
  assert.deepEqual(names(await d.find({ person: ben, query: 'PLAN' })).sort(), ['Plans', 'plan.docx']);
  for (const [call, args] of [['save', { bytes: bytes('x'), base: file.version, lease: '' }], ['rename', { name: 'x' }], ['move', { folder: work.id }], ['trash', {}]]) {
    await assert.rejects(d[call]({ person: ben, id: file.id, ...args }), code('forbidden'), call);
  }
  await assert.rejects(d.create({ person: ben, folder: plans.id, name: 'x', bytes: bytes('x') }), code('forbidden'));
  await assert.rejects(d.stat({ person: cat, id: file.id }), code('not-found'));

  await d.share({ person: amy, id: plans.id, with: 'ben', may: 'edit' });
  const saved = await d.save({ person: ben, id: file.id, bytes: bytes('q'), base: file.version, lease: '' });
  assert.equal(saved.may, 'edit');
  assert.equal((await d.versions({ person: amy, id: file.id }))[0].by, 'Ben');
  const added = await d.create({ person: ben, folder: plans.id, name: 'added.docx', bytes: bytes('1234') });
  assert.equal(added.owner, 'Amy', 'what is put in a shared folder belongs to whoever has the folder');
  assert.equal((await d.quota({ person: ben })).used, 0);
  await assert.rejects(d.move({ person: ben, id: added.id, folder: work.id }), code('forbidden'));
  await assert.rejects(d.move({ person: ben, id: added.id, folder: (await d.root({ person: ben })).id }), code('forbidden'));
  await assert.rejects(d.share({ person: ben, id: added.id, with: 'cat', may: 'view' }), code('forbidden'));
  await assert.rejects(d.trash({ person: ben, id: added.id }), code('forbidden'));

  await d.unshare({ person: amy, id: work.id, with: 'ben' });
  assert.deepEqual(names(await d.shared({ person: ben })), ['Plans']);
  await d.trash({ person: amy, id: work.id });
  assert.deepEqual(names(await d.shared({ person: ben })), []);
  await assert.rejects(d.open({ person: ben, id: file.id }), code('not-found'));
});

test('the trash gives back what was put in it, and emptying it lets the bytes go', async () => {
  const d = drive();
  const { id: root } = await d.root({ person: amy });
  const box = await d.makeFolder({ person: amy, folder: root, name: 'Box' });
  const a = await d.create({ person: amy, folder: box.id, name: 'a.docx', bytes: bytes('same') });
  const b = await d.create({ person: amy, folder: root, name: 'b.docx', bytes: bytes('same') });
  assert.equal(kept(path.join(top, String(made))), 1, 'the same bytes are kept once');

  await d.trash({ person: amy, id: a.id });
  await d.create({ person: amy, folder: box.id, name: 'a.docx', bytes: bytes('newer') });
  assert.equal((await d.restore({ person: amy, id: a.id })).name, 'a (2).docx');
  await d.trash({ person: amy, id: a.id });
  await d.trash({ person: amy, id: box.id });
  assert.deepEqual(names(await d.trashed({ person: amy })).sort(), ['Box', 'a (2).docx']);
  const back = await d.restore({ person: amy, id: a.id });
  assert.equal(back.folder, root, 'the folder it was in is in the trash, so it goes to the top');

  await assert.rejects(d.purge({ person: amy, id: a.id }), code('not-found'), 'only from the trash');
  await d.purge({ person: amy, id: box.id });
  assert.deepEqual(names(await d.trashed({ person: amy })), []);
  await d.trash({ person: amy, id: a.id });
  await d.purge({ person: amy, id: a.id });
  assert.equal(text((await d.open({ person: amy, id: b.id })).bytes), 'same');
  assert.equal(kept(path.join(top, String(made))), 1);
  await d.trash({ person: amy, id: b.id });
  await d.purge({ person: amy, id: b.id });
  assert.equal(kept(path.join(top, String(made))), 0);
  assert.equal((await d.quota({ person: amy })).used, 0);
  await assert.rejects(d.trash({ person: amy, id: root }), code('forbidden'));
});

test('a folder is not moved into itself, nor over a name that is taken', async () => {
  const d = drive();
  const { id: root } = await d.root({ person: amy });
  const a = await d.makeFolder({ person: amy, folder: root, name: 'A' });
  const b = await d.makeFolder({ person: amy, folder: a.id, name: 'B' });
  await assert.rejects(d.move({ person: amy, id: a.id, folder: b.id }), code('forbidden'));
  await assert.rejects(d.move({ person: amy, id: a.id, folder: a.id }), code('forbidden'));
  await assert.rejects(d.move({ person: amy, id: root, folder: a.id }), code('forbidden'));
  await d.makeFolder({ person: amy, folder: root, name: 'b' });
  await assert.rejects(d.move({ person: amy, id: b.id, folder: root }), code('exists'));
  const f = await d.create({ person: amy, folder: root, name: 'f.docx', bytes: bytes('f') });
  assert.equal((await d.move({ person: amy, id: f.id, folder: b.id })).folder, b.id);
  await assert.rejects(d.move({ person: amy, id: f.id, folder: f.id }), code('not-found'), 'a file is not a folder');
  let deep = b.id;
  await assert.rejects((async () => { for (let i = 0; i < 100; i += 1) deep = (await d.makeFolder({ person: amy, folder: deep, name: 'more' })).id; })(), code('forbidden'));
});

test('a full drive takes no more, and says so without losing anything', async () => {
  const d = drive({ total: 10, keeps: 2 });
  const { id: folder } = await d.root({ person: amy });
  let file = await d.create({ person: amy, folder, name: 'a.docx', bytes: bytes('12345') });
  await assert.rejects(d.create({ person: amy, folder, name: 'b.docx', bytes: bytes('123456') }), code('full'));
  file = await d.save({ person: amy, id: file.id, bytes: bytes('54321'), base: file.version });
  assert.deepEqual(await d.quota({ person: amy }), { used: 10, total: 10 });
  await assert.rejects(d.save({ person: amy, id: file.id, bytes: bytes('123456'), base: file.version }), code('full'));
  // The oldest version goes as this one comes, so there is room for it.
  file = await d.save({ person: amy, id: file.id, bytes: bytes('abcde'), base: file.version });
  assert.equal(text((await d.open({ person: amy, id: file.id })).bytes), 'abcde');
  assert.equal(kept(path.join(top, String(made))), 2, 'nothing refused is left on the disk');
  assert.equal((await d.quota({ person: ben })).used, 0, 'what one keeps takes nothing from another');
});

test('two saves from one version: the first is kept and the second refused', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  const file = await d.create({ person: amy, folder, name: 'a.docx', bytes: bytes('0') });
  const both = await Promise.allSettled(['one', 'two'].map((t) => d.save({ person: amy, id: file.id, bytes: bytes(t), base: file.version })));
  assert.deepEqual(both.map((r) => r.status).sort(), ['fulfilled', 'rejected']);
  assert.equal(both.find((r) => r.status === 'rejected').reason.code, 'conflict');
  assert.equal((await d.versions({ person: amy, id: file.id })).length, 2);
  const many = await Promise.all(Array.from({ length: 12 }, () => d.create({ person: amy, folder, name: 'x.docx', bytes: bytes('x') })));
  assert.equal(new Set(many.map((m) => m.name)).size, 12);
});

test('it is all there after a restart, and one server has it at a time', async () => {
  const folder = path.join(top, 'again');
  const one = driveStorage({ folder });
  const { id: root } = await one.root({ person: amy });
  const file = await one.create({ person: amy, folder: root, name: 'a.docx', bytes: bytes('a') });
  fs.writeFileSync(path.join(folder, 'making', 'half'), 'half a file');
  assert.throws(() => driveStorage({ folder }), /Another server is using/);
  assert.deepEqual(fs.readdirSync(path.join(folder, 'making')), ['half'], 'the one turned away touched nothing of the first');
  one.close();
  const two = driveStorage({ folder });
  drives.push(two);
  assert.equal(text((await two.open({ person: amy, id: file.id })).bytes), 'a');
  assert.deepEqual(fs.readdirSync(path.join(folder, 'making')), []);
});

test('a search takes what is typed as it is, and gives a page at a time', async () => {
  const d = drive();
  const { id: folder } = await d.root({ person: amy });
  for (const name of ['100% done.docx', '100 done.docx', 'a_b.docx', 'axb.docx']) await d.create({ person: amy, folder, name, bytes: bytes(name) });
  assert.deepEqual(names(await d.find({ person: amy, query: '100%' })), ['100% done.docx']);
  assert.deepEqual(names(await d.find({ person: amy, query: 'A_B' })), ['a_b.docx']);
  const one = await d.find({ person: amy, query: '.docx', limit: 3 });
  const two = await d.find({ person: amy, query: '.docx', limit: 3, cursor: one.next });
  assert.equal(new Set([...names(one), ...names(two)]).size, 4);
  assert.equal(two.next, null);
});
