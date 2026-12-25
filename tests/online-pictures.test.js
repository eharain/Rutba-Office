// Image online, the server's half: a picture is kept as the page made it, the
// recovery copy of a window's work, and what is refused of both.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { createOnlineOffice } from '../packages/office-online/src/index.js';
import { developmentParts } from '../packages/office-online/src/parts.js';
import { PARCEL, pack, unpack } from '../packages/office-online/src/wire.js';

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-pictures-')));
const SITE = 'https://office.test';
const MB = 1024 * 1024;
const open = [];

/** A server with a drive of its own. A file with "look" in its name may only be looked at, and `barred` names who may not use Image. */
async function start(name, { limits = {}, barred = [], from = null } = {}) {
  const at = from || { files: path.join(base, name, 'files'), data: path.join(base, name, 'data') };
  fs.mkdirSync(at.files, { recursive: true });
  const identity = { who: async ({ req }) => (req.headers['x-test-person'] ? { issuer: 'https://login.test', subject: req.headers['x-test-person'], name: `${req.headers['x-test-person']} Example` } : null) };
  const parts = developmentParts({ folder: at.files, identity });
  const drive = parts.storage;
  const storage = Object.assign(Object.create(drive), {
    stat: async (q) => {
      const file = await drive.stat(q);
      return file.name.includes('look') ? { ...file, may: 'view' } : file;
    },
  });
  const access = { may: async ({ person, app }) => (app === 'image' && barred.includes(person.name.split(' ')[0]) ? { message: 'Image is not part of your plan.' } : true) };
  const office = await createOnlineOffice({ data: at.data, mount: '/office', origin: SITE, ...parts, storage, access, limits, log: () => {} });
  const close = async () => { await office.close(); drive.close(); };
  open.push(close);
  return { ...at, office, close, port: (await office.listen({ port: 0 })).address().port };
}
test.after(async () => {
  await Promise.all(open.map((c) => c().catch(() => {})));
  fs.rmSync(base, { recursive: true, force: true, maxRetries: 5 });
});

function ask({ port }, method, at, { headers = {}, body = null, person = 'ann' } = {}) {
  return new Promise((resolve, reject) => {
    const req = http.request({ port, host: '127.0.0.1', method, path: `/office${at}`, headers: { 'x-test-person': person, origin: SITE, 'x-office-request': '1', ...headers } }, (res) => {
      const got = [];
      res.on('data', (b) => got.push(b));
      res.on('end', () => {
        const bytes = Buffer.concat(got);
        const type = String(res.headers['content-type']);
        resolve({ status: res.statusCode, headers: res.headers, bytes, value: type === PARCEL ? unpack(bytes) : type.startsWith('application/json') ? JSON.parse(bytes) : null });
      });
      res.on('error', reject);
    });
    req.on('error', reject);
    req.end(body);
  });
}

async function windowFor(at, app = 'image', { person = 'ann', file = null } = {}) {
  const made = await ask(at, 'POST', '/api/window', { person, body: JSON.stringify({ app, file }) });
  assert.equal(made.status, 200, made.bytes.toString());
  const head = { 'x-office-window': made.value.id };
  const call = (name, payload = {}) => ask(at, 'POST', `/api/call/${name.replace('.', '/')}`, { person, headers: { ...head, 'content-type': PARCEL }, body: Buffer.from(pack(payload)) });
  return {
    ...made.value,
    call,
    ok: async (name, payload) => {
      const got = await call(name, payload);
      assert.equal(got.status, 200, `${name}: ${got.bytes.toString().slice(0, 300)}`);
      return got.value;
    },
    no: async (name, payload, code) => {
      const got = await call(name, payload);
      assert.equal(JSON.parse(got.bytes).error?.code ?? JSON.parse(got.bytes).code, code, got.bytes.toString().slice(0, 300));
      return got;
    },
    leave: () => ask(at, 'POST', '/api/window/leave', { person, headers: head, body: '{}' }),
    close: () => ask(at, 'POST', '/api/window/close', { person, headers: head, body: '{}' }),
  };
}
const put = (at, name, bytes, person = 'ann') => ask(at, 'POST', '/api/upload', { person, headers: { 'x-office-name': encodeURIComponent(name) }, body: bytes });
const fetched = (at, token, person = 'ann') => ask(at, 'GET', `/api/download?file=${encodeURIComponent(token)}`, { person });
const recovery = async (at, person = 'ann') => (await ask(at, 'GET', '/api/start', { person })).value.recovery;
const some = (n, size = 64) => new Uint8Array(size).fill(n);

const main = await start('main');

test('a picture is kept as a new file, and saved again over the version it was read at', async () => {
  const w = await windowFor(main);
  const made = await w.ok('fs.write', { path: '/new/a view.png', bytes: some(1) });
  assert.match(made.path, /^\/f\/[^/]+\/a view\.png$/);
  const got = await fetched(main, made.path);
  assert.deepEqual([...got.bytes], [...some(1)]);
  assert.equal(decodeURIComponent(got.headers['x-office-version']), made.version);
  const next = await w.ok('fs.write', { path: made.path, bytes: some(2), base: made.version });
  assert.equal(next.path, made.path);
  assert.notEqual(next.version, made.version);
  assert.deepEqual([...(await fetched(main, made.path)).bytes], [...some(2)]);
  // Somebody saved it since this page read it: nothing is written over.
  await w.no('fs.write', { path: made.path, bytes: some(3), base: made.version }, 'conflict');
  assert.deepEqual([...(await fetched(main, made.path)).bytes], [...some(2)]);
  // A file chosen to be replaced was never read, so the newest is replaced, and stays among its versions.
  await w.ok('fs.write', { path: made.path, bytes: some(4) });
  assert.deepEqual([...(await fetched(main, made.path)).bytes], [...some(4)]);
  await w.close();
});

test('only pictures are written this way, only by Image, and only where the person may', async () => {
  const w = await windowFor(main);
  const doc = (await put(main, 'plan.txt', Buffer.from('a plan'))).value.path;
  const id = doc.split('/')[2];
  for (const at of ['/new/plan.docx', '/new/page.html', '/new/noending', doc, `/f/${id}/plan.png`]) await w.no('fs.write', { path: at, bytes: some(1) }, 'desktop-only');
  assert.equal((await fetched(main, doc)).bytes.toString(), 'a plan');
  for (const at of ['C:\\a.png', '/etc/a.png', '/new/../../a.png', '/t/0123456789abcdef0123456789abcdef/a.png', '/v/x/1/a.png']) await w.no('fs.write', { path: at, bytes: some(1) }, 'not-found');
  await w.no('fs.write', { path: '/new/a.png', bytes: 'text' }, 'bad-request');
  await w.no('fs.write', { path: '/new/a.png', bytes: some(1, 0) }, 'bad-request');
  const look = (await put(main, 'look.png', some(5))).value.path;
  await w.no('fs.write', { path: look, bytes: some(6) }, 'read-only');
  // Another person's file is not there for this one.
  const theirs = (await put(main, 'theirs.png', some(7), 'bob')).value.path;
  await w.no('fs.write', { path: theirs, bytes: some(8) }, 'not-found');
  assert.deepEqual([...(await fetched(main, theirs, 'bob')).bytes], [...some(7)]);
  await w.close();

  const words = await windowFor(main, 'word');
  assert.ok(!words.contract.methods.fs.includes('write') && !words.contract.methods.print.includes('picture'));
  assert.deepEqual(words.limits.big, []);
  await words.no('fs.write', { path: '/new/a.png', bytes: some(1) }, 'desktop-only');
  await words.no('doc.keepCopy', { name: 'a', bytes: some(1) }, 'desktop-only');
  await words.close();
});

test('somebody who may not use Image keeps, saves and sends up no picture', async () => {
  const at = await start('barred', { barred: ['cat'] });
  assert.equal((await ask(at, 'POST', '/api/window', { person: 'cat', body: JSON.stringify({ app: 'image' }) })).status, 403);
  assert.equal((await put(at, 'a.png', some(1), 'cat')).status, 403);
  const { apps } = (await ask(at, 'GET', '/api/start', { person: 'cat' })).value;
  assert.deepEqual(apps.filter((a) => a.id === 'image').map((a) => [a.may, a.message]), [[false, 'Image is not part of your plan.']]);
});

test('the document engine is not given a picture, and no empty one is made', async () => {
  const w = await windowFor(main);
  const pic = (await put(main, 'not a document.png', some(1))).value.path;
  await w.no('doc.new', { kind: 'image' }, 'desktop-only');
  await w.no('doc.open', { path: pic }, 'desktop-only');
  await w.no('doc.open', { path: pic, kind: 'doc' }, 'desktop-only');
  assert.equal((await ask(main, 'POST', '/api/blank', { body: JSON.stringify({ app: 'image', name: 'a' }) })).status, 400);
  await w.close();
});

test('work that was not saved is there again after its page has gone, for its own person', async () => {
  const w = await windowFor(main);
  const made = await w.ok('fs.write', { path: '/new/kept.rimg', bytes: some(1) });
  await w.ok('doc.keepCopy', { key: 'k', kind: 'image', name: 'kept.rimg', path: made.path, base: made.version, bytes: some(2) });
  await w.ok('doc.keepCopy', { key: 'k', kind: 'image', name: 'kept.rimg', path: made.path, base: made.version, bytes: some(3) });
  assert.deepEqual(await recovery(main), [], 'a window that is open has its work itself');
  await w.leave();

  const [copy, ...more] = await recovery(main);
  assert.equal(more.length, 0, 'one copy a window');
  assert.deepEqual([copy.app, copy.name, copy.from], ['image', 'kept.rimg', made.path]);
  const again = await windowFor(main, 'image', { file: made.path });
  assert.equal(again.kept.file, copy.file, 'the file it came from offers it');
  assert.deepEqual(await recovery(main, 'bob'), []);
  const bob = await windowFor(main, 'image', { person: 'bob' });
  await bob.no('doc.readCopy', { file: copy.file }, 'not-found');
  await again.no('doc.recover', { file: copy.file }, 'desktop-only');

  const got = await again.ok('doc.readCopy', { file: copy.file });
  assert.deepEqual([[...got.bytes], got.name, got.path, got.version, got.kind], [[...some(3)], 'kept.rimg', made.path, made.version, 'image']);
  assert.deepEqual(await recovery(main), [], 'the window has it now');
  await bob.no('doc.readCopy', { file: copy.file }, 'not-found');
  await again.leave();
  assert.equal((await recovery(main)).length, 1, 'read and not saved, it is still kept');

  const third = await windowFor(main);
  await third.ok('doc.readCopy', { file: (await recovery(main))[0].file });
  assert.deepEqual(await third.ok('doc.dropCopy', { key: 'k' }), { dropped: true });
  await third.leave();
  await bob.close();
  assert.deepEqual(await recovery(main), []);
});

test('a window closed with an answer keeps nothing, and a copy can be discarded', async () => {
  const w = await windowFor(main);
  await w.ok('doc.keepCopy', { name: 'a', bytes: some(1) });
  await w.close();
  assert.deepEqual(await recovery(main), []);
  const next = await windowFor(main);
  await next.ok('doc.keepCopy', { name: 'b', bytes: some(1) });
  await next.leave();
  const [copy] = await recovery(main);
  assert.equal(copy.from, null);
  assert.equal((await ask(main, 'POST', '/api/discard', { person: 'bob', body: JSON.stringify({ file: copy.file }) })).status, 404);
  assert.equal((await ask(main, 'POST', '/api/discard', { body: JSON.stringify({ file: copy.file }) })).status, 200);
  assert.deepEqual(await recovery(main), []);
});

test('copies are bounded, and one from before the server stopped is found by the next', async () => {
  const at = await start('bounds', { limits: { file: 3 * MB, call: MB, copies: 4 * MB } });
  const w = await windowFor(at);
  assert.deepEqual(w.limits.big, ['fs.write', 'doc.keepCopy']);
  // As large as a file may be, which no other call is.
  await w.ok('fs.write', { path: '/new/large.png', bytes: some(1, 3 * MB) });
  await w.no('fs.write', { path: '/new/larger.png', bytes: some(1, 3 * MB + 1) }, 'too-large');
  await w.no('store.set', { key: 'a', value: some(1, 2 * MB) }, 'too-large');
  await w.no('doc.keepCopy', { name: 'a', bytes: some(1, 3 * MB + 1) }, 'too-large');
  await w.ok('doc.keepCopy', { name: 'a', bytes: some(1, 3 * MB) });
  await w.ok('doc.keepCopy', { name: 'a', bytes: some(2, 3 * MB) });
  const other = await windowFor(at);
  await other.no('doc.keepCopy', { name: 'b', bytes: some(3, 2 * MB) }, 'too-large');
  await w.leave();
  await at.close();

  const folder = path.join(at.data, 'people', fs.readdirSync(path.join(at.data, 'people'))[0], 'pictures');
  fs.writeFileSync(path.join(folder, 'half.copy.new'), 'half');
  const back = await start('bounds', { from: at });
  const [copy] = await recovery(back);
  const next = await windowFor(back);
  const got = await next.ok('doc.readCopy', { file: copy.file });
  assert.ok(got.bytes.length === 3 * MB && got.bytes[0] === 2);
  assert.equal(fs.readdirSync(folder).length, 2, 'what no line names has gone');
});
