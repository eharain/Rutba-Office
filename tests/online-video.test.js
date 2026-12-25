// Video online, the server's half: a project and a film are kept as the page
// made them, what goes beside a film never takes its place, and no page of
// this server may ask for a camera, a microphone or the screen.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { createOnlineOffice } from '../packages/office-online/src/index.js';
import { developmentParts } from '../packages/office-online/src/parts.js';
import { APPS } from '../packages/office-online/src/policy.js';
import { PARCEL, pack, unpack } from '../packages/office-online/src/wire.js';

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-video-')));
const SITE = 'https://office.test';
const MB = 1024 * 1024;
const open = [];

/** A server with a drive of its own. A file with "look" in its name may only be looked at, and `barred` names who may not use Video. */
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
  const access = { may: async ({ person, app }) => (app === 'video' && barred.includes(person.name.split(' ')[0]) ? { message: 'Video is not part of your plan.' } : true) };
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

async function windowFor(at, app = 'video', { person = 'ann', file = null } = {}) {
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

test('a project and a film are kept as new files, and saved again over the version they were read at', async () => {
  const w = await windowFor(main);
  assert.deepEqual(w.limits.big, ['fs.write', 'doc.keepCopy']);
  for (const name of ['holiday.rvid', 'holiday.mp4', 'holiday.webm']) {
    const made = await w.ok('fs.write', { path: `/new/${name}`, bytes: some(1) });
    assert.equal(made.path.split('/').pop(), name);
    const next = await w.ok('fs.write', { path: made.path, bytes: some(2), base: made.version });
    await w.no('fs.write', { path: made.path, bytes: some(3), base: made.version }, 'conflict');
    assert.deepEqual([...(await fetched(main, next.path)).bytes], [...some(2)]);
  }
  await w.close();
});

test('what goes beside a film is a file of its own, and never takes the film\'s place', async () => {
  const w = await windowFor(main);
  const film = await w.ok('fs.write', { path: '/new/talk.mp4', bytes: some(1) });
  const id = film.path.split('/')[2];
  for (const name of ['talk.srt', 'talk.vtt', 'talk.chapters.txt', 'talk.figures.json', 'talk.cover.jpg']) {
    const made = await w.ok('fs.write', { path: `/new/${name}`, bytes: some(2) });
    assert.notEqual(made.path.split('/')[2], id);
    // Asked for by the film's own path: the file beside it, saved over the second time.
    const beside = await w.ok('fs.write', { path: `/f/${id}/${name}`, bytes: some(3) });
    assert.equal(beside.path, made.path);
    assert.deepEqual([...(await fetched(main, made.path)).bytes], [...some(3)]);
    // And the film's path under another ending is no file at all.
    assert.equal((await ask(main, 'GET', `/api/stat?file=${encodeURIComponent(`/f/${id}/${name}`)}`)).status, 404);
  }
  assert.equal((await ask(main, 'GET', `/api/stat?file=${encodeURIComponent(film.path)}`)).value.size, 64);
  const fresh = await w.ok('fs.write', { path: `/f/${id}/talk.png`, bytes: some(5) });
  assert.notEqual(fresh.path.split('/')[2], id);
  assert.deepEqual([...(await fetched(main, film.path)).bytes], [...some(1)]);
  // Nor does a film take the place of something else, whatever the page calls it.
  const plan = (await put(main, 'plan.txt', Buffer.from('a plan'))).value.path;
  await w.no('fs.write', { path: `/f/${plan.split('/')[2]}/plan.mp4`, bytes: some(4) }, 'bad-request');
  const doc = (await put(main, 'plan.docx', Buffer.from('a plan'))).value.path;
  await w.no('fs.write', { path: `/f/${doc.split('/')[2]}/plan.mp4`, bytes: some(4) }, 'desktop-only');
  for (const at of ['/new/plan.docx', '/new/page.html', '/new/noending', '/new/run.exe']) await w.no('fs.write', { path: at, bytes: some(1) }, 'desktop-only');
  for (const at of ['C:\\a.mp4', '/etc/a.mp4', '/new/../../a.mp4', '/local/1/a.mp4', '/scratch/1/a.mp4']) await w.no('fs.write', { path: at, bytes: some(1) }, 'not-found');
  await w.close();
});

test('the scratch file is the page\'s own, and only Video has one', async () => {
  const w = await windowFor(main);
  const scratch = ['temp', 'append', 'patch', 'cut', 'keepTemp', 'dropTemp'];
  for (const name of scratch) {
    assert.ok(w.contract.methods.fs.includes(name), name);
    // The page answers these. The server has no answer of its own to give.
    assert.notEqual((await w.call(`fs.${name}`, { path: '/new/a.mp4', to: '/new/a.mp4' })).status, 200, name);
  }
  assert.ok(!w.contract.methods.print.includes('picture') && !w.contract.methods.capture && !w.contract.methods.speech);
  for (const app of ['word', 'image']) {
    const other = await windowFor(main, app);
    for (const name of scratch) assert.ok(!other.contract.methods.fs.includes(name), `${app} ${name}`);
    await other.no('fs.write', { path: '/new/a.mp4', bytes: some(1) }, 'desktop-only');
    await other.close();
  }
  await w.close();
});

test('a file is looked at before it is fetched, by those who may have it', async () => {
  const film = (await put(main, 'long.mp4', some(1, 900))).value.path;
  const stat = (file, person = 'ann') => ask(main, 'GET', `/api/stat?file=${encodeURIComponent(file)}`, { person });
  const said = await stat(film);
  assert.deepEqual([said.status, said.value.name, said.value.size, said.value.path], [200, 'long.mp4', 900, film]);
  assert.equal((await stat(film, 'bob')).status, 404);
  assert.equal((await stat(film, '')).status, 401);
  for (const at of ['/new/a.mp4', '/local/1/a.mp4', 'C:\\a.mp4', '']) assert.equal((await stat(at)).status, 404, at);
});

test('somebody who may not use Video keeps, saves and sends up nothing of it', async () => {
  const at = await start('barred', { barred: ['cat'] });
  assert.equal((await ask(at, 'POST', '/api/window', { person: 'cat', body: JSON.stringify({ app: 'video' }) })).status, 403);
  assert.equal((await put(at, 'a.mp4', some(1), 'cat')).status, 403);
  assert.equal((await put(at, 'a.png', some(1), 'cat')).status, 200);
});

test('a project not saved is there again, for its own person and in Video alone', async () => {
  const w = await windowFor(main);
  await w.ok('doc.keepCopy', { key: 'k', kind: 'video', name: 'trip', path: null, bytes: some(3) });
  await w.leave();
  const [copy, ...more] = await recovery(main);
  assert.deepEqual([copy.app, copy.name, more.length], ['video', 'trip', 0]);
  const pictures = await windowFor(main, 'image');
  await pictures.no('doc.readCopy', { file: copy.file }, 'not-found');
  const bob = await windowFor(main, 'video', { person: 'bob' });
  await bob.no('doc.readCopy', { file: copy.file }, 'not-found');
  const again = await windowFor(main);
  const got = await again.ok('doc.readCopy', { file: copy.file });
  assert.deepEqual([[...got.bytes], got.kind, got.path], [[...some(3)], 'video', null]);
  assert.deepEqual(await again.ok('doc.dropCopy', { key: 'k' }), { dropped: true });
  for (const x of [pictures, bob, again]) await x.close();
  assert.deepEqual(await recovery(main), []);
});

test('no page may ask for the camera, the microphone or the screen', async () => {
  const refused = (res, at) => {
    assert.match(String(res.headers['content-type']), /^text\/html/, at);
    const said = String(res.headers['permissions-policy']);
    for (const what of ['camera', 'microphone', 'display-capture']) assert.ok(said.split(', ').includes(`${what}=()`), `${at}: ${said}`);
    assert.doesNotMatch(said, /self|\*/);
  };
  const film = (await put(main, 'seen.mp4', some(1))).value.path;
  const pages = ['/', ...Object.keys(APPS).map((app) => `/edit?app=${app}`), `/edit?app=video&file=${encodeURIComponent(film)}`, '/edit?app=recorder', '/edit?app=live', '/source', '/nothing-here'];
  for (const at of pages) refused(await ask(main, 'GET', at), at);
  for (const at of ['/', '/edit?app=video']) refused(await ask(main, 'GET', at, { person: '' }), `${at}, not signed in`);
});
