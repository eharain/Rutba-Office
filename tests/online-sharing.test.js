// Two people signed in at once, over HTTP, with the drive, the sign-in and the
// document engines all as a server runs them: a link made, accepted, used, and
// what is refused to everybody it was not meant for.

import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { after, test } from 'node:test';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { openIdSignIn } from '@rutba/office-online/signin';
import { createOnlineOffice } from '../packages/office-online/src/index.js';
import { driveStorage } from '../packages/office-online/src/drive.js';
import { memoryLeases, openAccess } from '../packages/office-online/src/parts.js';
import { PARCEL, pack, unpack } from '../packages/office-online/src/wire.js';
import { startProvider } from '../apps/online/verify/provider.js';

const top = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-sharing-'));
const letter = fs.readFileSync(new URL('corpus-public/docx/letter.docx', import.meta.url));
const ORIGIN = 'https://office.test';
const provider = await startProvider({ people: { anna: { name: 'Anna Bell' }, ben: { name: 'Ben Carr' }, cara: { name: 'Cara Dee' } }, redirects: [`${ORIGIN}/auth/callback`] });
const logged = [];
// Short leases, so that a window hears within a second or two that it has lost its file.
const leases = memoryLeases({ ms: 3000 });
const storage = driveStorage({ folder: path.join(top, 'files'), leases });
const signIn = await openIdSignIn({ origin: ORIGIN, home: '/office', data: path.join(top, 'data'), providers: [{ name: 'Test account', issuer: provider.issuer, client: provider.client }], people: { who: 'anybody' }, log: (l) => logged.push(String(l)) });
const office = await createOnlineOffice({ data: path.join(top, 'data'), mount: '/office', origin: ORIGIN, identity: signIn.identity, access: openAccess(), storage, leases, log: (l) => logged.push(String(l)) });
signIn.onEnd((person) => office.end(person));
const { port } = (await office.listen({ port: 0, before: signIn.handle })).address();
after(async () => {
  await office.close();
  await signIn.close();
  storage.close();
  await provider.close();
  await removeTree(top);
});

function browser() {
  const jar = new Map();
  const b = {
    jar,
    /** One request, with the cookies this browser has. A page's own are sent with the header only a page of ours can send. */
    ask: (method, address, { headers = {}, body = null, page = true, signal } = {}) => new Promise((resolve, reject) => {
      const req = http.request({ port, host: '127.0.0.1', method, path: address, signal, headers: { cookie: [...jar].map(([k, v]) => `${k}=${v}`).join('; '), ...(page ? { origin: ORIGIN, 'x-office-request': '1' } : {}), ...headers } }, (res) => {
        for (const line of res.headers['set-cookie'] || []) {
          const [, name, value] = /^([^=]+)=([^;]*)/.exec(line);
          if (/Max-Age=0/.test(line)) jar.delete(name); else jar.set(name, value);
        }
        const parts = [];
        res.on('data', (p) => parts.push(p));
        res.on('error', reject);
        res.on('end', () => {
          const bytes = Buffer.concat(parts);
          const type = String(res.headers['content-type']);
          resolve({ status: res.statusCode, to: res.headers.location, bytes, headers: res.headers, value: type === PARCEL ? unpack(bytes) : type.startsWith('application/json') ? JSON.parse(bytes) : null });
        });
      });
      req.on('error', reject);
      req.end(body);
    }),
    get: async (at) => b.ask('GET', `/office/api/${at}`),
    post: async (at, json) => b.ask('POST', `/office/api/${at}`, { body: JSON.stringify(json) }),
    good: async (at, json) => {
      const got = await (json ? b.post(at, json) : b.get(at));
      assert.equal(got.status, 200, `${at}: ${got.bytes}`);
      return got.value;
    },
    /** From a page of ours to the provider and back. Answers where the browser ends. */
    async signIn(who, address = '/office/') {
      const sent = await b.ask('GET', address, { page: false });
      assert.equal(sent.status, 303, String(sent.bytes));
      const began = await b.ask('GET', sent.to.replace(ORIGIN, ''), { page: false });
      const there = await fetch(`${began.to}&who=${who}`, { redirect: 'manual' });
      const back = await b.ask('GET', there.headers.get('location').replace(ORIGIN, ''), { page: false });
      return back.to;
    },
    upload: async (name, folder = null) => {
      const got = await b.ask('POST', `/office/api/upload${folder ? `?folder=${folder}` : ''}`, { headers: { 'x-office-name': encodeURIComponent(name) }, body: letter });
      assert.equal(got.status, 200, String(got.bytes));
      return { ...got.value, id: got.value.path.split('/')[2] };
    },
    async window() {
      const { id } = await b.good('window', { app: 'word' });
      const heard = [];
      const live = http.get({ port, host: '127.0.0.1', path: '/office/api/events', headers: { cookie: [...jar].map(([k, v]) => `${k}=${v}`).join('; '), 'x-office-window': id } }, (res) => {
        let rest = '';
        res.setEncoding('utf8').on('data', (t) => {
          const lines = (rest + t).split('\n');
          rest = lines.pop();
          heard.push(...lines.map((l) => JSON.parse(l)));
        }).on('error', () => {});
      }).on('error', () => {});
      const call = (name, payload) => b.ask('POST', `/office/api/call/${name.replace('.', '/')}`, { headers: { 'x-office-window': id, 'content-type': PARCEL }, body: Buffer.from(pack(payload)) });
      return { id, heard, live, call, ok: async (name, payload) => {
        const got = await call(name, payload);
        assert.equal(got.status, 200, `${name}: ${String(got.bytes).slice(0, 200)}`);
        // A refused call is answered in the parcel it came in.
        return got.value;
      } };
    },
  };
  return b;
}
const until = async (what, ms = 10000) => {
  for (const end = Date.now() + ms; !(await what());) {
    if (Date.now() > end) assert.fail(`it did not happen in time\n${logged.join('\n')}`);
    await new Promise((r) => { setTimeout(r, 25); });
  }
};
const refused = async (asked, status, code) => {
  const got = await asked;
  assert.equal(got.status, status, String(got.bytes).slice(0, 300));
  if (code) assert.equal(got.value.error.code, code);
  return got.value?.error.message;
};
const secretOf = (link) => link.slice(link.lastIndexOf('/') + 1);

const [anna, ben, cara] = [browser(), browser(), browser()];
await anna.signIn('anna');
await cara.signIn('cara');

test('a link is opened, signed in for, looked at, accepted, and both sides see it', async () => {
  const f = await anna.upload('Plan.docx');
  const made = await anna.good('invite', { id: f.id, may: 'edit', days: 7 });
  assert.match(made.link, /^https:\/\/office\.test\/office\/join\/[\w-]{43}$/);
  assert.equal(made.links.length, 1);
  assert.equal(JSON.stringify((await anna.good(`sharing?id=${f.id}`))).includes(secretOf(made.link)), false);

  // Signing in on the way comes back to the invitation and to nowhere else.
  const back = await ben.signIn('ben', made.link.slice(ORIGIN.length));
  assert.equal(back.replace(ORIGIN, ''), made.link.slice(ORIGIN.length));
  const page = await ben.ask('GET', back.replace(ORIGIN, ''), { page: false });
  assert.equal(page.status, 200);
  assert.match(String(page.bytes), /src="\/office\/online\/start\.js"/);
  assert.equal(page.headers['referrer-policy'], 'no-referrer');
  assert.equal(String(page.bytes).includes('Plan'), false);

  const secret = secretOf(made.link);
  const said = await ben.good('invitation', { secret });
  assert.deepEqual([said.name, said.may, said.owner, said.id], ['Plan.docx', 'edit', 'Anna Bell', null]);
  assert.equal((await ben.good('files?in=shared')).nodes.length, 0);
  assert.equal((await ben.good('accept', { secret })).id, f.id);
  assert.deepEqual((await ben.good('files?in=shared')).nodes.map((n) => [n.name, n.may, n.owner]), [['Plan.docx', 'edit', 'Anna Bell']]);
  const now = await anna.good(`sharing?id=${f.id}`);
  assert.deepEqual([now.people.map((p) => [p.name, p.may]), now.links], [[['Ben Carr', 'edit']], []]);

  // Once: not for the next person, and Ben, who has it, is only told so.
  await refused(cara.post('accept', { secret }), 404, 'not-found');
  await refused(cara.get(`download?file=${encodeURIComponent(f.path)}`), 404);
});

test('a link withdrawn is no good, and says no more than one never made', async () => {
  const f = await anna.upload('Withdrawn.docx');
  const made = await anna.good('invite', { id: f.id, may: 'view', days: 1 });
  assert.equal((await anna.good('withdraw', { id: f.id, link: made.id })).links.length, 0);
  const one = await refused(ben.post('accept', { secret: secretOf(made.link) }), 404);
  const other = await refused(ben.post('accept', { secret: 'x'.repeat(43) }), 404);
  assert.equal(one, other);
  for (const days of [0, 91, 1.5, '7', null]) await refused(anna.post('invite', { id: f.id, may: 'view', days }), 400);
  await refused(anna.post('invite', { id: f.id, may: 'own', days: 1 }), 400);
});

test('nobody but the owner sees or changes who has it, and nobody is added by an id', async () => {
  const f = await anna.upload('Mine.docx');
  const benId = (await anna.good(`sharing?id=${(await ben.good('files?in=shared')).nodes[0].id}`)).people[0].id;
  await refused(anna.post('share', { id: f.id, with: benId, may: 'edit' }), 404);
  await refused(ben.get(`download?file=${encodeURIComponent(f.path)}`), 404);
  for (const [at, more] of [['invite', { may: 'edit', days: 1 }], ['share', { with: benId, may: 'edit' }], ['unshare', { with: benId }], ['withdraw', { link: 'x' }]]) {
    await refused(cara.post(at, { id: f.id, ...more }), 404);
  }
  await refused(cara.get(`sharing?id=${f.id}`), 404);
  // One who has it is told that it is not theirs to say.
  const { nodes: [shared] } = await ben.good('files?in=shared');
  await refused(ben.post('invite', { id: shared.id, may: 'edit', days: 1 }), 403);
  await refused(ben.get(`sharing?id=${shared.id}`), 403);
});

test('a shared folder shows nothing above it or beside it', async () => {
  const root = (await anna.good('start')).top.id;
  const outer = await anna.good('folder', { folder: root, name: 'Outer' });
  const inner = await anna.good('folder', { folder: outer.id, name: 'Inner' });
  await anna.upload('Beside.docx', outer.id);
  await anna.upload('Inside.docx', inner.id);
  await ben.good('accept', { secret: secretOf((await anna.good('invite', { id: inner.id, may: 'view', days: 1 })).link) });
  const seen = await ben.good(`files?folder=${inner.id}`);
  assert.deepEqual(seen.nodes.map((n) => n.name), ['Inside.docx']);
  assert.equal(JSON.stringify(seen).includes('Outer'), false);
  assert.equal(JSON.stringify(seen).includes(outer.id), false);
  await refused(ben.get(`files?folder=${outer.id}`), 404);
  assert.equal((await ben.good('files?q=Beside')).nodes.length, 0);
});

test('a viewer opens a file and cannot save it', async () => {
  const f = await anna.upload('Look.docx');
  await ben.good('accept', { secret: secretOf((await anna.good('invite', { id: f.id, may: 'view', days: 1 })).link) });
  await refused(ben.post('rename', { id: f.id, name: 'Taken' }), 403);
  await refused(ben.post('trash', { id: f.id }), 403);
  const win = await ben.window();
  const doc = await win.ok('doc.open', { path: f.path, kind: 'doc' });
  await win.call('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Mine now. ' }] });
  const saved = await win.call('doc.save', { id: doc.id });
  assert.notEqual(saved.status, 200);
  assert.equal((await anna.good(`versions?file=${encodeURIComponent(f.path)}`)).versions.length, 1);
  win.live.destroy();
});

test('taken off with the file open: the window is told why, nothing is saved, and the work can be kept', async () => {
  const f = await anna.upload('Together.docx');
  await ben.good('accept', { secret: secretOf((await anna.good('invite', { id: f.id, may: 'edit', days: 1 })).link) });
  const win = await ben.window();
  const doc = await win.ok('doc.open', { path: f.path, kind: 'doc' });
  await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'By Ben. ' }] });
  await win.ok('doc.save', { id: doc.id });
  const { versions } = await anna.good(`versions?file=${encodeURIComponent(f.path)}`);
  assert.deepEqual([versions.length, versions[0].by], [2, 'Ben Carr']);

  await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'More. ' }] });
  const { people: [{ id: benId }] } = await anna.good(`sharing?id=${f.id}`);
  assert.equal((await anna.good('unshare', { id: f.id, with: benId })).people.length, 0);
  assert.notEqual((await win.call('doc.save', { id: doc.id })).status, 200);
  await until(() => win.heard.some((m) => m.event === 'online:lease-lost' && m.data?.may === false));
  assert.equal((await anna.good(`versions?file=${encodeURIComponent(f.path)}`)).versions.length, 2);
  await refused(ben.get(`download?file=${encodeURIComponent(f.path)}`), 404);
  assert.match((await win.ok('doc.save', { id: doc.id, path: '/new/Kept.docx' })).path, /Kept\.docx$/);

  // Anna has the file for herself again at once.
  const hers = await anna.window();
  await hers.ok('doc.open', { path: f.path, kind: 'doc' });
  hers.live.destroy();
  win.live.destroy();
});

test('one person’s window, drawings and session are nothing to another', async () => {
  const win = await anna.window();
  const as = (b, id) => b.ask('POST', '/office/api/call/doc/list', { headers: { 'x-office-window': id, 'content-type': PARCEL }, body: Buffer.from(pack({})) });
  assert.notEqual((await as(ben, win.id)).status, 200);
  assert.notEqual((await ben.ask('GET', '/office/api/events?once=1', { headers: { 'x-office-window': win.id } })).status, 200);
  // Another site can carry the cookie and nothing else.
  assert.equal((await anna.ask('POST', '/office/api/invite', { page: false, headers: { origin: 'https://evil.test' }, body: '{}' })).status, 403);
  win.live.destroy();
});

test('signed out: the page is told where to go, the work waits, and signing in again finds it', async () => {
  const f = await cara.upload('Draft.docx');
  const win = await cara.window();
  const doc = await win.ok('doc.open', { path: f.path, kind: 'doc' });
  await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Not saved. ' }] });
  const { signOut, person } = await cara.good('start');
  assert.equal(person.name, 'Cara Dee');
  const old = new Map(cara.jar);
  const out = await cara.ask('POST', signOut, { body: '{}' });
  assert.equal(out.status, 200);
  assert.ok(out.value.go.startsWith(provider.issuer));
  await refused(cara.get('start'), 401, 'sign-in');
  for (const [k, v] of old) cara.jar.set(k, v);
  await refused(cara.get('start'), 401, 'sign-in');
  cara.jar.clear();
  // Everything was let go: the file can be opened at once, and the copy is there.
  await cara.signIn('cara');
  await until(async () => (await cara.good('start')).recovery.some((r) => r.name === 'Draft.docx'));
  win.live.destroy();
});

test('somebody who tries link after link is stopped, and only they are', async () => {
  const f = await anna.upload('Guess.docx');
  const { link } = await anna.good('invite', { id: f.id, may: 'view', days: 1 });
  let last;
  for (let i = 0; i < 21; i += 1) last = await cara.post('invitation', { secret: `${'y'.repeat(41)}${10 + i}` });
  assert.equal(last.status, 429);
  await refused(cara.post('accept', { secret: secretOf(link) }), 429, 'too-many');
  assert.equal((await ben.good('invitation', { secret: secretOf(link) })).name, 'Guess.docx');
  assert.equal(logged.some((l) => l.includes(secretOf(link))), false);
});
