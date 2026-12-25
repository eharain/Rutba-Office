// The online version over HTTP: a document made, saved, found and opened again;
// and everything one person might try against another, or against the server.

import test, { describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { createOnlineOffice } from '../packages/office-online/src/index.js';
import { idOf } from '../packages/office-online/src/http.js';
import { developmentParts } from '../packages/office-online/src/parts.js';
import { ZipEntry, readZip, writeZip } from '../packages/ooxml/src/index.js';
import { PARCEL, pack, unpack } from '../packages/office-online/src/wire.js';

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-server-')));
const corpus = (name) => fs.readFileSync(new URL(`corpus-public/${name}`, import.meta.url));
const SITE = 'https://office.test';
const MB = 1024 * 1024;
const offices = [];
const drives = [];

/** Who a test's person is to the server: the header is all there is to signing in. */
const whoIs = (name) => ({ issuer: 'https://login.test', subject: name, name: `${name} Example` });
const personOf = (name) => ({ ...whoIs(name), id: idOf(whoIs(name)) });

async function start(name, { limits = {}, over = null, total = null, ...more } = {}) {
  const files = path.join(base, name, 'files');
  const data = path.join(base, name, 'data');
  fs.mkdirSync(files, { recursive: true });
  const identity = { who: async ({ req }) => (req.headers['x-test-person'] ? whoIs(req.headers['x-test-person']) : null) };
  const said = [];
  const parts = developmentParts({ folder: files, identity, total });
  drives.push(parts.storage);
  const settings = { data, mount: '/office', origin: SITE, ...parts, ...over?.(parts), limits, log: (l) => said.push(l), ...more };
  const office = await createOnlineOffice(settings);
  offices.push(office);
  const server = await office.listen({ port: 0 });
  return { office, server, said, files, data, parts, settings, port: server.address().port };
}
test.after(async () => {
  await Promise.all(offices.map((o) => o.close()));
  for (const drive of drives) drive.close();
  fs.rmSync(base, { recursive: true, force: true, maxRetries: 5 });
});

/** The same data and the same drive under a new server. */
async function restarted(at) {
  at.parts.storage.close();
  const parts = developmentParts({ folder: at.files, identity: at.settings.identity });
  drives.push(parts.storage);
  const office = await createOnlineOffice({ ...at.settings, ...parts });
  offices.push(office);
  return { ...at, office, parts, port: (await office.listen({ port: 0 })).address().port };
}

/** One request with exactly these headers, as a program that is no browser could send it. */
function ask({ port }, method, at, { headers = {}, body = null, person = 'ann', from = SITE } = {}) {
  return new Promise((resolve, reject) => {
    const req = http.request({ port, host: '127.0.0.1', method, path: `/office${at}`, headers: { ...(person ? { 'x-test-person': person } : {}), ...(from ? { origin: from, 'x-office-request': '1' } : {}), ...headers } }, (res) => {
      const parts = [];
      res.on('data', (b) => parts.push(b));
      res.on('end', () => {
        const bytes = Buffer.concat(parts);
        const type = String(res.headers['content-type']);
        resolve({ status: res.statusCode, headers: res.headers, bytes, value: type === PARCEL ? unpack(bytes) : type.startsWith('application/json') ? JSON.parse(bytes) : null });
      });
      res.on('error', reject);
    });
    req.on('error', reject);
    req.end(body);
  });
}

async function windowFor(at, app = 'word', person = 'ann') {
  const made = await ask(at, 'POST', '/api/window', { person, body: JSON.stringify({ app }) });
  assert.equal(made.status, 200, made.bytes.toString() + at.said.join('\n'));
  const { id } = made.value;
  const heard = [];
  const live = http.get({ port: at.port, host: '127.0.0.1', path: '/office/api/events', headers: { 'x-test-person': person, 'x-office-window': id } }, (res) => {
    res.setEncoding('utf8');
    let rest = '';
    res.on('data', (t) => {
      const lines = (rest + t).split('\n');
      rest = lines.pop();
      for (const l of lines) heard.push(JSON.parse(l));
    });
    res.on('error', () => {});
  });
  live.on('error', () => {});
  const call = async (name, payload = {}, by = person) => ask(at, 'POST', `/api/call/${name.replace('.', '/')}`, { person: by, headers: { 'x-office-window': id, 'content-type': PARCEL }, body: Buffer.from(pack(payload)) });
  const ok = async (name, payload) => {
    const got = await call(name, payload);
    assert.equal(got.status, 200, `${name}: ${got.bytes.toString().slice(0, 300)}`);
    return got.value;
  };
  return { id, heard, live, call, ok };
}
const put = (at, name, bytes, person = 'ann') => ask(at, 'POST', '/api/upload', { person, headers: { 'x-office-name': encodeURIComponent(name) }, body: bytes });
const until = async (what, ms = 8000) => {
  const end = Date.now() + ms;
  while (!(await what())) {
    if (Date.now() > end) assert.fail('it did not happen in time');
    await new Promise((r) => { setTimeout(r, 25); });
  }
};

/** The id of a file that was put there. */
const idIn = (sent) => sent.value.path.split('/')[2];

const main = await start('main');

// Each has a server and people of its own, but for the first four, which share one and so take turns.
describe('the online server', { concurrency: 4 }, () => {
  describe('on one server', { concurrency: 1 }, () => {
    test('a letter and a workbook are sent up, changed, saved, closed and opened again', async () => {
      const letter = await put(main, 'Letter to Zoë.docx', corpus('docx/letter.docx'));
      assert.equal(letter.status, 200);
      const win = await windowFor(main);
      const doc = await win.ok('doc.open', { path: letter.value.path, kind: 'doc' });
      assert.equal(doc.path, letter.value.path);
      assert.ok(doc.model);
      await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Written online. ' }] });
      assert.equal((await win.ok('doc.meta', { id: doc.id })).dirty, true);
      const saved = await win.ok('doc.save', { id: doc.id });
      assert.equal(saved.dirty, false);
      const copy = await win.ok('doc.save', { id: doc.id, path: '/new/Copy.docx' });
      assert.match(copy.path, /^\/f\/[^/]+\/Copy\.docx$/);
      const pdf = await win.ok('print.pdf', { id: doc.id, path: '/new/Copy.pdf' });
      assert.match(pdf.path, /Copy\.pdf$/);
      const got = await ask(main, 'GET', `/api/download?file=${encodeURIComponent(pdf.path)}`, { from: null });
      assert.equal(got.bytes.subarray(0, 5).toString(), '%PDF-');
      assert.match(got.headers['content-disposition'], /^attachment; /);
      await win.ok('doc.close', { id: doc.id });
      const again = await win.ok('doc.open', { path: letter.value.path, kind: 'doc' });
      assert.match(JSON.stringify(again.model), /Written online/);
      await win.ok('doc.close', { id: again.id });
      const versions = await ask(main, 'GET', `/api/versions?file=${encodeURIComponent(letter.value.path)}`);
      assert.equal(versions.value.versions.length, 2);
      const old = await win.ok('doc.open', { path: versions.value.versions[1].path, kind: 'doc' });
      assert.equal(old.readOnly, true);
      assert.doesNotMatch(JSON.stringify(old.model), /Written online/);
      assert.equal((await win.call('doc.save', { id: old.id })).value.error.code, 'read-only');

      const budget = await put(main, 'budget.xlsx', corpus('xlsx/budget.xlsx'));
      const sheets = await windowFor(main, 'sheets');
      const book = await sheets.ok('doc.open', { path: budget.value.path, kind: 'sheet' });
      await sheets.ok('doc.apply', { id: book.id, ops: [{ op: 'setCell', row: 1, col: 1, value: '=6*7' }] });
      await sheets.ok('doc.save', { id: book.id });
      await sheets.ok('doc.close', { id: book.id });
      const reopened = await sheets.ok('doc.open', { path: budget.value.path, kind: 'sheet' });
      const paper = await sheets.ok('print.pdf', { id: reopened.id, path: '/new/budget.pdf' });
      const page = await ask(main, 'GET', `/print/${paper.print}`, { from: null });
      assert.match(page.bytes.toString(), />42</);
      assert.match(page.headers['content-security-policy'], /sandbox allow-modals allow-scripts$/);
      const list = await ask(main, 'GET', '/api/files');
      assert.deepEqual(list.value.nodes.map((f) => f.name).sort(), ['Copy.docx', 'Copy.pdf', 'Letter to Zoë.docx', 'budget.xlsx']);
      // Nothing sent, and nothing in a stored file, says where the server keeps things.
      const stored = readZip((await ask(main, 'GET', `/api/download?file=${encodeURIComponent(list.value.nodes.find((f) => f.name === 'Copy.docx').path)}`)).bytes);
      const inside = stored.entries.map((e) => e.data.toString('latin1')).join('\n');
      assert.match(inside, /Written online/);
      assert.doesNotMatch(inside, /scratch|people|rutba-online-server/);
      sheets.live.destroy();
      win.live.destroy();
    });

    test('another person gets the same answer for what is somebody else\'s and for what is not there', async () => {
      const mine = (await put(main, 'secret.docx', corpus('docx/office-showcase.docx'))).value;
      const ann = await windowFor(main);
      const ben = await windowFor(main, 'word', 'ben');
      const doc = await ann.ok('doc.open', { path: mine.path, kind: 'doc' });
      await ann.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'x' }] });
      const held = await ann.ok('doc.asset', { id: doc.id, ref: 'word/document.xml' });
      const picture = /^\/office\/blob\/([\w-]+)$/.exec(held.url)?.[1];
      assert.ok(picture, held.url);
      assert.equal((await ask(main, 'GET', `/blob/${picture}`, { from: null })).headers['x-content-type-options'], 'nosniff');
      const same = async (theirs, nothing) => {
        const [a, b] = [await theirs, await nothing];
        assert.ok(a.status >= 400, `answered ${a.status}`);
        assert.deepEqual([a.status, a.bytes.toString()], [b.status, b.bytes.toString()]);
      };
      const other = { person: 'ben', from: null };
      await same(ask(main, 'GET', `/blob/${picture}`, other), ask(main, 'GET', '/blob/w9-999', other));
      await same(ask(main, 'GET', `/api/download?file=${encodeURIComponent(mine.path)}`, other), ask(main, 'GET', '/api/download?file=/f/none/none.docx', other));
      await same(ask(main, 'GET', `/api/versions?file=${encodeURIComponent(mine.path)}`, { person: 'ben' }), ask(main, 'GET', '/api/versions?file=/f/none/none.docx', { person: 'ben' }));
      await same(ben.call('doc.open', { path: mine.path, kind: 'doc' }), ben.call('doc.open', { path: '/f/none/none.docx', kind: 'doc' }));
      // His own window and her document; her window and his name on it.
      for (const name of ['doc.model', 'doc.save', 'doc.close', 'doc.undo', 'print.preview']) {
        await same(ben.call(name, { id: doc.id }), ben.call(name, { id: 'd999' }));
      }
      await same(ann.call('doc.model', { id: doc.id }, 'ben'), ask(main, 'POST', '/api/call/doc/model', { person: 'ben', headers: { 'x-office-window': 'f'.repeat(32), 'content-type': PARCEL }, body: Buffer.from(pack({ id: doc.id })) }));
      assert.equal((await ask(main, 'GET', '/api/events', { person: 'ben', headers: { 'x-office-window': ann.id } })).status, 410);
      assert.equal((await ask(main, 'POST', '/api/window/close', { person: 'ben', headers: { 'x-office-window': ann.id } })).status, 410);
      const job = (await ann.ok('print.document', { id: doc.id })).print;
      await same(ask(main, 'GET', `/print/${job}`, other), ask(main, 'GET', '/print/none', other));
      assert.equal((await ask(main, 'GET', `/print/${job}`, { from: null })).status, 200);
      assert.deepEqual((await ask(main, 'GET', '/api/files', { person: 'ben' })).value.nodes, []);
      // One of her own windows does not reach into another either.
      const second = await windowFor(main);
      assert.equal((await second.call('doc.model', { id: doc.id })).status, 404);
      // An unsaved document's recovery copy is hers alone.
      ann.live.destroy();
      await ask(main, 'POST', '/api/window/leave', { headers: { 'x-office-window': ann.id } });
      const kept = await second.ok('doc.recoverable');
      assert.equal(kept.length, 1);
      assert.equal(kept[0].name, 'secret.docx');
      await same(ben.call('doc.recover', { file: kept[0].file }), ben.call('doc.recover', { file: '/r/none/none.docx' }));
      assert.deepEqual(await ben.ok('doc.recoverable'), []);
      const back = await second.ok('doc.recover', { file: kept[0].file });
      assert.equal(back.dirty, true);
      assert.equal(back.path, mine.path);
      await second.ok('doc.save', { id: back.id });
      await until(async () => !(await second.ok('doc.recoverable')).length);
      second.live.destroy();
      ben.live.destroy();
    });

    test('a path on the server is never a name for anything', async () => {
      const win = await windowFor(main);
      fs.writeFileSync(path.join(base, 'outside.docx'), corpus('docx/letter.docx'));
      const paths = [path.join(base, 'outside.docx'), 'C:\\Windows\\win.ini', '/etc/passwd', '../../outside.docx', '/f/../outside.docx', '/f/%2e%2e/outside.docx', '\\\\localhost\\c$\\x.docx', 'file:///etc/passwd', '/t/x/../../y.docx', '/new/../../x.docx', '\0'];
      const doc = await win.ok('doc.new', { kind: 'word' });
      for (const p of paths) {
        assert.ok((await win.call('doc.open', { path: p, kind: 'doc' })).status >= 400, p);
        assert.ok((await win.call('doc.recover', { file: p })).status >= 400, p);
        assert.ok((await win.call('doc.compare', { original: p, revised: p })).status >= 400, p);
        assert.ok((await ask(main, 'GET', `/api/download?file=${encodeURIComponent(p)}`, { from: null })).status >= 400, p);
      }
      for (const p of paths.filter((x) => !x.startsWith('/new/'))) {
        assert.ok((await win.call('doc.save', { id: doc.id, path: p })).status >= 400, p);
        assert.ok((await win.call('doc.export', { id: doc.id, format: 'txt', path: p })).status >= 400, p);
      }
      const odd = await win.call('doc.save', { id: doc.id, path: '/new/..%2F..%2Fescaped.docx' });
      assert.equal(odd.status, 200);
      assert.match(odd.value.path, /^\/f\/[\w-]+\/[^/\\]+$/);
      assert.equal(fs.existsSync(path.join(base, 'escaped.docx')), false);
      for (const at of ['/../package.json', '/%2e%2e/package.json', '/preload.cjs', '/online/../../package.json', '/chunks/', '/constructor', '/api/constructor', '/api/call/constructor/call', '/api/call/doc/constructor']) {
        assert.ok((await ask(main, 'GET', at)).status >= 400, at);
      }
      const sheet = await win.ok('doc.new', { kind: 'sheets' });
      assert.equal((await win.call('doc.apply', { id: sheet.id, ops: [{ op: 'previewQuery', source: { kind: 'csv', path: path.join(base, 'x.csv') } }] })).value.error.code, 'desktop-only');
      for (const name of ['fs.write', 'shell.openPath', 'mail.send', 'doc.constructor']) assert.equal((await win.call(name)).value.error.code, 'desktop-only', name);
      assert.equal((await win.call('doc.mailMerge', { id: doc.id, action: 'attach', path: path.join(base, 'x.csv') })).value.error.code, 'desktop-only');
      win.live.destroy();
    });

    test('requests from other sites, without a person or without the program\'s header are refused', async () => {
      const body = JSON.stringify({ app: 'word' });
      const status = async (o) => (await ask(main, 'POST', '/api/window', { body, ...o })).status;
      assert.equal(await status({ from: 'https://elsewhere.test' }), 403);
      assert.equal(await status({ from: 'null' }), 403);
      assert.equal(await status({ from: null }), 403);
      assert.equal(await status({ headers: { 'sec-fetch-site': 'same-site' } }), 403);
      assert.equal(await status({ person: null }), 401);
      for (const at of ['/api/files', '/api/start', '/api/events']) assert.equal((await ask(main, 'GET', at, { from: null })).status, 403, at);
      for (const at of ['/api/download?file=/f/a/a.docx', '/print/x', '/blob/x', '/app.js']) assert.equal((await ask(main, 'GET', at, { from: null, headers: { 'sec-fetch-site': 'cross-site' } })).status, 403, at);
      const page = await ask(main, 'GET', '/edit?app=word', { from: null });
      assert.equal(page.status, 200);
      assert.match(page.headers['content-security-policy'], /script-src 'self';.*frame-ancestors 'none'/);
      assert.equal(page.headers['x-frame-options'], 'DENY');
      assert.equal(page.headers['access-control-allow-origin'], undefined);
      assert.equal((await ask(main, 'GET', '/', { person: null, from: null })).status, 401);
      assert.match((await ask(main, 'GET', '/source', { person: null, from: null })).bytes.toString(), /https:\/\/github\.com\//);
      assert.equal((await ask(main, 'PUT', '/api/window')).status, 400);
    });
  });

  test('without a sign-in of the host\'s it listens to this computer only, and answers to no other name', async () => {
    const folder = path.join(base, 'dev');
    fs.mkdirSync(folder);
    const parts = developmentParts({ folder });
    drives.push(parts.storage);
    const office = await createOnlineOffice({ data: path.join(base, 'dev-data'), ...parts });
    offices.push(office);
    await assert.rejects(office.listen({ port: 0, host: '0.0.0.0' }), /listens on 127\.0\.0\.1 only/);
    await assert.rejects(office.listen({ port: 0, host: os.hostname() }), /listens on 127\.0\.0\.1 only/);
    const port = (await office.listen({ port: 0 })).address().port;
    const named = (host) => new Promise((resolve, reject) => {
      http.get({ port, host: '127.0.0.1', path: '/', headers: { host } }, (res) => { res.resume(); resolve(res.statusCode); }).on('error', reject);
    });
    assert.equal(await named(`127.0.0.1:${port}`), 200);
    assert.equal(await named(`localhost:${port}`), 200);
    assert.equal(await named(`rebound.test:${port}`), 403);
    await assert.rejects(createOnlineOffice({ data: path.join(base, 'x'), ...parts, identity: { who: async () => null } }), /origin must be given/);
  });

  test('a call refused on its way here holds up none of those after it, and is not done if it comes after all', async () => {
    const at = await start('refused');
    const win = await windowFor(at);
    const doc = await win.ok('doc.new', { kind: 'word' });
    const placed = (place, name, payload) => ask(at, 'POST', `/api/call/doc/${name}`, { headers: { 'x-office-window': win.id, 'content-type': PARCEL, 'x-office-turn': place }, body: Buffer.from(pack({ id: doc.id, ...payload })) });
    assert.equal((await placed('2 heard 0', 'meta')).status, 425);
    assert.equal((await placed('2 heard 0 without 1', 'meta')).status, 200);
    assert.equal((await placed('1 heard 0', 'apply', { ops: [{ op: 'insertText', text: 'Too late. ' }] })).status, 409);
    assert.doesNotMatch(JSON.stringify((await win.ok('doc.model', { id: doc.id }))), /Too late/);
    assert.equal((await placed('3 heard 2', 'apply', { ops: [{ op: 'insertText', text: 'In time. ' }] })).status, 200);
    assert.match(JSON.stringify((await win.ok('doc.model', { id: doc.id }))), /In time/);
  });

  test('one file, one call or one person cannot take the server from the rest', async () => {
    const at = await start('small', { limits: { file: MB, call: MB, windows: 2, documents: 2, engines: 1, unpack: { total: 2 * MB, part: MB } } });
    assert.equal((await put(at, 'big.docx', Buffer.alloc(MB + 1)).catch(() => ({ status: 413 }))).status, 413);
    assert.equal((await put(at, 'program.exe', Buffer.from('x'))).status, 400);
    const win = await windowFor(at);
    assert.equal((await ask(at, 'POST', '/api/call/doc/new', { headers: { 'x-office-window': win.id, 'content-type': PARCEL, 'content-length': String(64 * MB) }, body: Buffer.from('x') }).catch(() => ({ status: 413 }))).status, 413);
    assert.equal((await ask(at, 'POST', '/api/call/doc/new', { headers: { 'x-office-window': win.id, 'content-type': PARCEL }, body: Buffer.from('nonsense') })).status, 400);
    const wide = await put(at, 'showcase.docx', corpus('docx/letter.docx'));
    assert.equal(wide.status, 200);
    const bad = await put(at, 'bad.docx', Buffer.from('this is not a document'));
    assert.ok((await win.call('doc.open', { path: bad.value.path, kind: 'doc' })).status >= 400);
    await win.ok('doc.new', { kind: 'word' });
    await win.ok('doc.new', { kind: 'word' });
    assert.equal((await win.call('doc.new', { kind: 'word' })).value.error.code, 'too-many');
    const second = await windowFor(at);
    assert.equal((await ask(at, 'POST', '/api/window', { body: JSON.stringify({ app: 'word' }) })).status, 429);
    // The one engine this server has is Ann's.
    const ben = await windowFor(at, 'word', 'ben');
    assert.equal((await ben.call('doc.new', { kind: 'word' })).status, 503);
    for (const w of [win, second, ben]) w.live.destroy();
  });

  test('only so many files of one person are on their way out of storage at once', async () => {
    let go;
    let gate;
    const shut = () => { gate = new Promise((r) => { go = r; }); };
    shut();
    let asked = 0;
    const slowly = ({ storage: real }) => ({ storage: { ...real, open: async (q) => { asked += 1; if (q.person.subject === 'ann') await gate; return real.open(q); } } });
    const at = await start('fetches', { limits: { fetches: 2 }, over: slowly });
    const address = async (person) => `/api/download?file=${encodeURIComponent((await put(at, 'letter.docx', corpus('docx/letter.docx'), person)).value.path)}`;
    const [ann, ben] = [await address('ann'), await address('ben')];
    const get = (to, person) => ask(at, 'GET', to, { person, from: null });
    const slow = [get(ann, 'ann'), get(ann, 'ann')];
    await until(() => asked === 2);
    assert.equal((await get(ann, 'ann')).status, 429);
    const win = await windowFor(at);
    assert.equal((await win.call('doc.open', { path: decodeURIComponent(ann.split('=')[1]), kind: 'doc' })).status, 429);
    assert.equal((await get(ben, 'ben')).status, 200);
    go();
    assert.deepEqual((await Promise.all(slow)).map((r) => r.status), [200, 200]);
    // Somebody who leaves keeps their places while storage still reads for them, and has them back after.
    shut();
    asked = 0;
    const left = [0, 1].map(() => http.get({ host: '127.0.0.1', port: at.port, path: `/office${ann}`, headers: { 'x-test-person': 'ann' } }).on('error', () => {}));
    await until(() => asked === 2);
    for (const l of left) l.destroy();
    await new Promise((r) => { setTimeout(r, 100); });
    assert.equal((await get(ann, 'ann')).status, 429);
    go();
    await until(async () => (await get(ann, 'ann')).status === 200);
    // Their places are free again, and the refused opening left nothing behind.
    assert.ok((await win.ok('doc.open', { path: decodeURIComponent(ann.split('=')[1]), kind: 'doc' })).id);
    win.live.destroy();
  });

  test('one editor at a time: a lease taken away stops Save, and Save As keeps the work', async () => {
    const at = await start('lease', { limits: { graceMs: 400 } });
    const file = (await put(at, 'shared.docx', corpus('docx/letter.docx'))).value;
    const win = await windowFor(at);
    const doc = await win.ok('doc.open', { path: file.path, kind: 'doc' });
    const other = await windowFor(at);
    assert.equal((await other.call('doc.open', { path: file.path, kind: 'doc' })).status, 409);
    const id = file.path.split('/')[2];
    at.parts.leases.takeAway(id, { id: 'cat', name: 'Cat Example' });
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Mine. ' }] });
    const said = await win.call('doc.save', { id: doc.id });
    assert.equal(said.value.error.code, 'lease-lost');
    await until(() => win.heard.some((m) => m.event === 'online:lease-lost'));
    const kept = await win.ok('doc.save', { id: doc.id, path: '/new/shared mine.docx' });
    assert.match(decodeURIComponent(kept.path), /shared mine\.docx$/);
    const refused = await other.call('doc.open', { path: file.path, kind: 'doc' });
    assert.match(refused.value.error.message, /Cat Example is working on this file/);
    other.live.destroy();
    win.live.destroy();
  });

  test('work survives a dropped connection, a stopped engine and a restarted server', async () => {
    const at = await start('again');
    const win = await windowFor(at);
    const doc = await win.ok('doc.new', { kind: 'word' });
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Before the server stopped' }] });
    // The page listens again with the same window: the document is still open.
    win.live.destroy();
    await until(async () => (await win.call('doc.meta', { id: doc.id })).status === 200);
    await at.office.close();
    const next = await restarted(at);
    assert.equal((await ask(next, 'POST', '/api/call/doc/meta', { headers: { 'x-office-window': win.id, 'content-type': PARCEL }, body: Buffer.from(pack({ id: doc.id })) })).status, 410);
    const begin = await ask(next, 'GET', '/api/start');
    assert.equal(begin.value.recovery.length, 1);
    assert.equal(begin.value.recovery[0].app, 'word');
    const page = await windowFor(next);
    const back = await page.ok('doc.recover', { file: begin.value.recovery[0].file });
    assert.match(JSON.stringify(back.model), /Before the server stopped/);
    page.live.destroy();
  });

  function wideEntry(name) {
    const entry = new ZipEntry({ name, method: 8, crc: 0, compressedSize: 0, uncompressedSize: 0, compressed: Buffer.alloc(0), dosTime: 0, dosDate: 0x2821 });
    entry.data = Buffer.alloc(3 * MB, 32);
    return entry;
  }

  test('a page out of sight keeps its file, and one that has gone gives it up', async () => {
    const at = await start('unseen', { limits: { asksMs: 3500, file: 3 * MB } });
    assert.equal((await ask(at, 'GET', '/api/start')).value.limits.file, 3 * MB);
    const file = (await put(at, 'letter.docx', corpus('docx/letter.docx'))).value;
    const win = await windowFor(at);
    const doc = await win.ok('doc.open', { path: file.path, kind: 'doc' });
    win.live.destroy();
    const now = () => ask(at, 'GET', '/api/events?once=1', { headers: { 'x-office-window': win.id } });
    const heard = await now();
    assert.equal(heard.status, 200);
    assert.match(heard.bytes.toString(), /online:ready/);
    const other = await windowFor(at);
    const refused = await other.call('doc.open', { path: file.path, kind: 'doc' });
    assert.equal(refused.value.error.code, 'held');
    assert.match(refused.value.error.message, /open in another tab/);
    await win.ok('doc.meta', { id: doc.id });
    await until(async () => (await other.call('doc.open', { path: file.path, kind: 'doc' })).status === 200);
    assert.equal((await now()).status, 410);
    other.live.destroy();
  });

  test('the server keeps few lines open to one person, and the page heard from longest ago asks instead', async () => {
    const at = await start('lines', { limits: { lines: 2 } });
    const file = (await put(at, 'letter.docx', corpus('docx/letter.docx'))).value;
    const first = await windowFor(at);
    const doc = await first.ok('doc.open', { path: file.path, kind: 'doc' });
    const over = new Promise((resolve) => { first.live.once('close', resolve); });
    const second = await windowFor(at);
    await until(() => second.heard.length);
    const other = await windowFor(at, 'word', 'bo');
    await until(() => other.heard.length);
    assert.equal(first.heard.some((m) => m.event === 'online:ask'), false, 'one person\'s lines were counted with another\'s');
    const third = await windowFor(at);
    await over;
    assert.equal(first.heard.at(-1).event, 'online:ask');
    // It is still there: its document is open, and its file is not another tab's to have.
    await first.ok('doc.meta', { id: doc.id });
    assert.equal((await third.call('doc.open', { path: file.path, kind: 'doc' })).value.error.code, 'held');
    assert.equal(second.heard.some((m) => m.event === 'online:ask'), false);
    for (const w of [second, third, other]) w.live.destroy();
  });

  test('a file is opened again at once after its tab was closed, and the work kept from that tab as well', async () => {
    const at = await start('closed', { limits: { autosaveMs: 200 } });
    const file = (await put(at, 'letter.docx', corpus('docx/letter.docx'))).value;
    const first = await windowFor(at);
    const doc = await first.ok('doc.open', { path: file.path, kind: 'doc' });
    await first.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Kept words. ' }] });
    const copies = async () => fs.readdirSync(at.data, { recursive: true, withFileTypes: true }).some((e) => e.isFile() && /recover/i.test(e.parentPath));
    await until(copies);
    // The server hears that the tab has gone a little after the next one asks.
    const second = await windowFor(at);
    setTimeout(() => first.live.destroy(), 300);
    await second.ok('doc.open', { path: file.path, kind: 'doc' });
    // And the page that offered the copy is still closing when the copy is asked for.
    const [kept] = (await ask(at, 'GET', '/api/start')).value.recovery;
    const third = await windowFor(at);
    setTimeout(() => second.live.destroy(), 300);
    const back = await third.ok('doc.recover', { file: kept.file });
    assert.match(JSON.stringify(back.model), /Kept words/);
    // It has the file to itself, so Save writes it.
    const saved = await third.ok('doc.save', { id: back.id, path: back.path });
    assert.equal(saved.path, back.path);
    third.live.destroy();
  });

  test('a file still opening in a tab that has gone is let go before another tab has it, and keeps its lease there', async () => {
    const at = await start('opening');
    const file = (await put(at, 'letter.docx', corpus('docx/letter.docx'))).value;
    const first = await windowFor(at);
    // The storage part is slow with the first of them, and its page goes meanwhile.
    const { open } = at.parts.storage;
    let letGo;
    const slow = new Promise((r) => { letGo = r; });
    let n = 0;
    at.parts.storage.open = async (q) => { n += 1; if (n === 1) await slow; return open.call(at.parts.storage, q); };
    const lost = first.call('doc.open', { path: file.path, kind: 'doc' });
    await until(() => n === 1);
    first.live.destroy();
    const second = await windowFor(at);
    const opened = second.ok('doc.open', { path: file.path, kind: 'doc' });
    setTimeout(letGo, 400);
    assert.equal((await lost).value.error.code, 'window-gone');
    const doc = await opened;
    await second.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Second. ' }] });
    await second.ok('doc.save', { id: doc.id, path: doc.path });
    second.live.destroy();
  });

  test('a kept copy is thrown away when its person says so, and nobody else can', async () => {
    const at = await start('kept');
    const win = await windowFor(at);
    const doc = await win.ok('doc.new', { kind: 'word' });
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Not wanted' }] });
    win.live.destroy();
    await at.office.close();
    const next = await restarted(at);
    const kept = async () => (await ask(next, 'GET', '/api/start')).value.recovery;
    const [{ file }] = await kept();
    const drop = (person) => ask(next, 'POST', '/api/discard', { person, body: JSON.stringify({ file }) });
    assert.equal((await drop('bob')).status, 404);
    assert.equal((await kept()).length, 1);
    assert.equal((await drop('ann')).status, 200);
    assert.deepEqual(await kept(), []);
  });

  test('a file that unpacks past the limit is refused and the next one opens', async () => {
    const at = await start('wide', { limits: { unpack: { total: 4 * MB, part: 2 * MB, parts: 100 } } });
    const win = await windowFor(at);
    const wide = await put(at, 'wide.docx', Buffer.from(writeZip(['[Content_Types].xml', 'word/document.xml'].map((name) => wideEntry(name)))));
    assert.equal(wide.status, 200);
    const refused = await win.call('doc.open', { path: wide.value.path, kind: 'doc' });
    assert.ok(refused.status >= 400, String(refused.status));
    const good = await put(at, 'good.docx', corpus('docx/letter.docx'));
    assert.ok((await win.ok('doc.open', { path: good.value.path, kind: 'doc' })).id);
    // The engine stops: this person's windows are told, the copies are offered, and the next call starts another.
    const { id } = await win.ok('doc.new', { kind: 'word' });
    await win.ok('doc.apply', { id, ops: [{ op: 'insertText', text: 'Kept' }] });
    const [desk] = at.office.desks();
    await desk.copyNow();
    desk.engine.child.kill();
    await until(() => win.heard.some((m) => m.event === 'online:engine-stopped'));
    assert.equal((await win.call('doc.meta', { id })).status, 404);
    const [kept] = await win.ok('doc.recoverable');
    assert.match(JSON.stringify((await win.ok('doc.recover', { file: kept.file })).model), /Kept/);
    win.live.destroy();
  });

  test('the host\'s own parts: who may use an app, where to sign in, and what is said when one fails', async () => {
    let barred = false;
    let broken = false;
    const at = await start('host', { limits: { accessMs: 50 }, access: { may: async ({ app }) => (barred || app === 'sheets' ? { ok: false, message: 'Ask your administrator for this app.' } : true) } });
    assert.deepEqual((await ask(at, 'GET', '/api/start')).value.apps.map((a) => [a.id, a.may, a.message]), [['word', true, undefined], ['sheets', false, 'Ask your administrator for this app.'], ['slides', true, undefined], ['image', true, undefined], ['video', true, undefined], ['pdf', true, undefined]]);
    assert.equal((await ask(at, 'POST', '/api/window', { body: '{"app":"sheets"}' })).status, 403);
    assert.equal((await ask(at, 'POST', '/api/window', { body: '{"app":"mail"}' })).status, 400);
    const win = await windowFor(at);
    await win.ok('doc.new', { kind: 'word' });
    assert.equal((await win.call('doc.new', { kind: 'sheets' })).status, 403);
    // A workbook called a letter in its token, and one asked for as a letter, are workbooks still.
    const ann = personOf('ann');
    await at.parts.storage.create({ person: ann, folder: (await at.parts.storage.root({ person: ann })).id, name: 'budget.xlsx', bytes: corpus('xlsx/budget.xlsx') });
    const book = (await ask(at, 'GET', '/api/files')).value.nodes.find((f) => f.name === 'budget.xlsx');
    assert.equal((await win.call('doc.open', { path: book.path, kind: 'sheet' })).status, 403);
    assert.equal((await win.call('doc.open', { path: book.path.replace('.xlsx', '.docx'), kind: 'doc' })).status, 403);
    barred = true;
    await until(async () => (await win.call('doc.new', { kind: 'word' })).status === 403);
    win.live.destroy();

    const real = at.parts.storage;
    const storage = { ...real, list: async (q) => { if (broken) throw new Error('password=hunter2 at db.internal'); return real.list(q); } };
    const signed = await start('signed', { storage, identity: { who: async ({ req }) => (req.headers['x-test-person'] ? whoIs('ann') : null), signIn: async () => 'https://login.test/?back=1' } });
    const page = await ask(signed, 'GET', '/', { person: null, from: null });
    assert.deepEqual([page.status, page.headers.location], [303, 'https://login.test/?back=1']);
    assert.equal((await ask(signed, 'GET', '/api/files', { person: null })).status, 401);
    broken = true;
    const failed = await ask(signed, 'GET', '/api/files');
    assert.equal(failed.status, 503);
    assert.doesNotMatch(failed.bytes.toString(), /hunter2|db\.internal/);
    assert.match(signed.said.join('\n'), /hunter2/);
  });

  const post = (at, to, body, person = 'ann', more = {}) => ask(at, 'POST', to, { person, body: JSON.stringify(body), ...more });
  const list = async (at, query = '', person = 'ann') => (await ask(at, 'GET', `/api/files${query}`, { person })).value;
  const names = (said) => said.nodes.map((n) => n.name);

  test('the drive: folders, names, the trash, versions and room', async () => {
    const at = await start('drive', { total: 200_000 });
    const begin = (await ask(at, 'GET', '/api/start')).value;
    assert.deepEqual(begin.drive, { find: true, shared: true, makeFolder: true, rename: true, move: true, trash: true, quota: true, sharing: true });
    const top = begin.top.id;
    const folder = (await post(at, '/api/folder', { folder: top, name: 'Letters' })).value;
    assert.equal(folder.kind, 'folder');
    const again = await post(at, '/api/folder', { folder: top, name: 'letters' });
    assert.deepEqual([again.status, again.value.error.code], [409, 'exists']);
    // A new document is saved in a folder, under a name that is asked about first.
    const win = await windowFor(at);
    const doc = await win.ok('doc.new', { kind: 'word' });
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'First words. ' }] });
    const at1 = await win.ok('doc.save', { id: doc.id, path: `/new/${folder.id}/Reply.docx` });
    await win.ok('app.addRecent', { path: at1.path, app: 'word' });
    // What is not the person's file, as after a share has ended, is not noted and is not an error either.
    assert.equal(await win.ok('app.addRecent', { path: `/f/${folder.id}/Letters.docx`, app: 'word' }), true);
    const inside = await list(at, `?folder=${folder.id}`);
    assert.deepEqual([names(inside), inside.path.map((p) => p.name).at(-1), inside.path.length], [['Reply.docx'], 'Letters', 2]);
    const file = inside.nodes[0];
    assert.equal(file.path, at1.path);
    // Save As starts in the folder the file is in, and at the top for a token that is of nothing here.
    const beside = async (token) => (await list(at, `?beside=${encodeURIComponent(token)}`)).folder.id;
    assert.deepEqual([await beside(file.path), await beside(`/new/${folder.id}/Next.docx`), await beside('/new/Next.docx')], [folder.id, folder.id, top]);
    for (const token of [`/f/${'A'.repeat(file.id.length)}/x.docx`, 'Reply.docx', 'C:/x.docx']) assert.equal(await beside(token), top, token);
    // A folder is not a file, whatever it is called.
    const posing = `/f/${folder.id}/Letters.docx`;
    assert.equal((await ask(at, 'GET', `/api/download?file=${encodeURIComponent(posing)}`)).status, 404);
    for (const [call, payload] of [['doc.open', { path: posing, kind: 'doc' }], ['doc.save', { id: doc.id, path: posing }]]) assert.equal((await win.call(call, payload)).status, 404, call);
    const named = (name) => ask(at, 'GET', `/api/named?folder=${folder.id}&name=${encodeURIComponent(name)}`);
    assert.equal((await named('REPLY.docx')).value.node.id, file.id);
    assert.equal((await named('Other.docx')).value.node, null);
    // Open, it is not put in the trash, and nor is the folder that it is in.
    for (const id of [file.id, folder.id]) assert.equal((await post(at, '/api/trash', { id })).value.error?.code, 'held');
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Second words. ' }] });
    await win.ok('doc.save', { id: doc.id });
    const [newest, first] = (await ask(at, 'GET', `/api/versions?file=${encodeURIComponent(file.path)}`)).value.versions;
    assert.equal((await post(at, '/api/version', { file: first.path })).value.error.code, 'held');
    await win.ok('doc.close', { id: doc.id });
    assert.equal((await post(at, '/api/version', { file: first.path })).status, 200);
    const versions = (await ask(at, 'GET', `/api/versions?file=${encodeURIComponent(file.path)}`)).value.versions;
    assert.equal(versions.length, 3);
    assert.deepEqual([newest.at, versions[1].at === newest.at, versions[2].path === first.path], [versions[1].at, true, true]);
    const words = await win.ok('doc.open', { path: file.path, kind: 'doc' });
    assert.doesNotMatch(JSON.stringify(words.model), /Second words/);
    await win.ok('doc.close', { id: words.id });
    // The ending stays when only the name is typed.
    assert.equal((await post(at, '/api/rename', { id: file.id, name: 'Answer' })).value.name, 'Answer.docx');
    assert.deepEqual(names(await list(at, '?q=answ')), ['Answer.docx']);
    assert.deepEqual(names(await list(at, '?in=recent')), ['Answer.docx']);
    assert.equal((await post(at, '/api/move', { id: file.id, folder: top })).value.folder, top);
    assert.deepEqual(names(await list(at)), ['Letters', 'Answer.docx']);
    assert.equal((await post(at, '/api/trash', { id: file.id })).status, 200);
    assert.deepEqual([names(await list(at)), names(await list(at, '?in=trash')), names(await list(at, '?in=recent'))], [['Letters'], ['Answer.docx'], []]);
    assert.equal((await win.call('doc.open', { path: file.path, kind: 'doc' })).status, 404);
    assert.equal((await post(at, '/api/restore', { id: file.id })).value.name, 'Answer.docx');
    await post(at, '/api/trash', { id: file.id });
    assert.equal((await post(at, '/api/purge', { id: file.id })).status, 200);
    assert.deepEqual(names(await list(at, '?in=trash')), []);
    // No more is kept than there is room for.
    const space = (await ask(at, 'GET', '/api/space')).value;
    assert.deepEqual([space.used, space.total], [0, 200_000]);
    assert.deepEqual([(await put(at, 'big.docx', Buffer.alloc(200_001))).status, names(await list(at))], [507, ['Letters']]);
    const small = await ask(at, 'POST', `/api/upload?folder=${folder.id}`, { headers: { 'x-office-name': 'small.docx' }, body: Buffer.alloc(10) });
    assert.equal(small.status, 200);
    assert.deepEqual(names(await list(at, `?folder=${folder.id}`)), ['small.docx']);
    win.live.destroy();
  });

  test('nothing in one person\'s drive answers to another, and what is lent to look at is not changed', async () => {
    const at = await start('others');
    const mine = (await ask(at, 'GET', '/api/start')).value.top.id;
    const theirs = (await ask(at, 'GET', '/api/start', { person: 'ben' })).value.top.id;
    assert.notEqual(mine, theirs);
    const folder = (await post(at, '/api/folder', { folder: mine, name: 'Private' })).value;
    const file = (await put(at, 'secret.docx', corpus('docx/letter.docx'))).value;
    const id = file.path.split('/')[2];
    const none = 'A'.repeat(id.length);
    const [{ version: only }] = await at.parts.storage.versions({ person: personOf('ann'), id });
    const version = `/v/${id}/${only}/secret.docx`;
    const tries = (what, where) => [
      ['GET', `/api/files?folder=${where}`], ['GET', `/api/named?folder=${where}&name=secret.docx`],
      ['GET', `/api/versions?file=${encodeURIComponent(`/f/${what}/x.docx`)}`], ['GET', `/api/download?file=${encodeURIComponent(`/f/${what}/x.docx`)}`],
      ['POST', '/api/folder', { folder: where, name: 'In' }], ['POST', '/api/rename', { id: what, name: 'Mine now' }],
      ['POST', '/api/move', { id: what, folder: theirs }], ['POST', '/api/trash', { id: what }], ['POST', '/api/trash', { id: where }],
      ['POST', '/api/restore', { id: what }], ['POST', '/api/purge', { id: what }],
      ['POST', '/api/version', { file: version.replace(id, what) }], ['POST', `/api/upload?folder=${where}`, null],
    ];
    const tried = async () => {
      const [real, guess] = [tries(id, folder.id), tries(none, none)];
      for (const [i, [method, to, body]] of real.entries()) {
        const by = (p, b) => ask(at, method, p, { person: 'ben', headers: { 'x-office-name': 'in.docx' }, body: b === undefined ? null : b === null ? Buffer.from('x') : JSON.stringify(b) });
        const got = await by(to, body);
        const other = await by(guess[i][1], guess[i][2]);
        assert.equal(got.status, 404, `${method} ${to}`);
        assert.equal(got.bytes.toString(), other.bytes.toString(), `${method} ${to}: another's is told apart from none`);
      }
    };
    await tried();
    assert.equal((await list(at, `?beside=${encodeURIComponent(file.path)}`, 'ben')).folder.id, theirs);
    assert.equal((await list(at, `?beside=${encodeURIComponent(`/new/${folder.id}/x.docx`)}`, 'ben')).folder.id, theirs);
    const ben = await windowFor(at, 'word', 'ben');
    const doc = await ben.ok('doc.new', { kind: 'word' });
    assert.equal((await ben.call('doc.save', { id: doc.id, path: `/new/${folder.id}/Dropped.docx` })).status, 404);
    await post(at, '/api/trash', { id });
    await tried();
    await post(at, '/api/restore', { id });
    assert.deepEqual([names(await list(at)), names(await list(at, '?in=trash', 'ben')), names(await list(at, '?q=secret', 'ben'))], [['Private', 'secret.docx'], [], []]);

    // Lent to look at: it opens, and nothing about it is changed.
    await at.parts.storage.share({ person: personOf('ann'), id, with: personOf('ben').id, may: 'view' });
    const [seen] = (await list(at, '?in=shared', 'ben')).nodes;
    assert.deepEqual([seen.name, seen.may, seen.owner], ['secret.docx', 'view', 'ann Example']);
    const open = await ben.ok('doc.open', { path: seen.path, kind: 'doc' });
    assert.equal(open.readOnly, true);
    await ben.ok('doc.apply', { id: open.id, ops: [{ op: 'insertText', text: 'Mine. ' }] });
    assert.equal((await ben.call('doc.save', { id: open.id })).value.error.code, 'read-only');
    await ben.ok('doc.close', { id: open.id });
    for (const [to, body] of [['/api/rename', { id, name: 'x' }], ['/api/trash', { id }], ['/api/move', { id, folder: theirs }], ['/api/version', { file: version }]]) {
      assert.equal((await post(at, to, body, 'ben')).status, 403, to);
    }
    // And no other site may ask for any of it.
    for (const to of ['/api/folder', '/api/rename', '/api/move', '/api/trash', '/api/restore', '/api/purge', '/api/version']) {
      assert.equal((await post(at, to, { id, folder: mine, name: 'x', file: file.path }, 'ann', { from: 'https://elsewhere.test' })).status, 403, to);
    }
    for (const id of ['..', '../x', 'C:\\x', 'a/b', '', null, {}, 7]) assert.ok([400, 404].includes((await post(at, '/api/trash', { id })).status), String(id));
    ben.live.destroy();
  });

  test('a storage without the rest has less on the page, and half a trash is refused', async () => {
    const only = ({ storage: { root, list: inside, named, stat, open, create, save, versions } }) => ({ storage: { root, list: inside, named, stat, open, create, save, versions } });
    const at = await start('plain', { over: only });
    assert.deepEqual(Object.values((await ask(at, 'GET', '/api/start')).value.drive), Array(8).fill(false));
    for (const to of ['/api/space', '/api/files?in=trash', '/api/files?in=shared', '/api/files?q=x']) assert.equal((await ask(at, 'GET', to)).status, 404, to);
    assert.equal((await post(at, '/api/trash', { id: 'x' })).status, 404);
    await assert.rejects(createOnlineOffice({ ...at.settings, storage: { ...at.settings.storage, trash: async () => {} } }), /trash without the rest/);
  });

  test('a session that ends: calls are refused, the work waits, and signing out keeps it as a recovery copy', async () => {
    let until1 = null;
    const signed = new Set(['ann', 'ben']);
    const identity = { who: async ({ req }) => (signed.has(req.headers['x-test-person']) ? { ...whoIs(req.headers['x-test-person']), until: until1 } : null) };
    const at = await start('session', { identity });
    const file = (await put(at, 'letter.docx', corpus('docx/letter.docx'))).value;
    const win = await windowFor(at);
    const doc = await win.ok('doc.open', { path: file.path, kind: 'doc' });
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Typed before. ' }] });
    let ended = false;
    win.live.on('close', () => { ended = true; });
    signed.delete('ann');
    assert.equal((await win.call('doc.meta', { id: doc.id })).status, 401);
    await until(() => ended);
    // Somebody else in the same browser gets nothing of it.
    assert.equal((await win.call('doc.meta', { id: doc.id }, 'ben')).status, 410);
    signed.add('ann');
    assert.equal((await win.ok('doc.meta', { id: doc.id })).dirty, true);
    until1 = Date.now() - 1;
    assert.equal((await win.call('doc.meta', { id: doc.id })).status, 401);
    until1 = null;
    await at.office.end(whoIs('ann'));
    assert.equal((await win.call('doc.meta', { id: doc.id })).status, 410);
    assert.ok((await at.parts.leases.take({ person: personOf('ben'), id: file.path.split('/')[2] })).lease, 'the file is free for somebody else');
    assert.equal((await ask(at, 'GET', '/api/start')).value.recovery.length, 1);
    assert.equal((await ask(at, 'GET', '/api/start', { person: 'ben' })).value.recovery.length, 0);
    await at.office.end({ issuer: 'https://login.test', subject: 'nobody' });
    until1 = Date.now() + 300;
    const short = await windowFor(at);
    let over = false;
    short.live.on('close', () => { over = true; });
    await until(() => over);
  });
});

const CALLER = 'https://sign.test';
const json = (value) => ({ body: JSON.stringify(value) });
const signingIn = (parts) => ({ identity: { ...parts.identity, signIn: async ({ req }) => `/auth/sign-in?${new URLSearchParams({ back: req.url })}` } });

// A page of another program sends a person here, and asks for a blank document and a PDF.
describe('for another program', { concurrency: 4 }, () => {
  test('a file is opened by its id, by the app its name says, and not by somebody it is not for', async () => {
    const at = await start('open', { callers: [CALLER], over: signingIn });
    const letter = idIn(await put(at, 'Letter & more.docx', corpus('docx/letter.docx')));
    const sums = idIn(await put(at, 'Sums.xlsx', corpus('xlsx/budget.xlsx')));
    const back = `${CALLER}/request/7?step=2`;
    const goes = async (where, more) => {
      const got = await ask(at, 'GET', where, { from: null, ...more });
      assert.equal(got.status, 303, where);
      const to = new URL(got.headers.location, SITE);
      return [to.origin + to.pathname, Object.fromEntries(to.searchParams)];
    };
    const word = { app: 'word', file: `/f/${letter}/Letter & more.docx` };
    for (const by of ['open', 'docs', 'sheets']) {
      assert.deepEqual(await goes(`/${by}/${letter}`), [`${SITE}/office/edit`, word]);
      assert.deepEqual(await goes(`/${by}/${sums}?lang=ur`), [`${SITE}/office/edit`, { app: 'sheets', file: `/f/${sums}/Sums.xlsx`, lang: 'ur' }]);
    }
    assert.deepEqual(await goes(`/open/${letter}?back=${encodeURIComponent(back)}`), [`${SITE}/office/edit`, { ...word, back }]);
    assert.deepEqual(await goes(`/open/${letter}?back=${encodeURIComponent('https://strange.test/')}`), [`${SITE}/office/edit`, word]);

    // Signed out: to the sign-in, with the very address that was asked for.
    for (const where of [`/open/${letter}?back=${encodeURIComponent(back)}`, `/docs/${letter}`, `/edit?${new URLSearchParams({ ...word, back })}`]) {
      const [to, { back: again }] = await goes(where, { person: null });
      assert.equal(to, `${SITE}/auth/sign-in`);
      assert.equal(again, `/office${where}`);
    }

    const top = (await ask(at, 'GET', '/api/start')).value.top.id;
    const notes = idIn(await put(at, 'Notes.docx', corpus('docx/letter.docx'), 'bob'));
    const refused = [];
    for (const id of [notes, 'nothing-here', top]) {
      const got = await ask(at, 'GET', `/open/${id}?back=${encodeURIComponent(back)}`, { from: null });
      assert.equal(got.status, 404);
      assert.equal(got.headers.location, undefined);
      refused.push(got.bytes.toString());
    }
    assert.equal(new Set(refused).size, 1, 'another person\'s file and no file are told apart');
  });

  test('the way back is in the page only when its site is on the list', async () => {
    const at = await start('back', { callers: [CALLER, 'http://localhost:4114'] });
    const said = async (back) => /<meta name="office-back" content="([^"]*)">/.exec((await ask(at, 'GET', `/edit?app=word&back=${encodeURIComponent(back)}`, { from: null })).bytes.toString())?.[1] ?? null;
    assert.equal(await said(`${CALLER}/a?b=1`), `${CALLER}/a?b=1`);
    assert.equal(await said('http://localhost:4114/x'), 'http://localhost:4114/x');
    // What would end the attribute, or the page, is written out.
    const sly = await said(`${CALLER}/?q="><script>x</script>&'`);
    assert.ok(sly && !/[<>]/.test(sly), sly);
    const bad = [
      'https://strange.test/', 'http://sign.test/', 'https://sign.test:8443/', 'https://sign.test.strange.test/', 'https://sign.test@strange.test/', 'https://me:pw@sign.test/',
      'https://strange.test/?https://sign.test/', '//sign.test/', '/request/7', 'javascript:alert(1)', 'data:text/html,x', 'blob:https://sign.test/1', 'https:\\\\strange.test\\sign.test', 'https://strange.test\\@sign.test/', '', 'null',
      `${CALLER}/${'a'.repeat(1000)}`,
    ];
    for (const back of bad) assert.equal(await said(back), null, back);
    assert.equal(/office-back/.test((await ask(await start('back-none'), 'GET', `/edit?app=word&back=${encodeURIComponent(CALLER)}`, { from: null })).bytes.toString()), false);
  });

  test('a list of sites with a mistake in it stops the server from starting', async () => {
    let n = 0;
    for (const callers of ['https://sign.test', ['https://sign.test/'], ['sign.test'], ['http://sign.test'], ['*'], ['https://*'], ['null'], [7], ['javascript:x']]) {
      await assert.rejects(start(`mistake-${n += 1}`, { callers }), /callers/, JSON.stringify(callers));
    }
  });

  test('a blank document, workbook and presentation are made in the drive, and open at once', async () => {
    const at = await start('blank', { limits: { documents: 1 } });
    for (const [app, name, stored] of [['word', 'Contract', 'Contract.docx'], ['sheets', 'Costs.xlsx', 'Costs.xlsx'], ['word', 'Contract.docx', 'Contract (2).docx'], ['slides', 'Pitch', 'Pitch.pptx']]) {
      const got = await ask(at, 'POST', '/api/blank', json({ app, name }));
      assert.equal(got.status, 200, got.bytes.toString() + at.said.join('\n'));
      const { id } = got.value;
      assert.deepEqual(got.value, { id, name: stored, app, path: `/f/${id}/${stored}`, open: `${SITE}/office/open/${id}` });
      const win = await windowFor(at, app);
      const doc = await win.ok('doc.open', { path: got.value.path });
      assert.equal(doc.kind, { word: 'doc', sheets: 'sheet', slides: 'deck' }[app]);
      await win.ok('doc.close', { id: doc.id });
      win.live.destroy();
    }
    const top = (await ask(at, 'GET', '/api/start')).value.top.id;
    const folder = (await ask(at, 'POST', '/api/folder', json({ folder: top, name: 'Deals' }))).value.id;
    const inside = (await ask(at, 'POST', '/api/blank', json({ app: 'word', name: 'Offer', folder }))).value;
    assert.deepEqual((await ask(at, 'GET', `/api/files?folder=${folder}`)).value.nodes.map((n) => n.id), [inside.id]);
  });

  test('a blank document is refused without a name, an app, a sign-in or the right to the folder', async () => {
    const at = await start('blank-no', { callers: [CALLER], over: (parts) => ({ access: { may: async ({ person, app }) => person.name !== 'cat Example' || app === 'word' || 'Worksheets is not in your plan.' } }) });
    const bobs = (await ask(at, 'GET', '/api/start', { person: 'bob' })).value.top.id;
    const status = async (value, more) => (await ask(at, 'POST', '/api/blank', { ...json(value), ...more })).status;
    assert.equal(await status({ app: 'word' }), 400);
    assert.equal(await status({ app: 'toString', name: 'A' }), 400);
    assert.equal(await status({ app: 'live', name: 'A' }), 400);
    assert.equal(await status({ app: 'slides', name: 'A' }, { person: 'cat' }), 403);
    assert.equal(await status({ app: 'word', name: 'A' }, { person: null }), 401);
    assert.equal(await status({ app: 'word', name: 'A', folder: bobs }), 404);
    assert.equal(await status({ app: 'sheets', name: 'A' }, { person: 'cat' }), 403);
    assert.deepEqual((await ask(at, 'GET', '/api/files', { person: 'bob' })).value.nodes, []);
    assert.deepEqual((await ask(at, 'GET', '/api/files')).value.nodes, []);
  });

  test('a PDF of a saved document is filed beside it, with its pages, and says when something is not saved', async () => {
    const at = await start('pdf');
    const top = (await ask(at, 'GET', '/api/start')).value.top.id;
    const folder = (await ask(at, 'POST', '/api/folder', json({ folder: top, name: 'Deals' }))).value.id;
    const letter = (await put(at, 'Letter.docx', corpus('docx/letter.docx'))).value.path;
    const id = letter.split('/')[2];
    await ask(at, 'POST', '/api/move', json({ id, folder }));
    const pdf = async () => {
      const got = await ask(at, 'POST', '/api/pdf', json({ id }));
      assert.equal(got.status, 200, got.bytes.toString() + at.said.join('\n'));
      return got.value;
    };
    const first = await pdf();
    assert.deepEqual(first, { id: first.id, name: 'Letter.pdf', pages: first.pages, unsaved: false });
    assert.ok(Number.isInteger(first.pages) && first.pages > 0);
    assert.deepEqual((await ask(at, 'GET', `/api/files?folder=${folder}`)).value.nodes.map((n) => n.name).sort(), ['Letter.docx', 'Letter.pdf']);
    const held = await ask(at, 'GET', `/api/download?file=${encodeURIComponent(`/f/${first.id}/Letter.pdf`)}`);
    assert.equal(held.bytes.subarray(0, 5).toString(), '%PDF-');

    // Open and not changed, then changed, then saved: the PDF is of the saved one, and the window keeps its work.
    const win = await windowFor(at);
    const doc = await win.ok('doc.open', { path: letter });
    assert.equal((await pdf()).unsaved, false);
    await win.ok('doc.apply', { id: doc.id, ops: [{ op: 'insertText', text: 'Hello ' }] });
    assert.equal((await pdf()).unsaved, true);
    assert.equal((await win.ok('doc.save', { id: doc.id })).path, letter);
    assert.equal((await pdf()).unsaved, false);
    win.live.destroy();
  });

  test('a PDF is refused to somebody who may not read the document, and of what has no pages here', async () => {
    const at = await start('pdf-no');
    const letter = idIn(await put(at, 'Letter.docx', corpus('docx/letter.docx')));
    const sums = idIn(await put(at, 'Sums.xlsx', corpus('xlsx/budget.xlsx')));
    const pdf = (id, more) => ask(at, 'POST', '/api/pdf', { ...json({ id }), ...more });
    const none = await pdf('nothing-here', { person: 'bob' });
    const other = await pdf(letter, { person: 'bob' });
    assert.equal(other.status, 404);
    assert.deepEqual(other.value, none.value);
    assert.equal((await pdf(letter, { person: null })).status, 401);
    assert.equal((await pdf('../x')).status, 404);
    const book = await pdf(sums);
    assert.equal(book.status, 400);
    assert.match(book.value.error.message, /from a document only/);
    const deck = await pdf(idIn(await put(at, 'Agenda.pptx', corpus('pptx/agenda.pptx'))));
    assert.equal(deck.status, 400);
    assert.match(deck.value.error.message, /from a document only.*Presentations/);
    assert.deepEqual((await ask(at, 'GET', '/api/files', { person: 'bob' })).value.nodes, []);
    assert.equal((await ask(at, 'GET', '/api/files')).value.nodes.length, 3);
  });

  test('a presentation is changed slide by slide, saved and opened again, and is its own window\'s', async () => {
    const at = await start('deck');
    const sent = await put(at, 'Showcase.pptx', corpus('pptx/office-showcase.pptx'));
    const win = await windowFor(at, 'slides');
    const deck = await win.ok('doc.open', { path: sent.value.path, kind: 'deck', width: 640 });
    assert.equal(deck.kind, 'deck');
    const drawn = async (slide, more) => (await win.ok('doc.model', { id: deck.id, slide, width: 640, ...more })).slide;
    const second = await drawn(1);
    assert.match(second.svg, /First point/);
    assert.doesNotMatch((await drawn(0)).svg, /First point/);
    const titled = second.shapes.find((s) => s.text?.paragraphs?.[0]?.plain === 'Bullets at three levels');
    const done = await win.ok('doc.apply', { id: deck.id, slide: 1, width: 640, ops: [{ op: 'setText', slide: 1, shape: titled.id, paragraphs: [{ runs: [{ text: 'Changed online' }] }] }] });
    assert.match(done.model.slide.svg, /Changed online/, 'the answer draws the slide that was asked for');
    assert.match((await win.ok('doc.undo', { id: deck.id, slide: 1, width: 640 })).model.slide.svg, /Bullets at three/);
    assert.match((await win.ok('doc.redo', { id: deck.id, slide: 1, width: 640 })).model.slide.svg, /Changed online/);
    assert.ok(JSON.stringify(await win.ok('doc.thumbnails', { id: deck.id, indexes: [0, 1] })).includes('<svg'));
    assert.ok(JSON.stringify(await win.ok('doc.deckFind', { id: deck.id, query: 'changed online', options: {} })).length > 2);
    await win.ok('doc.deckDesign', { id: deck.id, slide: 1, kind: 'themes', width: 200 });
    await win.ok('doc.designIdeas', { id: deck.id, slide: 1, width: 200 });

    // A picture's or a recording's own path is for the desktop; the line a shape is drawn by is not one.
    const video = await win.call('doc.apply', { id: deck.id, slide: 1, ops: [{ op: 'addMedia', slide: 1, kind: 'video', path: 'C:\\secret\\a.mp4', contentType: 'video/mp4' }] });
    assert.equal(video.value.error.code, 'desktop-only');
    await win.ok('doc.apply', { id: deck.id, slide: 1, ops: [{ op: 'addAnimation', slide: 1, shape: titled.id, effect: 'path', path: 'M 0 0 L 0.2 0 E' }] });

    // Another window, of the same person or of another, has no way to it.
    const hers = await windowFor(at, 'slides');
    const his = await windowFor(at, 'slides', 'bob');
    for (const other of [hers, his]) {
      for (const [name, more] of [['model', { slide: 0 }], ['thumbnails', { indexes: [0] }], ['deckFind', { query: 'a' }], ['deckDesign', { slide: 0 }], ['designIdeas', { slide: 0 }], ['shapeClip', { slide: 0, shape: titled.id }], ['deckReview', { action: 'state' }], ['deckEquation', { slide: 0, linear: 'x' }]]) {
        const got = await other.call(`doc.${name}`, { id: deck.id, ...more });
        assert.ok(got.value.error, `${name} answered another window`);
      }
    }
    await win.ok('doc.save', { id: deck.id });
    await win.ok('doc.close', { id: deck.id });
    const again = await win.ok('doc.open', { path: sent.value.path, kind: 'deck' });
    assert.match((await win.ok('doc.model', { id: again.id, slide: 1, width: 640 })).slide.svg, /Changed online/);
    for (const w of [win, hers, his]) w.live.destroy();
  });

  test('a presentation is compared with another of the person\'s files, and with nothing else', async () => {
    const at = await start('deck-review');
    const mine = (await put(at, 'Ours.pptx', corpus('pptx/office-showcase.pptx'))).value.path;
    const reviewed = (await put(at, 'Reviewed.pptx', corpus('pptx/office-showcase.pptx'))).value.path;
    const bobs = (await put(at, 'Bobs.pptx', corpus('pptx/agenda.pptx'), 'bob')).value.path;
    const win = await windowFor(at, 'slides');
    const theirs = await win.ok('doc.open', { path: reviewed, kind: 'deck' });
    const title = (await win.ok('doc.model', { id: theirs.id, slide: 1 })).slide.shapes.find((s) => s.text?.paragraphs?.[0]?.plain === 'Bullets at three levels');
    await win.ok('doc.apply', { id: theirs.id, slide: 1, ops: [{ op: 'setText', slide: 1, shape: title.id, paragraphs: [{ runs: [{ text: 'Reviewed title' }] }] }] });
    await win.ok('doc.save', { id: theirs.id });
    await win.ok('doc.close', { id: theirs.id });

    const { id } = await win.ok('doc.open', { path: mine, kind: 'deck' });
    for (const path of ['C:\\Windows\\win.ini', '/etc/passwd', bobs, undefined]) {
      const got = await win.call('doc.deckReview', { id, action: 'compare', path });
      assert.ok(got.value.error, String(path));
      assert.doesNotMatch(JSON.stringify(got.value), /scratch|people/);
    }
    const found = await win.ok('doc.deckReview', { id, action: 'compare', path: reviewed });
    assert.equal(found.name, 'Reviewed.pptx');
    assert.ok(found.changes.length);
    const ids = found.changes.map((c) => c.id);
    await win.ok('doc.deckReview', { id, action: 'accept', ids });
    assert.match((await win.ok('doc.model', { id, slide: 1 })).slide.svg, /Reviewed title/);
    assert.equal(await win.ok('doc.deckReview', { id, action: 'end' }), null);
    win.live.destroy();
  });

  test('from a browser only the listed sites may ask, and only for these two', async () => {
    const at = await start('callers', { callers: [CALLER] });
    const site = (origin) => ({ from: null, headers: { origin, 'x-office-request': '1', 'sec-fetch-site': 'same-site' } });
    const asks = (method, where, origin, body = null) => ask(at, method, where, { ...site(origin), body });
    const made = await asks('POST', '/api/blank', CALLER, JSON.stringify({ app: 'word', name: 'Contract' }));
    assert.equal(made.status, 200);
    const lets = (got) => [got.headers['access-control-allow-origin'], got.headers['access-control-allow-credentials']];
    assert.deepEqual(lets(made), [CALLER, 'true']);
    assert.match(made.headers.vary, /origin/i);
    const before = await asks('OPTIONS', '/api/pdf', CALLER);
    assert.equal(before.status, 204);
    assert.deepEqual(lets(before), [CALLER, 'true']);
    // A refusal can be read as well, or the calling page could not say why.
    const no = await asks('POST', '/api/pdf', CALLER, JSON.stringify({ id: 'nothing-here' }));
    assert.equal(no.status, 404);
    assert.deepEqual(lets(no), [CALLER, 'true']);
    // The header is still asked for, so that a plain form cannot do it.
    assert.equal((await ask(at, 'POST', '/api/blank', { from: null, headers: { origin: CALLER }, body: JSON.stringify({ app: 'word', name: 'B' }) })).status, 403);

    for (const [method, where, origin] of [['POST', '/api/blank', 'https://strange.test'], ['POST', '/api/pdf', 'null'], ['POST', '/api/folder', CALLER], ['POST', '/api/trash', CALLER], ['POST', '/api/window', CALLER]]) {
      const got = await asks(method, where, origin, '{}');
      assert.equal(got.status, 403, `${where} from ${origin}`);
      assert.deepEqual(lets(got), [undefined, undefined]);
    }
    for (const [where, origin] of [['/api/blank', 'https://strange.test'], ['/api/start', CALLER], ['/api/download', CALLER]]) {
      const got = await asks('OPTIONS', where, origin);
      assert.equal(got.status, 400);
      assert.deepEqual(lets(got), [undefined, undefined]);
    }
    assert.deepEqual(lets(await asks('GET', '/api/start', CALLER)), [undefined, undefined]);
    // A business app's own server, with the person's sign-in and no browser: no list is needed.
    assert.equal((await ask(at, 'POST', '/api/blank', { from: null, headers: { 'x-office-request': '1' }, body: JSON.stringify({ app: 'sheets', name: 'C' }) })).status, 200);
  });
});
