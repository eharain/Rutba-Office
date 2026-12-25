// PDF online, the server's half: a PDF is read in the person's own engine,
// for the window that opened it and no other; what is made from it is kept
// without coming down to the page; a password is neither kept nor logged;
// and what goes to the browser's print window carries nothing that acts.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { PdfDocument } from '@rutba/pdf';
import { openPdf } from '@rutba/pdf/reader';
import { createPdfService } from '../apps/desktop/main/pdf.js';
import { pdfCalls } from '../packages/office-online/src/engine-pdf.js';
import { createOnlineOffice } from '../packages/office-online/src/index.js';
import { developmentParts } from '../packages/office-online/src/parts.js';
import { PARCEL, pack, unpack } from '../packages/office-online/src/wire.js';

const { protectPdf } = createRequire(import.meta.url)('../packages/pdf/test/protect-fixture.js');

const base = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-pdf-')));
const SITE = 'https://office.test';
const open = [];
const logged = [];

function pdfOf(count, word = 'Sheet') {
  const doc = new PdfDocument({ title: word, created: '2026-12-01T09:00:00Z' });
  for (let i = 0; i < count; i++) doc.addPage().text(`${word} ${i + 1}`, 72, 100, { font: 'Helvetica', size: 24 });
  return new Uint8Array(doc.toBuffer());
}

/** Files with "look" in the name may only be looked at; `barred` names who may not use PDF. */
async function start(name, { limits = {}, barred = [] } = {}) {
  const at = { files: path.join(base, name, 'files'), data: path.join(base, name, 'data') };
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
  const access = { may: async ({ person, app }) => (app === 'pdf' && barred.includes(person.name.split(' ')[0]) ? { message: 'PDF is not part of your plan.' } : true) };
  const office = await createOnlineOffice({ data: at.data, mount: '/office', origin: SITE, ...parts, storage, access, limits, log: (...said) => logged.push(said) });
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

async function windowFor(at, app = 'pdf', { person = 'ann' } = {}) {
  const made = await ask(at, 'POST', '/api/window', { person, body: JSON.stringify({ app, file: null }) });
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
      const said = JSON.parse(got.bytes);
      assert.equal(said.error?.code ?? said.code, code, got.bytes.toString().slice(0, 300));
      return said.error?.message ?? said.message;
    },
    leave: () => ask(at, 'POST', '/api/window/leave', { person, headers: head, body: '{}' }),
    close: () => ask(at, 'POST', '/api/window/close', { person, headers: head, body: '{}' }),
  };
}
const put = async (at, name, bytes, person = 'ann') => {
  const got = await ask(at, 'POST', '/api/upload', { person, headers: { 'x-office-name': encodeURIComponent(name) }, body: Buffer.from(bytes) });
  assert.equal(got.status, 200, got.bytes.toString());
  return got.value.path;
};
const fetched = (at, token, person = 'ann') => ask(at, 'GET', `/api/download?file=${encodeURIComponent(token)}`, { person });
const pagesOf = (id, ...list) => list.map((page) => ({ source: id, page, rotate: 0 }));
const note = { add: [{ page: 0, type: 'Text', at: [72, 700], contents: 'Look here' }] };

const main = await start('main');

test('a PDF of the person\'s files is opened by its token, worked on, and saved over the version it was read at', async () => {
  const w = await windowFor(main);
  assert.deepEqual(w.limits.big.sort(), ['doc.keepCopy', 'fs.write', 'pdf.compress', 'pdf.open', 'pdf.redact', 'pdf.redactPreview']);
  const file = await put(main, 'plan.pdf', pdfOf(3));
  const version = decodeURIComponent((await fetched(main, file)).headers['x-office-version']);
  assert.ok(version);
  const one = await w.ok('pdf.open', { path: file, version });
  assert.equal(one.pages.length, 3);
  assert.equal(one.path, null, 'where it lies on the server is not said');
  assert.equal(one.name, 'plan.pdf');

  // A comment comes back as the end of the file only, signed by who is signed in, whatever the page says.
  const said = await w.ok('pdf.annotate', { id: one.id, changes: note, author: 'Somebody Else' });
  assert.equal(said.bytes, undefined);
  const whole = Buffer.concat([Buffer.from(pdfOf(3)), Buffer.from(said.tail)]);
  assert.equal(openPdf(whole).pageCount, 3);
  assert.equal(said.annotations[0].author, 'ann Example');

  const kept = await w.ok('pdf.assemble', { pages: pagesOf(said.id, 2, 0), path: file, base: version });
  assert.equal(kept.path, file);
  assert.equal(kept.bytes, undefined);
  assert.notEqual(kept.version, version);
  assert.equal(openPdf((await fetched(main, file)).bytes).pageCount, 2);
  await w.no('pdf.assemble', { pages: pagesOf(said.id, 0), path: file, base: version }, 'conflict');
  await w.no('pdf.open', { path: file, version }, 'conflict');

  // A new name, a copy handed back, and a place that is not a PDF's.
  const fresh = await w.ok('pdf.assemble', { pages: pagesOf(one.id, 1), path: '/new/one page.pdf', title: 'One' });
  assert.equal(fresh.name, 'one page.pdf');
  assert.equal(openPdf(Buffer.from((await w.ok('pdf.assemble', { pages: pagesOf(one.id, 0) })).bytes)).pageCount, 1);
  for (const at of ['/new/a.docx', '/new/a.png', '/new/a.html']) await w.no('pdf.assemble', { pages: pagesOf(one.id, 0), path: at }, 'bad-request');
  for (const at of ['C:\\a.pdf', '/etc/a.pdf', '/new/../../a.pdf', '/scratch/1/a.pdf']) await w.no('pdf.assemble', { pages: pagesOf(one.id, 0), path: at }, 'not-found');
  await w.close();
});

test('one window\'s PDFs are not another\'s, nor another person\'s', async () => {
  const a = await windowFor(main);
  const b = await windowFor(main);
  const c = await windowFor(main, 'pdf', { person: 'bob' });
  const file = await put(main, 'mine.pdf', pdfOf(2));
  const { id } = await a.ok('pdf.open', { path: file });
  for (const w of [b, c]) {
    for (const [name, args] of [
      ['annotations', { id }], ['fields', { id }], ['navigation', { id }], ['unlock', { id, password: 'x' }], ['close', { id }],
      ['annotate', { id, changes: note }], ['fill', { id, values: {} }], ['assemble', { pages: pagesOf(id, 0) }], ['printPages', { pages: pagesOf(id, 0) }],
      ['compressPlan', { pages: pagesOf(id, 0) }], ['matchQuads', { source: id, page: 0, query: 'Sheet' }], ['redactPlan', { sources: [id] }],
      ['redact', { pages: pagesOf(id, 0) }], ['redactPreview', { pages: pagesOf(id, 0) }],
    ]) await w.no(`pdf.${name}`, args, 'pdf-gone');
  }
  await c.no('pdf.open', { path: file }, 'not-found');
  assert.equal((await a.ok('pdf.annotations', { id })).length, 0, 'and it is still open where it was opened');
  await a.ok('pdf.close', { id });
  await a.no('pdf.annotations', { id }, 'pdf-gone');
  await Promise.all([a, b, c].map((w) => w.close()));
});

test('what a PDF window may ask is asked by no other app, and what is not online says so', async () => {
  const word = await windowFor(main, 'word');
  for (const name of ['open', 'assemble', 'printPages', 'redact']) await word.no(`pdf.${name}`, {}, 'desktop-only');
  await word.close();
  const w = await windowFor(main);
  for (const name of ['pdf.inspect', 'pdf.text', 'pdf.addText', 'pdf.addCheckboxes', 'ocr.recognize', 'print.pagePdf']) await w.no(name, { path: 'C:\\Windows\\win.ini' }, 'desktop-only');
  assert.ok(!w.contract.methods.pdf?.includes('inspect'));
  // Another kind of file under a PDF's name in the token is not opened.
  const plan = await put(main, 'plan.txt', Buffer.from('a plan'));
  await w.no('pdf.open', { path: `/f/${plan.split('/')[2]}/plan.pdf` }, 'bad-request');
  await w.no('pdf.open', { path: '/local/1/a.pdf' }, 'not-found');
  await w.no('pdf.open', {}, 'bad-request');
  // Nor is the person's PDF put in the place of a file of another kind.
  const { id } = await w.ok('pdf.open', { bytes: pdfOf(1), name: 'a.pdf' });
  await w.no('pdf.assemble', { pages: pagesOf(id, 0), path: `/f/${plan.split('/')[2]}/plan.pdf` }, 'desktop-only');
  await w.close();
});

test('a file that may only be looked at is not saved over', async () => {
  const w = await windowFor(main);
  const file = await put(main, 'look.pdf', pdfOf(1));
  const { id } = await w.ok('pdf.open', { path: file });
  await w.no('pdf.assemble', { pages: pagesOf(id, 0), path: file }, 'read-only');
  await w.close();
});

test('a protected PDF opens with its password, which is neither kept nor logged', async () => {
  const w = await windowFor(main);
  const secret = 'Zebra-Quartz-417';
  const bytes = new Uint8Array(protectPdf(Buffer.from(pdfOf(2)), { kind: 'aes-256', user: secret, owner: 'owner-of-it' }));
  const one = await w.ok('pdf.open', { bytes, name: 'pay.pdf' });
  assert.equal(one.locked, true);
  assert.equal((await w.ok('pdf.unlock', { id: one.id, password: 'Wrong-Guess-99' })).wrong, true);
  assert.equal((await w.ok('pdf.unlock', { id: one.id, password: secret })).pages.length, 2);
  // Saved, it is as protected as it was; its recovery copy too.
  const kept = await w.ok('pdf.assemble', { pages: pagesOf(one.id, 0), path: '/new/pay one.pdf' });
  assert.equal(openPdf((await fetched(main, kept.path)).bytes).locked, true);
  await w.ok('doc.keepCopy', { name: 'pay.pdf', pages: pagesOf(one.id, 1) });
  const all = [];
  const walk = (at) => { for (const e of fs.readdirSync(at, { withFileTypes: true })) { const f = path.join(at, e.name); if (e.isDirectory()) walk(f); else all.push(fs.readFileSync(f)); } };
  walk(path.join(base, 'main'));
  assert.ok(all.length > 3);
  for (const word of [secret, 'Wrong-Guess-99']) {
    assert.ok(!all.some((b) => b.includes(word)), 'no file of the server has it');
    assert.ok(!JSON.stringify(logged).includes(word), 'nor has the log');
  }
  await w.leave();
  const [copy] = (await ask(main, 'GET', '/api/start')).value.recovery;
  assert.deepEqual([copy.app, copy.name], ['pdf', 'pay.pdf']);
  const again = await windowFor(main);
  assert.equal(openPdf(Buffer.from((await again.ok('doc.readCopy', { file: copy.file })).bytes)).locked, true);
  await again.ok('doc.dropCopy', {});
  await again.close();
});

test('a damaged PDF and one over the limit are refused in plain words', async () => {
  const at = await start('small', { limits: { file: 20_000 } });
  const w = await windowFor(at);
  assert.equal(await w.no('pdf.open', { bytes: new Uint8Array(Buffer.from('not a PDF at all')), name: 'bad.pdf' }, 'failed'), 'bad.pdf is not a PDF.');
  assert.match(await w.no('pdf.open', { bytes: new Uint8Array(20_001), name: 'big.pdf' }, 'too-large'), /larger|big|MB/i);
  await w.close();
});

test('a result over the limit goes to the page, and is not lost', async () => {
  const at = await start('over', { limits: { file: pdfOf(1).length + 200 } });
  const w = await windowFor(at);
  const { id } = await w.ok('pdf.open', { bytes: pdfOf(1), name: 'a.pdf' });
  const made = await w.ok('pdf.assemble', { pages: pagesOf(id, 0, 0, 0, 0, 0, 0), path: '/new/six.pdf' });
  assert.equal(made.large, true);
  assert.equal(made.path, undefined);
  assert.equal(openPdf(Buffer.from(made.bytes)).pageCount, 6);
  assert.equal((await ask(at, 'GET', '/api/files')).value.nodes.length, 0);
  await w.close();
});

test('redaction and Reduce File Size are kept by the server, and handed back when no place is named', async () => {
  const w = await windowFor(main);
  const { id } = await w.ok('pdf.open', { bytes: pdfOf(2, 'Secret'), name: 's.pdf' });
  const { quads, count } = await w.ok('pdf.matchQuads', { source: id, page: 0, query: 'Secret' });
  assert.equal(count, 1);
  const marked = await w.ok('pdf.annotate', { id, changes: { add: [{ page: 0, type: 'Redact', quads }] } });
  const pages = pagesOf(marked.id, 0, 1);
  assert.ok((await w.ok('pdf.redactPreview', { pages, images: {} })).removed.glyphs > 0);
  const kept = await w.ok('pdf.redact', { pages, images: {}, path: '/new/s redacted.pdf' });
  assert.ok(kept.removed.glyphs > 0);
  assert.equal(kept.name, 's redacted.pdf');
  assert.ok((await w.ok('pdf.redact', { pages, images: {} })).bytes.length > 100);

  const plan = await w.ok('pdf.compressPlan', { pages: pagesOf(id, 0, 1), dpi: 150 });
  const other = await windowFor(main);
  await other.no('pdf.compress', { token: plan.token, dpi: 150, images: {} }, 'pdf-gone');
  await other.close();
  const small = await w.ok('pdf.compress', { token: plan.token, dpi: 150, images: {}, path: '/new/s small.pdf' });
  assert.ok(small.before > 0 && small.after > 0 && small.path);
  await w.no('pdf.compress', { token: plan.token, dpi: 150, images: {} }, 'pdf-gone');
  await w.close();
});

test('what is printed is a PDF of its own, served once to the person who asked, with nothing in it that acts', async () => {
  const w = await windowFor(main);
  const acting = Buffer.from(pdfOf(1)).toString('latin1').replace(/\/Type\s*\/Page\b(?!s)/, '$& /AA << /O << /S /JavaScript /JS (app.alert\\(1\\)) >> >>');
  const { id } = await w.ok('pdf.open', { bytes: new Uint8Array(Buffer.from(acting, 'latin1')), name: 'act.pdf' });
  assert.match(Buffer.from((await w.ok('pdf.assemble', { pages: pagesOf(id, 0) })).bytes).toString('latin1'), /app\.alert/, 'the file has a script to leave out');
  const { print, as } = await w.ok('pdf.printPages', { pages: pagesOf(id, 0), title: 'act.pdf' });
  assert.equal(as, 'pdf');
  const got = await ask(main, 'GET', `/print/${print}`);
  assert.equal(got.status, 200);
  assert.match(String(got.headers['content-type']), /application\/pdf/);
  assert.doesNotMatch(got.bytes.toString('latin1'), /JavaScript|app\.alert/);
  assert.notEqual((await ask(main, 'GET', `/print/${print}`, { person: 'bob' })).status, 200);
  await w.close();
});

test('a person whose plan has no PDF opens no window of it, and cannot upload one', async () => {
  const at = await start('barred', { barred: ['bob'] });
  const made = await ask(at, 'POST', '/api/window', { person: 'bob', body: JSON.stringify({ app: 'pdf', file: null }) });
  assert.equal(made.status, 403);
  assert.match(made.bytes.toString(), /not part of your plan/);
  assert.equal((await ask(at, 'POST', '/api/upload', { person: 'bob', headers: { 'x-office-name': 'a.pdf' }, body: Buffer.from(pdfOf(1)) })).status, 403);
});

/* ── the engine's half, without a server ─────────────────────────────────── */

test('the PDFs held have a most: the one asked for longest ago goes first, and never one in use', async () => {
  const size = pdfOf(1).length;
  const call = pdfCalls(createPdfService({ memoryFiles: () => null, online: true }), { most: size * 2.5 });
  const [a, b] = [await call('open', { bytes: pdfOf(1), name: 'a' }, 1), await call('open', { bytes: pdfOf(1), name: 'b' }, 1)];
  await call('annotations', { id: a.id }, 1);
  const c = await call('open', { bytes: pdfOf(1), name: 'c' }, 2);
  await assert.rejects(call('annotations', { id: b.id }, 1), { code: 'pdf-gone' });
  assert.deepEqual(await call('annotations', { id: a.id }, 1), []);
  // Both at once are more than fits beside a third, and are still there for the call that names them.
  const d = await call('open', { bytes: pdfOf(1), name: 'd' }, 1);
  const got = await call('assemble', { pages: [...pagesOf(d.id, 0), ...pagesOf(a.id, 0)] }, 1).catch((err) => err.code);
  assert.ok(got === 'pdf-gone' || got.bytes);
  await assert.rejects(call('annotations', { id: c.id }, 2), { code: 'pdf-gone' });
});

test('a window that goes takes its PDFs with it, after what it had asked for', async () => {
  const call = pdfCalls(createPdfService({ memoryFiles: () => null, online: true }), { most: 1e9 });
  const one = call('open', { bytes: pdfOf(1), name: 'a' }, 1);
  const two = await call('open', { bytes: pdfOf(1), name: 'b' }, 2);
  await call('leave', {}, 1);
  await assert.rejects(call('annotations', { id: (await one).id }, 1), { code: 'pdf-gone' });
  assert.deepEqual(await call('annotations', { id: two.id }, 2), []);
  await assert.rejects(call('inspect', { path: 'C:/Windows/win.ini' }, 1), /not a call about a PDF/);
  await assert.rejects(call('constructor', {}, 1), /not a call about a PDF/);
});
