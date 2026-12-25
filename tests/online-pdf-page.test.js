// A PDF window's own half online: what it asks the server, and what it does when the server's copy of a PDF is gone.
import test from 'node:test';
import assert from 'node:assert/strict';
import { pdfPage } from '../packages/office-online/browser/pdf.js';

const bytes = (...list) => new Uint8Array(list);
const refused = (code, message = code) => Object.assign(new Error(message), { code });

/** A server that knows PDFs by names it makes up, and lets one go when told to. */
function server(answers = {}) {
  const asked = [];
  const held = new Set();
  let n = 0;
  const call = async (group, name, given) => {
    asked.push([`${group}.${name}`, structuredClone(given)]);
    const names = [given.id, given.source, ...(given.sources || []), ...(given.pages || []).map((p) => p.source), given.token].filter(Boolean);
    if (name !== 'open' && name !== 'close' && names.some((id) => !held.has(id))) throw refused('pdf-gone');
    const said = await answers[name]?.(given);
    if (said) {
      for (const k of ['id', 'token']) if (said[k]) held.add(said[k]);
      return said;
    }
    if (name === 'close') return { closed: held.delete(given.id) };
    if (name === 'open') { n += 1; held.add(`s${n}`); return { id: `s${n}`, pages: [{}, {}], locked: false }; }
    return {};
  };
  return { call, asked, held, of: (name) => asked.filter(([k]) => k === name).map(([, v]) => v), next: () => { n += 1; held.add(`s${n}`); return `s${n}`; } };
}
function windowOn(at, file = { bytes: bytes(1, 2, 3), stat: { version: 'v1' } }) {
  const seen = { made: [], toComputer: [], printed: [] };
  const page = pdfPage({
    call: at.call,
    readFile: async () => file,
    print: async (...a) => { seen.printed.push(a); },
    toComputer: (f, why) => { seen.toComputer.push([f, why]); },
    made: (p) => seen.made.push(p),
  });
  return { ...page, seen };
}
const FILE = '/f/7/plan.pdf';
const opened = async (page, path = FILE) => {
  await page.read({ path });
  return (await page.pdf.open({ path })).id;
};

test('a file of My files is opened by its token and the version that was read, and saved over that version', async () => {
  const at = server({ assemble: (a) => ({ path: a.path, name: 'plan.pdf', version: 'v2' }) });
  const page = windowOn(at);
  const id = await opened(page);
  assert.deepEqual(at.of('pdf.open'), [{ path: FILE, version: 'v1' }], 'its bytes are not sent back');
  assert.notEqual(id, 's1', 'the window has the page\'s own name for it');
  await page.pdf.assemble({ pages: [{ source: id, page: 1, rotate: 90 }], path: FILE });
  await page.pdf.assemble({ pages: [{ source: id, page: 0, rotate: 0 }], path: FILE });
  assert.deepEqual(at.of('pdf.assemble'), [
    { pages: [{ source: 's1', page: 1, rotate: 90 }], path: FILE, base: 'v1' },
    { pages: [{ source: 's1', page: 0, rotate: 0 }], path: FILE, base: 'v2' },
  ]);
  assert.deepEqual(page.seen.made, [], 'the same file is no new one');
});

test('a file of the person\'s own computer is sent, and saved over what it became in My files', async () => {
  const at = server({ assemble: (a) => ({ path: a.path, version: 'v5' }) });
  const page = windowOn(at, { bytes: bytes(9, 9), stat: {} });
  const id = await opened(page, '/local/1/mine.pdf');
  assert.deepEqual(at.of('pdf.open'), [{ bytes: bytes(9, 9), name: 'mine.pdf' }]);
  page.kept({ path: '/f/8/mine.pdf', version: 'v4' });
  await page.pdf.assemble({ pages: [{ source: id, page: 0 }], path: '/f/8/mine.pdf' });
  assert.equal(at.of('pdf.assemble')[0].base, 'v4');
});

test('a PDF the server let go is opened again, with its password, and the call is made once more', async () => {
  const at = server({ unlock: (a) => (a.password === 'Zebra-417' ? { pages: [{}] } : { wrong: true }), annotations: () => [{ page: 0 }] });
  const page = windowOn(at);
  const id = await opened(page);
  assert.equal((await page.pdf.unlock({ id, password: 'wrong' })).wrong, true);
  assert.equal((await page.pdf.unlock({ id, password: 'Zebra-417' })).id, id);
  at.held.clear();
  at.asked.length = 0;
  // Two at once wait for the same opening.
  const [a, b] = await Promise.all([page.pdf.annotations({ id }), page.pdf.fields({ id })]);
  assert.equal(a.length, 1);
  assert.deepEqual(b, {});
  assert.equal(at.of('pdf.open').length, 1);
  assert.deepEqual(at.of('pdf.unlock'), [{ id: 's2', password: 'Zebra-417' }], 'the one that opened it, and not the wrong one');
  for (const [name, given] of at.asked) if (name !== 'pdf.unlock') assert.ok(!JSON.stringify(given).includes('Zebra'), `the password went with ${name}`);
});

test('one that is gone again at once is an error, not a circle', async () => {
  const at = server({ annotations: () => { throw refused('pdf-gone'); } });
  const page = windowOn(at);
  const id = await opened(page);
  await assert.rejects(page.pdf.annotations({ id }), { code: 'pdf-gone' });
  assert.equal(at.of('pdf.annotations').length, 2);
});

test('a file saved by somebody else meanwhile is not taken for the one in the window', async () => {
  let newer = false;
  const at = server({ open: (a) => { if (a.path && newer) throw refused('conflict'); return null; } });
  const page = windowOn(at);
  const id = await opened(page);
  newer = true;
  at.held.clear();
  await page.pdf.annotations({ id });
  assert.deepEqual(at.of('pdf.open').at(-1), { bytes: bytes(1, 2, 3), name: 'plan.pdf' });
});

test('a comment comes back as the end of the file, and both PDFs go on', async () => {
  let made;
  const at = server({ annotate: () => ({ id: made, tail: bytes(4, 5), added: 1 }) });
  const page = windowOn(at);
  const id = await opened(page);
  made = at.next();
  const next = await page.pdf.annotate({ id, changes: {} });
  assert.deepEqual(next.bytes, bytes(1, 2, 3, 4, 5));
  assert.equal(next.tail, undefined);
  assert.notEqual(next.id, id);
  at.held.clear();
  await page.pdf.annotations({ id: next.id });
  assert.deepEqual(at.of('pdf.open').at(-1).bytes, bytes(1, 2, 3, 4, 5), 'with the comment in it');
  await page.pdf.annotations({ id });
  assert.deepEqual(at.of('pdf.open').at(-1), { path: FILE, version: 'v1' }, 'and the one before it, for Undo');
});

test('a result larger than My files takes, or with no room left there, goes to the person\'s own computer whole', async () => {
  let how = 'large';
  const at = server({
    assemble: (a) => {
      if (a.path && how === 'full') throw refused('full', 'My files are full.');
      return { bytes: bytes(7, 7, 7), ...(a.path ? { large: true } : {}) };
    },
  });
  const page = windowOn(at);
  const id = await opened(page);
  for (how of ['large', 'full']) {
    const said = await page.pdf.assemble({ pages: [{ source: id, page: 0 }], path: '/new/4/big.pdf' });
    assert.equal(said.path, null);
    const [file, why] = page.seen.toComputer.at(-1);
    assert.equal(file.name, 'big.pdf');
    assert.deepEqual(new Uint8Array(await file.arrayBuffer()), bytes(7, 7, 7));
    assert.equal(why, how === 'full' ? 'My files are full.' : null);
  }
  assert.deepEqual(page.seen.made, []);
  // Asked for as bytes, it is the caller's.
  how = 'large';
  assert.deepEqual((await page.pdf.assemble({ pages: [{ source: id, page: 0 }] })).bytes, bytes(7, 7, 7));
  assert.equal(page.seen.toComputer.length, 2);
});

test('another refusal of a save is the window\'s to show, and nothing is given out in its place', async () => {
  const at = server({ assemble: () => { throw refused('conflict'); } });
  const page = windowOn(at);
  const id = await opened(page);
  await assert.rejects(page.pdf.assemble({ pages: [{ source: id, page: 0 }], path: FILE }), { code: 'conflict' });
  assert.equal(at.of('pdf.assemble').length, 1);
  assert.equal(page.seen.toComputer.length, 0);
});

test('a new file is told of, and saved over from then on', async () => {
  const at = server({ redact: () => ({ path: '/f/9/a.pdf', version: 'n1' }), assemble: (a) => ({ path: a.path, version: 'n2' }), redactPlan: (a) => a.sources.map((source) => ({ source, data: 1 })) });
  const page = windowOn(at);
  const id = await opened(page);
  assert.deepEqual(await page.pdf.redactPlan({ sources: [id] }), [{ source: id, data: 1 }]);
  await page.pdf.redact({ pages: [{ source: id, page: 0 }], path: '/new/4/a.pdf', images: { [id]: { 3: 'x' } } });
  assert.deepEqual(at.of('pdf.redact')[0].images, { s1: { 3: 'x' } });
  assert.deepEqual(page.seen.made, ['/f/9/a.pdf']);
  await page.pdf.assemble({ pages: [{ source: id, page: 0 }], path: '/f/9/a.pdf' });
  assert.equal(at.of('pdf.assemble')[0].base, 'n1');
});

test('Reduce File Size asks its first step again when the server let it go between the two', async () => {
  let token = 0;
  const at = server({ compressPlan: () => { token += 1; return { token: `t${token}`, images: [] }; }, compress: (a) => ({ path: a.path, before: 9, after: 3, replaced: 1 }) });
  const page = windowOn(at);
  const id = await opened(page);
  const plan = await page.pdf.compressPlan({ pages: [{ source: id, page: 0 }], dpi: 96 });
  at.held.clear();
  const said = await page.pdf.compress({ token: plan.token, dpi: 96, images: [], path: FILE });
  assert.equal(said.after, 3);
  assert.equal(at.of('pdf.compress').at(-1).token, 't2');
  assert.deepEqual(at.of('pdf.compressPlan')[1].pages, [{ source: 's2', page: 0 }]);
});

test('a recovery copy names the pages and the version, and one brought back is saved over its own file', async () => {
  const at = server({ readCopy: () => ({ bytes: bytes(1), name: 'plan.pdf', path: FILE, version: 'v0' }), assemble: (a) => ({ path: a.path }) });
  const page = windowOn(at);
  const id = await opened(page);
  await page.keepCopy({ key: 'k', kind: 'pdf', name: 'plan', path: FILE, pages: [{ source: id, page: 0 }] });
  assert.deepEqual(at.of('doc.keepCopy'), [{ name: 'plan', pages: [{ source: 's1', page: 0 }], path: FILE, base: 'v1' }]);
  await page.keepCopy({ name: 'x', path: null, pages: [{ source: id, page: 0 }] });
  assert.deepEqual(at.of('doc.keepCopy')[1], { name: 'x', pages: [{ source: 's1', page: 0 }] });
  await page.readCopy({ file: '/r/1/a' });
  await page.pdf.assemble({ pages: [{ source: id, page: 0 }], path: FILE });
  assert.equal(at.of('pdf.assemble')[0].base, 'v0', 'the version it was made from: a file saved since is a conflict');
});

test('printing shows the server\'s copy in the browser\'s own print window, and a closed PDF is closed there too', async () => {
  const at = server({ printPages: () => ({ print: 'p1', as: 'pdf' }) });
  const page = windowOn(at);
  const id = await opened(page);
  await page.pdf.printPages({ pages: [{ source: id, page: 0 }] });
  assert.deepEqual(page.seen.printed, [['p1', 'pdf']]);
  await page.pdf.close({ id });
  assert.equal(at.held.size, 0);
  assert.deepEqual(await page.pdf.close({ id }), { closed: true });
});
