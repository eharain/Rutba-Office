// The online version's list of calls, held to the contract the windows are
// written against, and the parcels those calls travel in.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { METHODS } from '@rutba/office-shell/contract';
import { TABLE, contractFor, counts, rowFor, HEARD } from '../packages/office-online/src/policy.js';
import { pack, unpack } from '../packages/office-online/src/wire.js';
import { pageCalls } from '../packages/office-online/browser/page.js';
import { DESKTOP_ONLY } from '../packages/office-online/src/errors.js';
import { cleanName, diskName, fileToken, newToken, readToken, versionToken } from '../packages/office-online/src/names.js';

test('every call offered is one the contract names, and says who answers it', () => {
  for (const [group, rows] of Object.entries(TABLE)) {
    for (const [name, row] of Object.entries(rows)) {
      assert.ok(METHODS[group]?.includes(name), `${group}.${name} is not in the contract`);
      assert.match(row.by, /^(page|server|engine|pdf)$/);
    }
  }
  const offered = contractFor();
  assert.equal(offered.place, 'online');
  for (const event of HEARD) assert.ok(offered.events.includes(event), event);
  assert.equal(rowFor('doc', '__proto__'), null);
  assert.equal(rowFor('constructor', 'name'), null);
  assert.equal(rowFor('fs', 'writeText'), null);
  // Offered to the windows of one app, a call is not there for the others or for none.
  assert.ok(rowFor('fs', 'write', 'image') && contractFor('image').methods.fs.includes('write'));
  for (const app of [null, 'word', 'sheets', 'slides', 'constructor']) {
    assert.equal(rowFor('fs', 'write', app), null);
    assert.ok(!contractFor(app).methods.fs.includes('write'));
  }
  // The PDF calls are for a PDF window alone, and what needs the text reader is offered to nobody.
  assert.ok(rowFor('pdf', 'open', 'pdf') && !rowFor('pdf', 'open', 'word') && !rowFor('pdf', 'open', 'image'));
  for (const name of ['text', 'inspect', 'addText', 'addCheckboxes']) assert.equal(rowFor('pdf', name, 'pdf'), null, name);
  assert.ok(counts());
});

test('the page answers exactly the calls the list says are its own', () => {
  const named = (groups, own = () => true) => Object.entries(groups).flatMap(([g, rows]) => Object.entries(rows).filter(([, row]) => own(row)).map(([n]) => `${g}.${n}`)).sort();
  assert.deepEqual(named(pageCalls({})), named(TABLE, (row) => row.by === 'page'));
});

test('a file in My files is read whole through the download address, and no other place is', async (t) => {
  const asked = [];
  t.mock.method(globalThis, 'fetch', async (at) => { asked.push(at); return new Response(new Uint8Array([80, 75, 3])); });
  const { fs: files } = pageCalls({});
  const { bytes, stat } = await files.read({ path: '/f/abc123/a plan.docx' });
  assert.deepEqual([...bytes], [80, 75, 3]);
  assert.deepEqual([stat.name, stat.ext, stat.size], ['a plan.docx', '.docx', 3]);
  assert.deepEqual(asked, ['api/download?file=%2Ff%2Fabc123%2Fa%20plan.docx']);
  for (const path of ['C:\\Users\\a.docx', '/etc/passwd', '//other.example/f/x/a.docx', 'https://other.example/f/x/a.docx', '/t/abc/a.docx']) await assert.rejects(files.read({ path }), { code: 'desktop-only' });
  assert.equal(asked.length, 1);
});

test('presenting in two windows is refused before a tab is opened for it', async () => {
  const { win } = pageCalls({ apps: new Set(['slides']) });
  await assert.rejects(async () => win.create({ app: 'slides', query: { presenter: 'd1' } }), { code: 'desktop-only' });
});

test('what works on the desktop only is said in one way', () => {
  const client = fs.readFileSync(new URL('../packages/office-shell/src/client.js', import.meta.url), 'utf8');
  assert.ok(client.includes(`ONLY_ON_DESKTOP = '${DESKTOP_ONLY}'`));
});

test('no row that reaches the server takes a plain path', () => {
  for (const [group, rows] of Object.entries(TABLE)) {
    for (const [name, row] of Object.entries(rows)) {
      if (row.by === 'page') continue;
      for (const [field, type] of Object.entries(row.args || {})) {
        if (!/path|file/i.test(field)) continue;
        if (group === 'app' || name === 'saveLosses' || name === 'open') continue;
        assert.match(type, /^(file|save|make|kept)$/, `${group}.${name} takes ${field} as ${type}`);
      }
    }
  }
});

test('a parcel carries what a call may hold, and comes back the same', () => {
  const at = new Date('2026-01-02T03:04:05Z');
  const value = {
    text: 'a\u0001b', nil: null, some: [undefined, 1], n: [NaN, Infinity, -Infinity, 1.5], at,
    map: new Map([['a', new Uint8Array([1, 2, 3])], [2, { deep: [new Set([1, 'x'])] }]]),
    bytes: new Uint8Array(70000).fill(7), empty: new Uint8Array(0),
  };
  const back = unpack(pack(value));
  assert.deepEqual(back, value);
  assert.ok(Object.is(unpack(pack({ z: -0 })).z, -0));
});

test('a broken or hostile parcel is refused in one way', () => {
  const good = pack({ a: new Uint8Array(10), b: 1 });
  const bad = [new Uint8Array(0), new Uint8Array(3), new Uint8Array([255, 255, 255, 255]), good.slice(0, good.length - 1), new Uint8Array([...good, 0])];
  const written = (text) => {
    const body = new TextEncoder().encode(text);
    const out = new Uint8Array(4 + body.length);
    new DataView(out.buffer).setUint32(0, body.length, true);
    out.set(body, 4);
    return out;
  };
  bad.push(written('{'), written('null'), written('{"v":1}'), written('{"v":1,"parts":[-1]}'), written('{"v":1,"parts":[1e99]}'));
  bad.push(written('{"v":{"\\u0001":"b","i":4,"k":"Uint8Array"},"parts":[]}'));
  bad.push(written(`{"v":${'['.repeat(5000)}${']'.repeat(5000)},"parts":[]}`));
  for (const [i, b] of bad.entries()) assert.throws(() => unpack(b), (err) => err.code === 'bad-request', `case ${i}`);
  const sly = unpack(written('{"v":{"__proto__":{"admin":true},"a":1},"parts":[]}'));
  assert.equal(sly.admin, undefined);
  assert.equal({}.admin, undefined);
});

test('a token names a file by its id, and nothing else is a token', () => {
  assert.deepEqual(readToken(fileToken('abc', 'My file.docx'), ['f']).id, 'abc');
  assert.equal(readToken(newToken('a.docx'), ['new']).name, 'a.docx');
  assert.equal(readToken(versionToken('abc', 'v/1', 'a.docx'), ['v']).version, 'v/1');
  const never = [
    '/etc/passwd', 'C:\\Windows\\win.ini', '\\\\host\\share\\a.docx', '/f/../a.docx', '/f/a/../../b.docx', '/f/a.b/c.docx', '/f/a%2f..%2fb/c.docx',
    '/f//a.docx', 'f/a/b.docx', '', null, undefined, 4, {}, ['/f/a/b'], `/f/${'a'.repeat(201)}/b.docx`, '/x/a/b.docx', '/f/a\0/b.docx',
  ];
  for (const t of never) assert.throws(() => readToken(t, ['f']), (err) => err.code === 'not-found', String(t));
  assert.throws(() => readToken('/t/abc/a.docx', ['f']), (err) => err.code === 'not-found', 'a kind that was not asked for');
});

test('a file name is a name: no folders, no control characters, nothing the disk reads as its own', () => {
  for (const name of ['../../x.docx', '..\\x.docx', 'a/b.docx', 'a\0b.docx', '\u202Ecod.exe', '', '...', 'x'.repeat(900) + '.docx']) {
    const c = cleanName(name);
    assert.ok(c.length > 0 && c.length <= 200, name.slice(0, 20));
    assert.doesNotMatch(c, /[\\/\0-\x1f]/, name.slice(0, 20));
  }
  for (const name of ['CON.docx', 'nul', 'a:b.docx', 'a?.xlsx', 'end. ', '..']) {
    const d = diskName(name);
    assert.doesNotMatch(d, /[\\/:*?"<>|]|[. ]$/, name);
    assert.doesNotMatch(d, /^(con|nul|prn|aux)(\.|$)/i, name);
    assert.notEqual(d, '..');
  }
});
