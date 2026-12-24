// The person's clipboard while the machine lane's checks use it
// (apps/desktop/main/clipboard-kept.js), against a stand-in: what was there
// before is there after, however the checks end.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fakeClipboard } from '../packages/office-shell/src/electron/machine-fakes.js';
import { withClipboardKept } from '../apps/desktop/main/clipboard-kept.js';

class Item {
  constructor(parts) { this.parts = parts; this.types = Object.keys(parts); }
  async getType(type) { if (!(type in this.parts)) throw new Error(`no ${type}`); return this.parts[type]; }
}
const blob = (text, type) => new Blob([text], { type });
const sleep = async () => {};

/** A clipboard as the computer's is: an item read earlier answers with what is there when it is asked. */
function live() {
  const c = fakeClipboard({ Item });
  const written = [];
  return {
    ...c,
    written,
    writeText: async (s) => { written.push(s); await c.writeText(s); },
    read: async () => (await c.read()).map((item, i) => ({ types: item.types, getType: async (type) => (await c.read())[i].getType(type) })),
  };
}
const holds = async (c) => Promise.all((await c.read()).map(async (item) => Object.fromEntries(await Promise.all(item.types.map(async (t) => [t, await (await item.getType(t)).text()])))));
const theirs = { 'text/plain': 'their words', 'text/html': '<b>their words</b>' };
async function withTheirs() {
  const c = live();
  await c.write([new Item({ 'text/plain': blob(theirs['text/plain'], 'text/plain'), 'text/html': blob(theirs['text/html'], 'text/html') })]);
  return c;
}

test('what the person had is there again after the checks, words and page both', async () => {
  const c = await withTheirs();
  const went = await withClipboardKept({ clip: c, Item, sleep }, async () => {
    assert.equal(await c.readText(), 'machine probe 0');
    await c.writeText('machine words');
  });
  assert.equal(went, 'ran');
  assert.deepEqual(await holds(c), [theirs]);
});

test('it is there again when the clipboard answers no probe, and when a check throws', async () => {
  const c = await withTheirs();
  let ran = false;
  assert.equal(await withClipboardKept({ clip: c, plain: { ...c, readText: async () => 'another program' }, Item, sleep }, () => { ran = true; }), 'unreachable');
  assert.equal(ran, false);
  assert.equal(c.written.length, 10);
  assert.deepEqual(await holds(c), [theirs]);
  await assert.rejects(withClipboardKept({ clip: c, Item, sleep }, async () => { await c.writeText('x'); throw new Error('stopped'); }), /stopped/);
  assert.deepEqual(await holds(c), [theirs]);
});

test('a clipboard that cannot be read is written over by nothing; one busy at first is waited for', async () => {
  const c = await withTheirs();
  const refuses = { ...c, read: async () => { throw new Error('busy'); } };
  assert.equal(await withClipboardKept({ clip: refuses, Item, sleep }, () => assert.fail('it ran')), 'unread');
  assert.deepEqual(c.written, []);
  assert.deepEqual(await holds(c), [theirs]);
  let left = 3;
  const busy = { ...c, read: async () => { if (left-- > 0) throw new Error('busy'); return c.read(); } };
  assert.equal(await withClipboardKept({ clip: busy, Item, sleep }, async () => {}), 'ran');
  assert.deepEqual(await holds(c), [theirs]);
});

test('an empty clipboard is empty again; items that cannot be marked go back as they were', async () => {
  const empty = live();
  assert.equal(await withClipboardKept({ clip: empty, Item, sleep }, async () => {}), 'ran');
  assert.deepEqual(await holds(empty), []);
  const c = await withTheirs();
  assert.equal(await withClipboardKept({ clip: { ...c, write: async () => { throw new Error('cannot be marked'); } }, plain: c, Item, sleep }, async () => {}), 'ran');
  assert.deepEqual(await holds(c), [theirs]);
});

test('the machine lane writes to the computer\'s clipboard only while it is kept', () => {
  const code = fs.readFileSync(new URL('../apps/desktop/main/verify-machine.js', import.meta.url), 'utf8').replace(/\r\n/g, '\n');
  const before = code.slice(0, code.indexOf('async function systemChecks('));
  assert.match(before, /withClipboardKept\(\{ clip: c, plain: electronClipboard, Item: ClipboardItem \}, \(\) => systemChecks\(/);
  assert.doesNotMatch(before, /\.(writeText|write|clear)\(|writeParts\(|writeImage\(/);
  assert.equal(code.split('systemChecks(').length, 3, 'called once, from there');
});
