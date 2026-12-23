// The one copy service (packages/office-shell/src/electron/copy.js) against a
// stand-in clipboard that refuses, is held, loses what it was given, or has it
// overwritten by another program.
import test from 'node:test';
import assert from 'node:assert/strict';
import { copier, copiedByBrowser, pngSize, unrecorded, keepOutType, COPY_LIMIT } from '../packages/office-shell/src/electron/copy.js';
import { fakeClipboard } from '../packages/office-shell/src/electron/machine-fakes.js';
import { takeCopies } from '../apps/desktop/renderer/copy-out.js';

const Item = (parts) => ({ types: Object.keys(parts), getType: async (type) => parts[type] });

/** A clock that moves only when the copy service waits. */
function clock() {
  let time = 0;
  return { now: () => time, sleep: async (ms) => { time += ms; } };
}

/** A small PNG's first bytes, `width` by `height`. */
function png(width, height, fill = 0) {
  const b = Buffer.alloc(40, fill);
  b.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13], 0);
  b.write('IHDR', 12, 'latin1');
  b.writeUInt32BE(width, 16);
  b.writeUInt32BE(height, 20);
  return b;
}

/**
 * The fake clipboard with another program beside it: `held` (ms) keeps it open,
 * so writes are dropped and reads show nothing (or throw).
 */
async function setup({ held = 0, throws = false, refuse = false, lose = 0, empty = false, then = null, start = 'what was there' } = {}) {
  const t = clock();
  const real = fakeClipboard({});
  if (start) await real.writeText(start);
  const writes = [];
  const isHeld = () => t.now() < held;
  const adapter = {
    async read() {
      if (isHeld()) { if (throws) throw new Error('held'); return []; }
      return real.read();
    },
    async readText() {
      if (isHeld()) { if (throws) throw new Error('held'); return ''; }
      return real.readText();
    },
    async write(items) {
      writes.push(t.now());
      if (refuse) throw new Error('refused');
      if (isHeld()) { if (throws) throw new Error('held'); return; }
      if (lose > 0) { lose -= 1; if (empty) await real.clear(); return; }
      await real.write(items);
      if (then != null) { const words = then; then = null; await real.writeText(words); }
    },
  };
  const copy = copier({ clipboard: () => adapter, Item, ...t });
  return { copy, real, writes, t };
}

test('words are written once and read back', async () => {
  const { copy, real, writes } = await setup();
  assert.deepEqual(await copy({ text: 'one\ntwo', html: '<b>one</b>' }), { ok: true });
  assert.equal(await real.readText(), 'one\ntwo');
  assert.deepEqual((await real.read())[0].types.sort(), ['text/html', 'text/plain']);
  assert.equal(writes.length, 1);
});

test('line endings changed by the computer are the same words', async () => {
  const { copy } = await setup({ then: 'one\r\ntwo' });
  assert.deepEqual(await copy({ text: 'one\ntwo' }), { ok: true });
});

test('a clipboard that refuses every write is answered as a failure, within a second', async () => {
  const { copy, real, writes, t } = await setup({ refuse: true });
  assert.deepEqual(await copy({ text: 'new' }), { ok: false });
  assert.equal(await real.readText(), 'what was there');
  assert.ok(writes.length > 3, `tried more than once: ${writes.length}`);
  assert.ok(t.now() >= COPY_LIMIT && t.now() < 1000, `gave up at ${t.now()} ms`);
});

for (const held of [50, 200, 500]) {
  for (const throws of [false, true]) {
    test(`held by another program for ${held} ms (${throws ? 'and saying so' : 'silently'}): the copy lands once it is let go`, async () => {
      const { copy, real, t } = await setup({ held, throws });
      assert.deepEqual(await copy({ text: 'new' }), { ok: true });
      assert.equal(await real.readText(), 'new');
      assert.ok(t.now() >= held && t.now() < 1000, `done at ${t.now()} ms`);
    });
  }
}

test('a refused copy with formatting is a failure, though the same words were there already', async () => {
  const { copy } = await setup({ refuse: true, start: 'same words' });
  assert.deepEqual(await copy({ text: 'same words', html: '<b>same words</b>' }), { ok: false });
  // Words alone: they are there, which is all that was asked.
  assert.deepEqual(await copy({ text: 'same words' }), { ok: true });
});

test('held for longer than the limit is a failure, and nothing is changed', async () => {
  const { copy, real } = await setup({ held: 5000 });
  assert.deepEqual(await copy({ text: 'new' }), { ok: false });
  assert.equal(await real.readText(), 'what was there');
});

test('content lost on the way is written again', async () => {
  for (const empty of [false, true]) {
    const { copy, real, writes } = await setup({ lose: 2, empty });
    assert.deepEqual(await copy({ text: 'new' }), { ok: true });
    assert.equal(await real.readText(), 'new');
    assert.equal(writes.length, 3);
  }
});

test('content lost every time is a failure', async () => {
  for (const empty of [false, true]) {
    const { copy } = await setup({ lose: Infinity, empty });
    assert.deepEqual(await copy({ text: 'new' }), { ok: false });
  }
});

test('overwritten by another program straight after: not a failure, and not written over', async () => {
  const { copy, real, writes } = await setup({ then: 'theirs' });
  assert.deepEqual(await copy({ text: 'mine' }), { ok: true, replaced: true });
  assert.equal(await real.readText(), 'theirs');
  assert.equal(writes.length, 1);
});

test('a newer copy stops an older one that was still trying', async () => {
  const { copy, real } = await setup({ held: 100 });
  const [first, second] = await Promise.all([copy({ text: 'older' }), copy({ text: 'newer' })]);
  assert.equal(second.ok, true);
  assert.equal(first.ok, true);
  assert.equal(await real.readText(), 'newer');
});

test('a picture goes on as PNG and is known by its size', async () => {
  const { copy, real } = await setup();
  assert.deepEqual(await copy({ png: png(30, 20) }), { ok: true });
  const [item] = await real.read();
  assert.deepEqual(item.types, ['image/png']);
  assert.deepEqual(pngSize(Buffer.from(await (await item.getType('image/png')).arrayBuffer())), { width: 30, height: 20 });
});

test('a picture that never arrives is a failure, though one of the same size was there', async () => {
  const { copy, real } = await setup({ lose: Infinity, start: '' });
  await real.write([Item({ 'image/png': new Blob([png(30, 20, 1)]) })]);
  assert.deepEqual(await copy({ png: png(30, 20, 9) }), { ok: false });
});

test('nothing to copy is not a copy', async () => {
  const { copy, writes } = await setup();
  assert.deepEqual(await copy({}), { ok: false });
  assert.equal(writes.length, 0);
});

test('a check run on the computer’s own clipboard marks each copy to stay out of the history', async () => {
  const kept = fakeClipboard({});
  const adapter = unrecorded(kept, Item);
  await adapter.writeText('words');
  let types = (await kept.read())[0].types;
  for (const name of ['CanIncludeInClipboardHistory', 'CanUploadToCloudClipboard', 'ExcludeClipboardContentFromMonitorProcessing']) assert.ok(types.includes(keepOutType(name)), name);
  assert.equal(await kept.readText(), 'words');
  await adapter.write([Item({ 'image/png': new Blob([png(2, 2)]) })]);
  const [item] = await kept.read();
  assert.ok(item.types.includes('image/png') && item.types.includes(keepOutType('CanIncludeInClipboardHistory')));
  assert.deepEqual([...new Uint8Array(await (await item.getType(keepOutType('CanIncludeInClipboardHistory'))).arrayBuffer())], [0, 0, 0, 0]);
});

/** The browser's own copy, which answers nothing: what it writes arrives from `from` on the clock, or never. */
async function browser({ from = 0, writes = 'the words\r\nof it' } = {}) {
  const t = clock();
  const real = fakeClipboard({});
  await real.writeText('what was there');
  let runs = 0;
  const run = () => { runs += 1; if (t.now() >= from && writes != null) real.writeText(writes); };
  const ok = await copiedByBrowser({ adapter: real, run, selection: 'the words\nof it', ...t });
  return { ok, runs, t };
}

test('the browser’s own copy is done when the clipboard shows the words', async () => {
  const { ok, runs } = await browser();
  assert.equal(ok, true);
  assert.equal(runs, 1);
});

test('the browser’s own copy is tried again while the clipboard is held', async () => {
  const { ok, runs } = await browser({ from: 100 });
  assert.equal(ok, true);
  assert.ok(runs > 1);
});

test('the browser’s own copy that never arrives is not done, and is not waited for long', async () => {
  const { ok, t } = await browser({ writes: null });
  assert.equal(ok, false);
  assert.ok(t.now() < COPY_LIMIT);
});

/* ── the page's own Copy and Cut ──────────────────────────────────────── */

// A window with one text box that has words selected, and a clipboard that answers when told to.
function boxWindow({ type = 'text', from = 0, to = 5, answer = async () => {} } = {}) {
  const box = { tagName: 'INPUT', type, value: 'hello there', selectionStart: from, selectionEnd: to, readOnly: false, disabled: false };
  const commands = [];
  const document = { activeElement: box, execCommand: (name) => commands.push(name), getSelection: () => null };
  const win = new EventTarget();
  win.document = document;
  const written = [];
  let failures = 0;
  const stop = takeCopies(win, { write: async (parts) => { written.push(parts); await answer(); }, failed: () => { failures += 1; } });
  const fire = async (name) => {
    const event = new Event(name, { cancelable: true });
    win.dispatchEvent(event);
    await new Promise((done) => setImmediate(done));
    return event;
  };
  return { box, document, win, written, commands, fire, stop, failures: () => failures };
}

test('a copy in a text box goes to the service, not the browser', async () => {
  const page = boxWindow();
  const event = await page.fire('copy');
  assert.equal(event.defaultPrevented, true);
  assert.deepEqual(page.written, [{ text: 'hello' }]);
  assert.deepEqual(page.commands, []);
  assert.equal(page.failures(), 0);
});

test('a cut takes the words out only once the clipboard has them', async () => {
  const page = boxWindow();
  await page.fire('cut');
  assert.deepEqual(page.commands, ['delete']);

  const refused = boxWindow({ answer: async () => { throw new Error('no'); } });
  await refused.fire('cut');
  assert.deepEqual(refused.commands, []);
  assert.equal(refused.failures(), 1);
});

test('a cut whose selection has moved while it was being written takes nothing out', async () => {
  const page = boxWindow({ answer: async () => { page.box.selectionStart = 6; page.box.selectionEnd = 11; } });
  await page.fire('cut');
  assert.deepEqual(page.commands, []);
});

test('a password box, an empty selection and a copy already taken are left alone', async () => {
  for (const page of [boxWindow({ type: 'password' }), boxWindow({ from: 2, to: 2 })]) {
    const event = await page.fire('copy');
    assert.equal(event.defaultPrevented, false);
    assert.deepEqual(page.written, []);
  }
  const taken = boxWindow();
  const event = new Event('copy', { cancelable: true });
  event.preventDefault();
  taken.win.dispatchEvent(event);
  assert.deepEqual(taken.written, []);
});

test('once stopped, the browser is left to copy', async () => {
  const page = boxWindow();
  page.stop();
  const event = await page.fire('copy');
  assert.equal(event.defaultPrevented, false);
});
