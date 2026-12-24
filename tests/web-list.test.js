// Several web addresses in one source, shown one at a time (S86), and a source
// that goes to the next by itself (S84): what is saved, what the keys do, which
// pages are open, and when the shown one changes.
import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { addItem, emptyStack, normaliseItem, normaliseStack, updateItem } from '../packages/studio/src/stack.js';
import { normaliseSetup } from '../packages/studio/src/setup.js';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
let loaded = null;
const parts = () => {
  loaded ||= (async () => {
    const out = await esbuild.build({
      stdin: { contents: "export * from './web-list.js'; export * from './web-source.js'; export * from './flip-strip.js'; export * from './web-list-props.js';", resolveDir: path.join(root, 'apps/desktop/renderer/studio') },
      bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
      loader: { '.js': 'jsx', '.css': 'empty' }, jsx: 'automatic', external: ['react', 'react-dom', 'react/jsx-runtime'],
    });
    const file = path.join(root, 'node_modules', `.web-list-${process.pid}.mjs`);
    fs.writeFileSync(file, out.outputFiles[0].text);
    try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
  })();
  return loaded;
};

const [A, B, C, D] = ['a', 'b', 'c', 'd'].map((x) => `https://shop.example/${x}`);
const source = (o = {}) => normaliseItem({ id: 'w', kind: 'web', on: true, live: true, ref: A, refs: [A, B, C], ...o });

// Each looks again every few seconds while it holds a list, so all are let go at the end.
const made = [];
after(() => made.forEach((w) => w.dispose()));

/** WebSources over pages that answer when told to. */
async function web(items, { tall = false } = {}) {
  const { WebSources } = await parts();
  const open = new Map();
  const log = [];
  const on = {};
  const ctx = { drawImage() {}, putImageData() {} };
  globalThis.document = { createElement: () => ({ getContext: () => ctx }) };
  const shell = {
    on: (event, fn) => { on[event] = fn; return () => {}; },
    onTexture: (fn) => { on.texture = fn; return () => {}; },
    capture: {
      webOpen: async (o) => { open.set(o.id, o); log.push(`open ${o.id}`); },
      webClose: async ({ id }) => { open.delete(id); },
      webFlip: async ({ id, verb }) => { log.push(`${verb} ${id}`); },
      webSound: async ({ id, on: up }) => { log.push(`sound ${id} ${up}`); },
      webDrawn: async () => {},
    },
  };
  const w = new WebSources({ shell, onChange() {} });
  made.push(w);
  if (tall) w.setTall(true);
  w.sync(items);
  const idOf = (url, t = false) => [...open.keys()].find((k) => open.get(k).url === url && (open.get(k).height > open.get(k).width) === t);
  const state = (url, s, t) => w.state({ id: idOf(url, t), status: 'ready', reported: false, index: 0, count: 0, title: '', name: '', loop: false, ...s });
  const paint = (url, t) => w.texture({}, { id: idOf(url, t) });
  const answer = (url, s, t) => { state(url, s, t); paint(url, t); };
  return { w, log, open: () => [...new Set([...open.values()].map((o) => o.url))].sort(), isOpen: (url) => Boolean(idOf(url)), state, paint, answer, idOf };
}

test('a list is saved with the source, each address once, and an older Office shows the first', () => {
  assert.deepEqual(source({ refs: [B, A, B, '', 7] }).refs, [B, A]);
  assert.equal(source({ refs: [B, A] }).ref, B);
  assert.equal('refs' in source({ refs: [B] }), false);
  assert.equal('refs' in normaliseItem({ kind: 'web', ref: A }), false);
  assert.equal('refs' in normaliseItem({ kind: 'picture', ref: 'p', refs: [A, B] }), false);
  const { stack, id } = addItem(emptyStack(), { kind: 'web', ref: A, refs: [A, B], turn: 'scene' });
  const again = normaliseStack(JSON.parse(JSON.stringify(stack))).items[0];
  assert.deepEqual([again.refs, again.turn], [[A, B], 'scene']);
  const one = updateItem(stack, id, { refs: [B], ref: B }).items[0];
  assert.deepEqual([one.ref, 'refs' in one], [B, false]);
});

test('turning by itself is off unless set, and never faster than every three seconds', () => {
  assert.equal('turn' in source(), false);
  assert.equal(source({ turn: '30' }).turn, 30);
  assert.equal(source({ turn: 1 }).turn, 3);
  assert.equal(source({ turn: 99999 }).turn, 3600);
  for (const turn of ['often', 0, -4, null, undefined]) assert.equal('turn' in source({ turn }), false);
});

test('addresses are read one on a line, https only, none twice, and one still being typed is not called wrong', async () => {
  const { readAddresses } = await parts();
  const r = readAddresses(`${A}\r\n  ${B} \n\n${A}\nhttp://shop.example/x\nshop.example/y`);
  assert.deepEqual(r, { urls: [A, B], refused: ['http://shop.example/x', 'shop.example/y'] });
  assert.deepEqual(readAddresses('https:/'), { urls: [], refused: [] });
  assert.deepEqual(readAddresses(`${A} ${C}`, { have: [A] }).urls, [C]);
  assert.deepEqual(readAddresses('http://127.0.0.1:80/x').urls, []);
  assert.equal(readAddresses('http://127.0.0.1:80/x', { allowLoopback: true }).urls.length, 1);
  assert.equal(readAddresses(Array.from({ length: 130 }, (_, i) => `${A}/${i}`).join('\n'), { have: [A, B] }).urls.length, 98);
});

test('the next page is loaded ahead, and Next shows it at once', async () => {
  const items = [source()];
  const { w, answer, open } = await web(items);
  answer(A);
  answer(B);
  assert.equal(w.listOf(items[0]).at, 0);
  assert.ok(open().includes(B));
  w.next(items[0], 'next');
  assert.equal(w.refOf(items[0]), B);
  assert.equal(w.drawable(items[0]), w.page(items[0]).canvas);
  assert.ok(open().includes(C), 'the one after it is loaded now');
});

test('a page still loading leaves the one before it on show until it is drawn, in the tall picture too', async () => {
  const items = [source({ refs: [A, B, C, D] })];
  const { w, answer, state, paint } = await web(items, { tall: true });
  answer(A); answer(A, {}, true);
  w.next(items[0], 'next');
  assert.equal(w.refOf(items[0]), A);
  state(B, {});
  assert.equal(w.refOf(items[0]), A, 'loaded, not drawn');
  paint(B);
  assert.equal(w.refOf(items[0]), A, 'the tall one is not drawn');
  answer(B, {}, true);
  assert.equal(w.refOf(items[0]), B);
});

test('an address that does not answer is found out before it is reached, marked, and never shown', async () => {
  const items = [source({ refs: [A, B, C, D] })];
  const { w, answer, state, isOpen, open } = await web(items);
  answer(A);
  answer(B);
  assert.ok(isOpen(C), 'the ones further on are tried one at a time');
  assert.ok(!isOpen(D));
  state(C, { status: 'unavailable' });
  assert.deepEqual(w.listOf(items[0]).addresses.map((a) => a.silent), [false, false, true, false]);
  assert.ok(isOpen(D));
  answer(D);
  assert.ok(open().length <= 3);
  w.next(items[0], 'next');
  w.next(items[0], 'next');
  assert.notEqual(w.refOf(items[0]), C);
  answer(D);
  assert.equal(w.refOf(items[0]), D);
  w.next(items[0], 'previous');
  if (w.refOf(items[0]) === D) answer(B);
  assert.equal(w.refOf(items[0]), B);
});

test('the address on show that stops answering gives way to the next one that does', async () => {
  const items = [source()];
  const { w, answer, state } = await web(items);
  answer(A); answer(B);
  state(A, { status: 'unavailable' });
  assert.equal(w.refOf(items[0]), B);
});

test('with no other address answering there is nowhere to go, and the one shown stays', async () => {
  const items = [source({ refs: [A, B] })];
  const { w, answer, state } = await web(items);
  answer(A);
  state(B, { status: 'unavailable' });
  assert.equal(w.listOf(items[0]).others, false);
  w.next(items[0], 'next');
  assert.equal(w.refOf(items[0]), A);
});

test('Next goes through a page that holds several items before the next address, and back again', async () => {
  const items = [source({ refs: [A, B] })];
  const { w, answer, log, idOf } = await web(items);
  const deck = (index) => ({ reported: true, count: 3, index });
  answer(A, deck(1)); answer(B);
  w.next(items[0], 'next');
  assert.ok(log.includes(`next ${idOf(A)}`));
  assert.equal(w.refOf(items[0]), A);
  answer(A, deck(2));
  w.next(items[0], 'next');
  assert.equal(w.refOf(items[0]), B);
  // Back: to the last item, where the page already stands.
  w.next(items[0], 'previous');
  assert.equal(w.refOf(items[0]), A);
  // Round the list to the page again: it is asked for its first item, and shown when it has it.
  w.next(items[0], 'next');
  assert.equal(w.refOf(items[0]), B);
  w.next(items[0], 'next');
  assert.ok(log.includes(`first ${idOf(A)}`));
  assert.equal(w.refOf(items[0]), B);
  answer(A, deck(0));
  assert.equal(w.refOf(items[0]), A);
});

test('the sound goes with the source: on for the page shown, off for the one left', async () => {
  const items = [source({ refs: [A, B] })];
  const { w, answer, log, idOf } = await web(items);
  answer(A); answer(B);
  w.sound(items[0], true);
  w.next(items[0], 'next');
  assert.deepEqual(log.filter((l) => l.startsWith('sound')).sort(), [`sound ${idOf(A)} true`, `sound ${idOf(A)} false`, `sound ${idOf(B)} true`].sort());
  assert.equal(w.stateOf(items[0]).sound, true);
});

test('the address on show, taken out of the list, stays until another is drawn', async () => {
  const items = [source()];
  const { w, answer } = await web(items);
  answer(A);
  w.sync([source({ refs: [B, C] })]);
  assert.equal(w.refOf(items[0]), A);
  answer(B);
  assert.equal(w.refOf(items[0]), B);
});

test('a source with one address opens one page and is flipped as before', async () => {
  const items = [normaliseItem({ id: 'w', kind: 'web', on: true, live: true, ref: A })];
  const { w, answer, log, open, idOf } = await web(items);
  answer(A);
  w.next(items[0], 'next');
  assert.deepEqual(open(), [A]);
  assert.ok(log.includes(`next ${idOf(A)}`));
  assert.equal(w.watch, null);
});

// Written by the code of v2.30.0 (its newSetup, addItem and normaliseSetup), as its window adds a web page.
const saved = () => JSON.parse(fs.readFileSync(path.join(root, 'tests/fixtures/setup-2.30.0-web-page.json'), 'utf8'));

test('a setup saved in 2.30.0 with one web address opens unchanged', () => {
  const setup = normaliseSetup(saved());
  assert.deepEqual(JSON.parse(JSON.stringify(setup)), saved());
  const page = setup.stack.items.find((i) => i.kind === 'web');
  assert.equal(page.ref, 'https://shop.example/show/evening?loop=1');
  assert.deepEqual(['refs' in page, 'turn' in page], [false, false]);
});

test('its page is opened, flipped and heard as in 2.30.0, with nothing else asked of it', async () => {
  const { flipOffer, FlipStrip } = await parts();
  const items = normaliseSetup(saved()).stack.items.map((i) => (i.kind === 'web' ? { ...i, on: true, live: true } : i));
  const item = items.find((i) => i.kind === 'web');
  const url = item.ref;
  const { w, answer, log, open, idOf } = await web(items, { tall: true });
  const [wide, tall] = [idOf(url), idOf(url, true)];
  const said = { reported: true, index: 0, count: 12, title: 'Blue shawl', loop: true };
  for (const t of [false, true]) answer(url, said, t);
  assert.deepEqual(open(), [url]);
  for (const verb of ['next', 'previous']) await w.next(item, verb);
  // The last one, and round: the page goes round by itself, so Next is still only Next.
  for (const t of [false, true]) answer(url, { ...said, index: 11 }, t);
  await w.next(item, 'next');
  w.sound(item, true);
  w.sync(items);
  // These messages, in this order, are what 2.30.0 sends for the same presses.
  assert.deepEqual(log, [`open ${wide}`, `open ${tall}`, `next ${wide}`, `next ${tall}`, `previous ${wide}`, `previous ${tall}`, `next ${wide}`, `next ${tall}`, `sound ${wide} true`]);
  const offer = flipOffer(w.stateOf(item), w.listOf(item));
  assert.deepEqual([offer.canPrevious, offer.canNext, offer.index, offer.count, 'list' in offer], [true, true, 11, 12, false]);
  const html = renderToStaticMarkup(React.createElement(FlipStrip, { stack: { items }, web: w }));
  assert.match(html, /Blue shawl/);
  assert.doesNotMatch(html, /st-flip-at|st-flip-page/);
});

test('a slow page with one address is left loading, also beside a list', async () => {
  const one = normaliseItem({ id: 'one', kind: 'web', on: true, live: true, ref: D });
  const { w } = await web([one, source()]);
  for (const page of w.pages.values()) page.since -= 60000;
  w.look();
  assert.equal(w.statusOf(one), 'loading');
  assert.equal(w.silent(A), true);
});

/** WebTurns with a clock moved by hand. */
async function turns() {
  const { WebTurns } = await parts();
  let now = 0;
  let timers = [];
  const pressed = [];
  const t = new WebTurns({ next: (it) => pressed.push(it.id), setTimer: (fn, ms) => { const x = { fn, at: now + ms }; timers.push(x); return x; }, clearTimer: (x) => { timers = timers.filter((y) => y !== x); } });
  const pass = (ms) => {
    const end = now + ms;
    for (;;) {
      const due = timers.filter((x) => x.at <= end).sort((a, b) => a.at - b.at)[0];
      if (!due) break;
      now = due.at;
      timers = timers.filter((x) => x !== due);
      due.fn();
    }
    now = end;
  };
  const show = (on, turn, video = 'on') => t.update({ video, items: [source({ on, turn })] });
  return { t, pressed, pass, show };
}

test('each time it comes on air: the first time as it stands, then the next one, ready before the scene is back', async () => {
  const { pressed, pass, show } = await turns();
  show(false, 'scene'); show(true, 'scene'); pass(60000);
  assert.equal(pressed.length, 0);
  show(false, 'scene');
  assert.equal(pressed.length, 0, 'not while the scene may be fading out');
  pass(1000);
  assert.equal(pressed.length, 1);
  show(true, 'scene'); pass(5000); show(false, 'scene'); pass(100); show(true, 'scene');
  assert.equal(pressed.length, 2, 'back within the second: turned as it comes');
  pass(5000);
  assert.equal(pressed.length, 2);
  show(true, 'scene', 'placeholder'); pass(5000); show(true, 'scene');
  assert.equal(pressed.length, 2, 'Back soon is not a scene that came round');
});

test('every so many seconds: only on air, and counted again from a press by hand', async () => {
  const { t, pressed, pass, show } = await turns();
  show(false, 10); pass(60000);
  assert.equal(pressed.length, 0);
  show(true, 10); pass(9000); show(true, 10); pass(1000);
  assert.equal(pressed.length, 1);
  pass(20000);
  assert.equal(pressed.length, 3);
  pass(9000); t.touched('w'); pass(9000);
  assert.equal(pressed.length, 3);
  pass(1000);
  assert.equal(pressed.length, 4);
  show(true, 10, 'placeholder'); pass(60000);
  assert.equal(pressed.length, 4);
  show(true, 30); pass(29000);
  assert.equal(pressed.length, 4);
  show(true, undefined); pass(60000);
  assert.equal(pressed.length, 4);
});

test('the strip says which address of how many, with its name, and Next works past one that does not answer', async () => {
  const { FlipStrip, flipOffer } = await parts();
  const list = { at: 2, count: 12, name: 'Winter shawls', others: true, addresses: [] };
  const draw = (state) => renderToStaticMarkup(React.createElement(FlipStrip, { stack: { items: [source()] }, web: { stateOf: () => state, listOf: () => list, next() {}, flip() {}, sound() {} } }));
  const html = draw({ status: 'ready', reported: false });
  assert.match(html, /3 of 12/);
  assert.match(html, /Winter shawls/);
  assert.equal(flipOffer({ status: 'unavailable' }, list).canNext, true);
  assert.equal(flipOffer({ status: 'ready', reported: true, index: 2, count: 3 }, list).canNext, true);
  assert.equal(flipOffer({ status: 'ready', reported: true, index: 2, count: 3 }, { ...list, others: false }).canNext, false);
  assert.equal(flipOffer({ status: 'ready', reported: false }, { ...list, count: 1 }).list, undefined);
});

test('Left and Right turn the page only when nothing else has the keyboard', async () => {
  const { turnKey } = await parts();
  const inStrip = { tagName: 'BUTTON' };
  const strip = { contains: (el) => el === inStrip };
  const key = (k, target, more, list = true) => turnKey({ key: k, target, ...more }, strip, list);
  assert.equal(key('ArrowRight', { tagName: 'BODY' }), 'next');
  assert.equal(key('ArrowLeft', inStrip), 'previous');
  assert.equal(key('ArrowRight', { tagName: 'BUTTON' }), null);
  assert.equal(key('ArrowRight', { tagName: 'BODY' }, { ctrlKey: true }), null);
  assert.equal(key('ArrowRight', { tagName: 'BODY' }, { defaultPrevented: true }), null);
  assert.equal(key('PageDown', { tagName: 'BUTTON' }), 'next');
  assert.equal(key('PageDown', { tagName: 'TEXTAREA' }), null);
  // One address: the keys it had in 2.30.0, Page Up and Page Down and no others.
  assert.equal(key('PageDown', { tagName: 'BODY' }, {}, false), 'next');
  assert.equal(key('PageUp', { tagName: 'BUTTON' }, { defaultPrevented: true }, false), 'previous');
  assert.equal(key('ArrowRight', { tagName: 'BODY' }, {}, false), null);
  assert.equal(key('ArrowLeft', inStrip, {}, false), null);
});

test('Properties lists the addresses, marks the silent one, and holds the choice of turning', async () => {
  const { WebListProps } = await parts();
  const item = source({ refs: [A, B], turn: 45 });
  const listOf = () => ({ at: 0, count: 2, name: 'x', others: false, addresses: [{ url: A, name: 'Shawls', silent: false, now: true }, { url: B, name: 'shop.example/b', silent: true, now: false }] });
  const html = renderToStaticMarkup(React.createElement(WebListProps, { s: { media: { web: { listOf } } }, item }));
  assert.match(html, /data-now="1" data-silent="0"[^>]*><span[^>]*>Shawls</);
  assert.match(html, /data-silent="1"[^>]*><span[^>]*>shop\.example\/b<small>Not available/);
  assert.match(html, /<option value="45" selected="">Every 45 seconds/);
});
