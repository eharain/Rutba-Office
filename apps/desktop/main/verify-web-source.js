// Live Broadcast → Add → Web page (plan A10; owner, 5 Nov: "user able to flip next
// and previous product from web CMS group as the display live").
//
// A server on this computer plays the store: one page speaks the show-page
// contract (consumer's show-deck.ts) in three colours, one reports nothing and
// flips on the arrow keys, one answers 503 and then recovers, and one tells the
// server what it could reach. The colour is read back from the program's own
// canvas, so a flip is seen to arrive where the viewers would see it. Nothing
// leaves this computer's loopback.
// Run alone with RUTBA_VERIFY_ONLY=web-source; with RUTBA_WEB_PIXELS=1 as well,
// every page is sent as pixels, as on a computer with no graphics card in use.

import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { app } from 'electron';
import { emptyStack, addItem } from '@rutba/studio/stack';
import { seedSetup, restoreSetup, pictureFirst, PANEL, IN_PANEL } from './verify-studio-seed.js';
import { labelKeyed, drawnAs } from './verify-keys.js';

const COLOURS = [[200, 30, 30], [30, 180, 60], [30, 60, 200]];
const css = (c) => `rgb(${c.join(',')})`;

const deckPage = `<!doctype html><html><body style="margin:0;height:100vh;font:64px sans-serif;color:#fff">
<div id="t"></div><script>
const items = ['Blue lawn kurta', 'Red scarf', 'Green shawl'];
// The pictures of each item, for the page that takes the picture messages; the older page says nothing of them.
const pictures = location.search.includes('pictures') ? [3, 1, 2] : null;
let p = 0;
const colours = ${JSON.stringify(COLOURS.map(css))};
let i = 0;
const send = () => {
  document.getElementById('t').textContent = items[i];
  document.body.style.background = colours[(i + p) % 3];
  window.rutbaShow?.state({ rutbaShow: 'state', index: i, count: items.length, title: items[i], ...(pictures ? { picture: p, pictures: pictures[i] } : {}) });
};
window.addEventListener('message', (e) => {
  const c = e.data?.rutbaShow;
  if (pictures && /Picture$/.test(c)) { p = (p + (c === 'nextPicture' ? 1 : pictures[i] - 1)) % pictures[i]; send(); return; }
  if (c !== 'report') p = 0;
  if (c === 'next') i = Math.min(items.length - 1, i + 1);
  else if (c === 'previous') i = Math.max(0, i - 1);
  else if (c === 'first') i = 0;
  else if (c === 'last') i = items.length - 1;
  else if (c === 'go') i = e.data.index;
  else if (c !== 'report') return;
  send();
});
send();
</script></body></html>`;

const plainPage = `<!doctype html><html><body style="margin:0;height:100vh"><script>
const colours = ${JSON.stringify(COLOURS.map(css))};
let i = 0;
document.body.style.background = colours[0];
window.addEventListener('keydown', (e) => {
  if (e.key === 'ArrowRight') i = Math.min(2, i + 1);
  if (e.key === 'ArrowLeft') i = Math.max(0, i - 1);
  document.body.style.background = colours[i];
});
</script></body></html>`;

// A page that draws a mark in each corner, for how much of it is painted.
const cornersPage = `<!doctype html><html><head><style>body{margin:0;height:100vh;background:${css(COLOURS[2])}}i{position:fixed;width:40px;height:40px;background:${css(COLOURS[0])}}</style></head><body>
<i style="left:0;top:0"></i><i style="right:0;top:0"></i><i style="left:0;bottom:0"></i><i style="right:0;bottom:0"></i></body></html>`;

const lockedPage = `<!doctype html><html><body style="margin:0;background:#333"><script>
(async () => {
  let mic = 'allowed';
  try { await navigator.mediaDevices.getUserMedia({ audio: true }); } catch (e) { mic = 'refused'; }
  let opened = 'opened';
  try { opened = window.open('about:blank') ? 'opened' : 'refused'; } catch { opened = 'refused'; }
  const report = {
    require: typeof require, process: typeof process, office: typeof window.rutbaOffice,
    bridge: Object.keys(window.rutbaShow || {}).join(','), mic, opened,
  };
  fetch('/report?' + encodeURIComponent(JSON.stringify(report)));
})();
</script></body></html>`;

function startStore() {
  const store = { flaky: 503, report: null, server: null, port: 0, asked: [] };
  store.server = http.createServer((req, res) => {
    const u = new URL(req.url, 'http://127.0.0.1');
    store.asked.push(u.pathname);
    const page = (code, body) => { res.writeHead(code, { 'content-type': 'text/html' }); res.end(body); };
    if (u.pathname === '/show/products/deck') page(200, deckPage);
    else if (u.pathname === '/plain') page(200, plainPage);
    else if (u.pathname === '/corners') page(200, u.search === '?clear' ? cornersPage.replace(css(COLOURS[2]), 'transparent') : cornersPage);
    else if (u.pathname === '/locked') page(200, lockedPage);
    else if (u.pathname === '/flaky') page(store.flaky, store.flaky === 200 ? deckPage : '<h1>The store is down</h1>');
    else if (u.pathname === '/missing') page(404, '<h1>No such group</h1>');
    else if (u.pathname === '/report') { store.report = JSON.parse(decodeURIComponent(u.search.slice(1))); page(200, 'ok'); }
    else page(404, '');
  });
  return new Promise((resolve) => store.server.listen(0, '127.0.0.1', () => { store.port = store.server.address().port; resolve(store); }));
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 */
export async function verifyWebSource({ open, check, until, wait, errorsIn }) {
  const ok = (p) => p.then(() => true).catch(() => false);
  let store = null;
  let js = null;
  let kept = null;
  try {
    store = await startStore();
    const base = `http://127.0.0.1:${store.port}`;
    const win = await open('broadcast');
    js = (code) => win.webContents.executeJavaScript(code);
    const studio = { size: 720, fps: 30, countdown: 0, liveCopy: false, minimise: false, shot: 'program', shotTimer: 0 };
    kept = await seedSetup(js, { app: 'broadcast', stack: emptyStack(), studio });
    await win.webContents.reload();
    await pictureFirst(js, until);
    await until(() => js(`Boolean(document.querySelector('.st-canvas')) && Boolean(document.querySelector('.st-livebar'))`), 'the Live Broadcast window', 10000);
    await js(`window.__rutbaLocalPages = true, 1`);
    const toPanel = async (p, shows) => { await js(PANEL(p)); await until(() => js(IN_PANEL(shows)), `the ${shows} panel`, 5000); };

    const click = (sel) => js(`(() => { const n = document.querySelector(${JSON.stringify(sel)}); if (!n) return 'no ' + ${JSON.stringify(sel)}; n.click(); return 1; })()`);
    const setUrl = (value) => js(`(() => { const n = document.querySelector('.st-web-dialog textarea'); Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(n, ${JSON.stringify(value)}); n.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`);
    const openAsk = async () => {
      await toPanel('setup', 'setup');
      await click('.st-add');
      // 5 s was not enough beside another lane (gate 8, 11 Nov); alone it opens at once.
      await until(() => js(`Boolean(document.querySelector('.rw-menu'))`), 'the Add menu', 12000);
      await js(`[...document.querySelectorAll('.rw-menu button')].find((b) => /Web page/.test(b.textContent))?.click(), 1`);
      await until(() => js(`Boolean(document.querySelector('.st-web-dialog textarea'))`), 'the address box', 5000);
    };
    const addPage = async (url) => {
      await openAsk();
      await setUrl(url);
      await wait(150);
      await click('.st-web-add');
      await until(() => js(`!document.querySelector('.st-web-dialog')`), 'the box closed', 5000);
      await toPanel('main', 'live');
    };
    // What the program's canvas shows at a point, as an index into the colours, or -1.
    const shownColour = () => js(`(() => {
      const c = document.querySelector('.st-air-canvas');
      const d = c.getContext('2d').getImageData(c.width - 20, c.height - 20, 1, 1).data;
      const near = ${JSON.stringify(COLOURS)}.findIndex((k) => Math.abs(k[0] - d[0]) + Math.abs(k[1] - d[1]) + Math.abs(k[2] - d[2]) < 40);
      return near;
    })()`);
    const strip = () => js(`(() => { const s = document.querySelector('.st-flip'); if (!s) return null; return { status: s.dataset.status, reported: s.dataset.reported, text: s.querySelector('.st-flip-now')?.textContent || '', prev: s.querySelector('.st-flip-prev')?.disabled, next: s.querySelector('.st-flip-next')?.disabled }; })()`);
    const pages = () => js(`window.rutbaOffice.capture.webPages()`);

    const capture = async (name) => {
      if (!process.env.RUTBA_VERIFY_CAPTURE) return;
      await wait(900);
      win.webContents.invalidate();
      await wait(700);
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, name), (await win.webContents.capturePage()).toPNG());
    };

    // https only.
    await openAsk();
    await setUrl('http://shop.example/show/products/x');
    await wait(150);
    const refused = await js(`document.querySelector('.st-web-add')?.disabled`);
    await setUrl('https://shop.example/show/products/x');
    await wait(150);
    const taken = await js(`!document.querySelector('.st-web-add')?.disabled`);
    await capture('web-add-page.png');
    const direct = await js(`window.rutbaOffice.capture.webOpen({ id: 'nope', url: 'http://shop.example/' }).then(() => 'opened', (e) => e.message)`);
    check('web source: the address box takes only an https address, and the main process refuses anything else whatever the window asks', refused === true && taken && /https/.test(direct), JSON.stringify({ refused, taken, direct }));
    await js(`((list) => list.find((b) => ${labelKeyed("Cancel")}(b)) || list.find((b) => b.textContent.trim() === 'Cancel'))([...document.querySelectorAll('.st-web-dialog button')])?.click(), 1`);
    await until(() => js(`!document.querySelector('.st-web-dialog')`), 'the box closed', 5000).catch(() => {});

    // A page that speaks the contract: added by address, its state read back, flipped from the strip.
    await addPage(`${base}/show/products/deck`);
    const reported = await ok(until(async () => (await strip())?.reported === '1', 'the page\'s report', 20000));
    await until(async () => (await shownColour()) === 0, 'the first colour on the program', 15000).catch(() => {});
    const first = await strip();
    const c0 = await shownColour();
    const layers = await js(`document.querySelector('.st-air-canvas').dataset.layers`);
    const page0 = (await pages())[0];
    check('web source: a page added by its address is drawn on the program; the strip reads what it reports (1 of 3, Blue lawn kurta) and Previous is grey at the first item; it is laid out at 1920 x 1080',
      reported && c0 === 0 && layers === 'web' && /1 of 3/.test(first.text) && /Blue lawn kurta/.test(first.text) && first.prev === true && first.next === false && page0?.width === 1920 && page0?.height === 1080,
      JSON.stringify({ reported, c0, layers, first, page0 }));

    await click('.st-flip-next');
    await capture('web-strip.png');
    const flipped = await ok(until(async () => /2 of 3/.test((await strip()).text) && (await shownColour()) === 1, 'the flip on the program', 8000));
    const second = await strip();
    await js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageDown', bubbles: true })), 1`);
    const keyed = await ok(until(async () => /3 of 3/.test((await strip()).text) && (await shownColour()) === 2, 'Page Down on the program', 8000));
    const last = await strip();
    await js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageUp', bubbles: true })), 1`);
    const keyedBack = await ok(until(async () => /2 of 3/.test((await strip()).text) && (await shownColour()) === 1, 'Page Up on the program', 8000));
    check('web source: Next on the strip flips the page and the new picture reaches the program; Page Down and Page Up do the same, so a clicker works; Next is grey at the last item',
      flipped && /Red scarf/.test(second.text) && keyed && /Green shawl/.test(last.text) && last.next === true && keyedBack,
      JSON.stringify({ flipped, second, keyed, last, keyedBack }));

    const clearStack = async () => {
      await seedSetup(js, { app: 'broadcast', stack: emptyStack(), studio });
      await win.webContents.reload();
      await pictureFirst(js, until);
    await until(() => js(`Boolean(document.querySelector('.st-canvas')) && Boolean(document.querySelector('.st-livebar'))`), 'the Live Broadcast window', 10000);
      await js(`window.__rutbaLocalPages = true, 1`);
      await until(async () => (await pages()).length === 0, 'the page closed', 8000).catch(() => {});
    };

    // The older page says nothing of pictures: no buttons for them, and it is not asked.
    const isAt = (text, n, count) => Boolean(text?.includes(drawnAs('Picture {n} of {count}', { n, count })));
    const pics = () => js(`(() => { const s = document.querySelector('.st-flip-pics'); return s && { text: s.textContent, prev: s.querySelector('.st-flip-pic-prev').disabled, next: s.querySelector('.st-flip-pic-next').disabled }; })()`);
    const older = { pics: await pics(), sent: await js(`window.rutbaOffice.capture.webFlip({ id: ${JSON.stringify((await pages())[0]?.id)}, verb: 'nextPicture' }).then((r) => r.sent)`) };
    await clearStack();
    const closedOnReload = (await pages()).length === 0;

    // A page that says how many pictures its item has: they are stepped without leaving the item.
    await addPage(`${base}/show/products/deck?pictures`);
    await ok(until(async () => isAt((await pics())?.text, 1, 3) && (await shownColour()) === 0, 'the first picture', 15000));
    const onePicture = await pics();
    await click('.st-flip-pic-next');
    const stepped = await ok(until(async () => isAt((await pics()).text, 2, 3) && (await shownColour()) === 1, 'the second picture on the program', 8000));
    const sameItem = /1 of 3Blue lawn kurta/.test((await strip()).text);
    await capture('web-strip-pictures.png');
    await click('.st-flip-pic-prev');
    await until(async () => isAt((await pics()).text, 1, 3) && (await shownColour()) === 0, 'the first picture again', 8000).catch(() => {});
    await click('.st-flip-pic-prev');
    const round = await ok(until(async () => isAt((await pics()).text, 3, 3) && (await shownColour()) === 2, 'the last picture on the program', 8000));
    await click('.st-flip-next');
    const alone = await ok(until(async () => { const x = await pics(); return isAt(x.text, 1, 1) && x.prev && x.next; }, 'the next item, with one picture', 8000));
    check('web source: a page that says how many pictures its item has is stepped through them from the strip, on the program and without leaving the item; an older page has no such buttons and is not asked',
      older.pics === null && older.sent === false && onePicture?.next === false && stepped && sameItem && round && alone, JSON.stringify({ older, onePicture, stepped, sameItem, round, alone, last: await pics() }));

    // A page that reports nothing: arrow keys, and only Previous and Next.
    await clearStack();
    await addPage(`${base}/plain`);
    await until(async () => (await shownColour()) === 0, 'the plain page', 15000).catch(() => {});
    await wait(500);
    const plain = await strip();
    await click('.st-flip-next');
    const arrowed = await ok(until(async () => (await shownColour()) === 1, 'the arrow key on the program', 8000));
    check('web source: a page that reports nothing has only Previous and Next, is sent the arrow keys, and the flip reaches the program; a closed window lets its page go',
      plain?.reported === '0' && plain.text === '' && plain.next === false && arrowed && closedOnReload,
      JSON.stringify({ plain, arrowed, closedOnReload }));

    // A page that does not answer: Not available, its error page never drawn, and tried again.
    await clearStack();
    await addPage(`${base}/flaky`);
    const down = await ok(until(async () => (await strip())?.status === 'unavailable', 'Not available', 15000));
    await wait(600);
    const downText = await strip();
    const blank = await shownColour();
    const layersDown = await js(`document.querySelector('.st-air-canvas').dataset.layers`);
    store.flaky = 200;
    const up = await ok(until(async () => (await strip())?.reported === '1', 'the store back', 12000));
    const c1 = await ok(until(async () => (await shownColour()) === 0, 'the page drawn', 8000));
    check('web source: a page answering 503 shows Not available, its error page is never on the program, and it is tried again until it answers',
      down && /Not available/.test(downText.text) && blank === -1 && layersDown === '' && up && c1,
      JSON.stringify({ down, downText, blank, layersDown, up, c1 }));

    await clearStack();
    await addPage(`${base}/missing`);
    const gone = await ok(until(async () => (await strip())?.status === 'unavailable', '404 Not available', 15000));
    check('web source: an address the store does not know (404) shows Not available', gone, JSON.stringify(await strip()));

    // Several addresses in one source, shown one at a time (S86): a page of three items, one that does not answer and a
    // plain one; and the next by itself when the source comes back on air (S84).
    await clearStack();
    await addPage([`${base}/show/products/deck`, `${base}/missing`, `${base}/plain?list`].join('\n'));
    const place = () => js(`document.querySelector('.st-flip-at')?.textContent || ''`);
    const isPlace = (text, n) => Boolean(text?.includes(drawnAs('{n} of {count}', { n, count: 3 })));
    const oneSource = await js(`document.querySelectorAll('.st-flip').length`) === 1 && (await js(`document.querySelectorAll('.st-src').length`)) <= 1;
    const listFirst = await ok(until(async () => isPlace(await place(), 1) && (await strip())?.reported === '1' && (await shownColour()) === 0, 'the first address', 20000));
    const tried = await ok(until(() => store.asked.includes('/missing') && store.asked.filter((p) => p === '/plain').length > 1, 'the other addresses tried before they are reached', 15000));
    const seen = new Set();
    const watchColour = async (ms) => { for (const end = Date.now() + ms; Date.now() < end; await wait(60)) seen.add(await shownColour()); };
    for (const c of [1, 2]) { await click('.st-flip-next'); await until(async () => (await shownColour()) === c, `item ${c + 1} of the first address`, 8000).catch(() => {}); }
    const inside = isPlace(await place(), 1) && (await shownColour()) === 2;
    await click('.st-flip-next');
    await watchColour(1500);
    const past = await ok(until(async () => isPlace(await place(), 3) && (await shownColour()) === 0, 'the third address, past the one that does not answer', 12000));
    await capture('web-list-strip.png');
    await js(`window.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageUp', bubbles: true })), 1`);
    const backAgain = await ok(until(async () => isPlace(await place(), 1) && (await shownColour()) === 2, 'Page Up to the last item of the first address', 12000));
    check('web source: several addresses make one source, shown one at a time: Next goes through the items of a page, then to the next address, past one that does not answer without a moment of nothing on the program, and Page Up goes back',
      oneSource && listFirst && tried && inside && past && !seen.has(-1) && backAgain,
      JSON.stringify({ oneSource, listFirst, tried, inside, past, seen: [...seen], backAgain, place: await place(), strip: await strip(), asked: store.asked.slice(-8) }));

    // Its list in Properties, and the next by itself.
    await toPanel('setup', 'setup');
    await click('.st-src .st-src-name, .st-src');
    const listed = await ok(until(async () => (await js(`document.querySelectorAll('.st-web-row').length`)) === 3, 'the list in Properties', 6000));
    const marked = await js(`[...document.querySelectorAll('.st-web-row')].map((r) => r.dataset.silent).join()`);
    await js(`(() => { const n = document.querySelector('.st-web-turn'); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(n, 'scene'); n.dispatchEvent(new Event('change', { bubbles: true })); return 1; })()`);
    await capture('web-list-properties.png');
    const wide = await js(`(() => { const b = document.querySelector('.st-props .st-col-body'); return { has: b.clientWidth, needs: b.scrollWidth }; })()`);
    check('web source: everything in Properties is in view for a page with a long address, with nothing to slide sideways to', wide.has > 0 && wide.needs <= wide.has, JSON.stringify(wide));
    await wait(300);
    const scenesAt = () => js(`Math.round(document.querySelector('.st-scenes-area').getBoundingClientRect().top)`);
    await toPanel('main', 'live');
    await until(() => js(`Boolean(document.querySelector('.st-flip'))`), 'the strip', 5000).catch(() => {});
    await wait(300);
    const withPage = await scenesAt();
    await toPanel('setup', 'setup');
    await click('.st-src .st-eye');
    await toPanel('main', 'live');
    await wait(1600);
    const without = { strip: await js(`Boolean(document.querySelector('.st-flip'))`), at: await scenesAt() };
    await toPanel('setup', 'setup');
    await click('.st-src .st-eye');
    // The strip that says where the list stands is on the Live panel.
    await toPanel('main', 'live');
    await wait(300);
    const again = await scenesAt();
    check('web source: the scenes and the controls stay where they are as a web page goes off the picture and comes back',
      withPage > 0 && !without.strip && without.at === withPage && again === withPage, JSON.stringify({ withPage, without, again }));
    const byItself = await ok(until(async () => (await shownColour()) === 0 && isPlace(await place(), 3), 'the next one as the source came back', 8000));
    check('web source: the list is in Properties with the silent address marked, and a source set to go on each time it comes on air shows the next when it is back',
      listed && marked === '0,1,0' && byItself, JSON.stringify({ listed, marked, byItself, place: await place(), colour: await shownColour() }));
    await clearStack();

    // A page is painted whole at the size it is asked for, whatever the screen is (B187): wide, tall, and larger than a
    // screen of a laptop. It comes shared from the graphics card where this computer has one in use, and as pixels where
    // it has none (B188): both ways are looked at, put together here as the window puts them, and read back at the four
    // corners and where the page lets the picture behind it through.
    const shares = app.getGPUFeatureStatus().gpu_compositing === 'enabled' && !process.env.RUTBA_WEB_PIXELS;
    const whole = await js(`(async () => {
      const out = {};
      for (const way of ['shared', 'pixels']) for (const [name, width, height] of [['wide', 1920, 1080], ['tall', 1080, 1920], ['large', 3840, 2400]]) {
        const id = 'check-' + way + '-' + name;
        const c = document.createElement('canvas');
        c.width = width + 8; c.height = height + 8;
        const cx = c.getContext('2d', { willReadFrequently: true });
        let outside = 0;
        const by = new Set();
        const offs = [window.rutbaOffice.onTexture((picture, f) => {
          if (f.id !== id) return;
          by.add('shared');
          if (picture.displayWidth > width || picture.displayHeight > height) outside += 1;
          cx.globalCompositeOperation = 'copy';
          cx.drawImage(picture, 0, 0);
        }), window.rutbaOffice.on('web:frame', (f) => {
          if (f.id !== id) return;
          by.add('pixels');
          if (f.x + f.w > width || f.y + f.h > height) outside += 1;
          const px = new Uint8ClampedArray(f.bytes);
          for (let i = 0; i < px.length; i += 4) { const b = px[i]; px[i] = px[i + 2]; px[i + 2] = b; }
          cx.putImageData(new ImageData(px, f.w, f.h), f.x, f.y);
          window.rutbaOffice.capture.webDrawn({ id });
        })];
        await window.rutbaOffice.capture.webOpen({ id, url: ${JSON.stringify(`${base}/corners?clear`)}, width, height, pixels: way === 'pixels' });
        const at = (x, y) => cx.getImageData(x, y, 1, 1).data;
        // A graphics card may round a colour by one or two.
        const red = (x, y) => { const d = at(x, y); return Math.abs(d[0] - ${COLOURS[0][0]}) < 4 && Math.abs(d[2] - ${COLOURS[0][2]}) < 4 && d[3] === 255; };
        const corners = () => [red(10, 10), red(width - 10, 10), red(10, height - 10), red(width - 10, height - 10)];
        for (let i = 0; i < 80 && !corners().every(Boolean); i++) await new Promise((r) => setTimeout(r, 100));
        out[way + ' ' + name] = { by: [...by].join(), corners: corners(), middle: at(width / 2, height / 2)[3], outside };
        offs.forEach((off) => off());
        await window.rutbaOffice.capture.webClose({ id });
      }
      return out;
    })()`);
    check('web source: a page is painted whole at the size it is asked for, 1920 x 1080, 1080 x 1920 and 3840 x 2400, however small the screen, see-through where it is, and nothing outside that size is sent; shared from the graphics card where there is one, and as pixels too',
      Object.keys(whole).length === 6 && Object.entries(whole).every(([way, x]) => x.corners.every(Boolean) && x.middle === 0 && x.outside === 0 && x.by === (way.startsWith('shared') && shares ? 'shared' : 'pixels')), JSON.stringify({ shares, ...whole }));

    // In the tall picture a page is as tall as the frame: it fills it, with the camera over its lower part (B186).
    await clearStack();
    const paged = addItem({ ...emptyStack(), scene: 'own' }, { kind: 'web', ref: `${base}/corners`, name: 'Corners', on: true, live: true });
    const both = addItem(paged.stack, { kind: 'camera', ref: '', name: '', on: true, live: true });
    await seedSetup(js, { app: 'broadcast', stack: both.stack, studio });
    await win.webContents.reload();
    await pictureFirst(js, until);
    await until(() => js(`Boolean(document.querySelector('.st-canvas')) && Boolean(document.querySelector('.st-livebar'))`), 'the Live Broadcast window', 10000);
    await toPanel('setup', 'setup');
    await click('.st-frame-shape [data-value="tall"]');
    await until(() => js(`Boolean(document.querySelector('.st-tall-preview'))`), 'the tall frame', 5000);
    const boxes = () => js(`(() => { const f = document.querySelector('.st-tall-frame').getBoundingClientRect(); const o = {}; for (const b of document.querySelectorAll('.st-tall-box')) { const r = b.getBoundingClientRect(); o[b.dataset.id] = [(r.left - f.left) / f.width, (r.top - f.top) / f.height, r.width / f.width, r.height / f.height].map((n) => Math.round(n * 100) / 100); } return o; })()`);
    // The page's colour is 2 and a corner's mark 0, at points of the frame.
    const seenAt = (points) => js(`(() => { const c = document.querySelector('.st-tall-preview'); const x = c.getContext('2d'); return ${JSON.stringify(points)}.map(([fx, fy]) => { const d = x.getImageData(Math.floor(c.width * fx), Math.floor(c.height * fy), 1, 1).data; return ${JSON.stringify(COLOURS)}.findIndex((k) => Math.abs(k[0] - d[0]) + Math.abs(k[1] - d[1]) + Math.abs(k[2] - d[2]) < 40); }).join(' '); })()`);
    const drawnTall = await ok(until(async () => (await seenAt([[0.01, 0.005], [0.99, 0.005], [0.5, 0.35], [0.5, 0.6]])) === '0 0 2 2', 'the page down the tall frame', 12000));
    const at = await boxes();
    await capture('live-setup-tall-page.png');
    await js(`document.querySelector('.st-src[data-id="${both.id}"] .st-eye')?.click(), 1`);
    const foot = await ok(until(async () => (await seenAt([[0.01, 0.995], [0.99, 0.995]])) === '0 0', 'the page\'s foot', 6000));
    check('web source: in the tall picture a page is as tall as the frame and fills it, and the camera lies over its lower part (B186)',
      drawnTall && foot && at[paged.id]?.join() === '0,0,1,1' && at[both.id]?.[1] >= 0.6 && at[both.id][1] + at[both.id][3] >= 0.99,
      JSON.stringify({ drawnTall, foot, at }));

    // What a page can reach.
    await clearStack();
    await addPage(`${base}/locked`);
    const told = await ok(until(() => store.report, 'the page\'s report of what it could reach', 15000));
    const r = store.report || {};
    check('web source: a page has no Node, no Office and only the one bridge; it cannot have the microphone or open a window',
      told && r.require === 'undefined' && r.process === 'undefined' && r.office === 'undefined' && r.bridge === 'state' && r.mic === 'refused' && r.opened === 'refused',
      JSON.stringify(r));

    const complaints = await errorsIn(win);
    check('web source: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('web source: the check ran to the end', false, err?.message || String(err));
  } finally {
    if (js && kept) await restoreSetup(js, kept).catch(() => {});
    store?.server.closeAllConnections?.();
    store?.server.close();
  }
}
