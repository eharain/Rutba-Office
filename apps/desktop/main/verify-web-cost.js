// What a web page source costs the processor (B188): the product scene, a web
// page with a camera and a picture over it, neither live nor recording, with
// the page still, with a strip of it moving and with all of it moving.
//
// The figures are Office's own processor time as a share of all the
// processors, by process, beside how busy the whole computer was and how many
// frames the program drew. They are of the computer they are measured on, so
// nothing is judged but that the program kept its rate and the page moved.
// Asked for by name only, never part of the full run: RUTBA_VERIFY_ONLY=web-cost.
// The window stays hidden, so what showing it on the screen costs is not in the figures.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { app } from 'electron';
import { emptyStack, addItem } from '@rutba/studio/stack';
import { seedSetup, restoreSetup, pictureFirst, PANEL, IN_PANEL } from './verify-studio-seed.js';

const SECONDS = Number(process.env.RUTBA_COST_SECONDS) || 8;

/** A show page's shape: a photograph, a name and a price, and a strip along the foot. */
const page = (moving) => `<!doctype html><html><head><style>
body{margin:0;height:100vh;overflow:hidden;font:700 84px "Segoe UI",sans-serif;color:#fff;background:#223}
canvas{position:absolute;inset:0;width:100%;height:100%}
h1{position:absolute;left:5%;top:10%;margin:0;font-size:120px}p{position:absolute;left:5%;top:30%;margin:0}
.foot{position:absolute;left:0;right:0;bottom:0;height:90px;background:#b03;font-size:48px;line-height:90px;white-space:nowrap;overflow:hidden}
@keyframes along{to{transform:translateX(-50%)}}@keyframes near{to{transform:scale(1.15)}}
${moving === 'strip' ? '.foot span{display:inline-block;animation:along 20s linear infinite}' : ''}
${moving === 'all' ? 'canvas{animation:near 10s linear infinite alternate}' : ''}
</style></head><body><canvas width="960" height="540"></canvas><h1>Blue lawn kurta</h1><p>Rs 2,450</p>
<div class="foot"><span>${'Free delivery this week. Order on the site or by message. '.repeat(8)}</span></div>
<script>const c=document.querySelector('canvas'),x=c.getContext('2d'),d=x.createImageData(960,540);let s=7;
for(let i=0;i<d.data.length;i+=4){s=(s*16807)%2147483647;const n=s%24;d.data[i]=40+n+(i/4%960)/8;d.data[i+1]=70+n;d.data[i+2]=120+n;d.data[i+3]=255}x.putImageData(d,0,0)</script></body></html>`;

const picture = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="160"><rect width="400" height="160" fill="#fff"/><text x="30" y="105" font-size="72">Rutba</text></svg>`;

/** Processor time by kind of process, and the whole computer's. */
function times() {
  const by = new Map();
  for (const m of app.getAppMetrics()) by.set(m.pid, { kind: m.type === 'Tab' ? 'window' : m.type === 'Browser' ? 'main' : m.type === 'GPU' ? 'gpu' : 'other', s: m.cpu?.cumulativeCPUUsage || 0 });
  const cpus = os.cpus().reduce((t, c) => ({ idle: t.idle + c.times.idle, all: t.all + Object.values(c.times).reduce((a, b) => a + b, 0) }), { idle: 0, all: 0 });
  return { by, cpus, at: performance.now() };
}

function spent(a, b) {
  const cores = os.cpus().length;
  const s = (b.at - a.at) / 1000;
  const share = {};
  let office = 0;
  for (const [pid, m] of b.by) {
    const used = Math.max(0, m.s - (a.by.get(pid)?.s ?? 0)) / s / cores * 100;
    share[m.kind] = (share[m.kind] || 0) + used;
    office += used;
  }
  for (const k of Object.keys(share)) share[k] = Math.round(share[k] * 10) / 10;
  return { office: Math.round(office * 10) / 10, ...share, computer: Math.round((1 - (b.cpus.idle - a.cpus.idle) / (b.cpus.all - a.cpus.all)) * 100) };
}

/** @param {object} h the harness: open, check, until, wait */
export async function verifyWebCost({ open, check, until, wait }, { dir }) {
  const logo = path.join(dir, 'logo.svg');
  fs.writeFileSync(logo, picture);
  let js = null;
  let kept = null;
  const server = http.createServer((req, res) => {
    const u = new URL(req.url, 'http://127.0.0.1');
    res.writeHead(200, { 'content-type': 'text/html' });
    res.end(page(u.searchParams.get('moving')));
  });
  try {
    await new Promise((r) => server.listen(0, '127.0.0.1', r));
    const base = `http://127.0.0.1:${server.address().port}/`;
    const win = await open('broadcast');
    // A window that cannot keep up answers late or not at all: said, not waited for.
    js = (code) => Promise.race([win.webContents.executeJavaScript(code), wait(30000).then(() => { throw new Error('the window did not answer in 30 s'); })]);
    const studio = { size: 720, fps: 30, countdown: 0, liveCopy: false, minimise: false, shot: 'program', shotTimer: 0 };
    const scene = (moving) => {
      let stack = { ...emptyStack(), scene: 'own' };
      if (moving !== null) stack = addItem(stack, { kind: 'web', ref: `${base}?moving=${moving}`, name: 'Product', on: true, live: true }).stack;
      stack = addItem(stack, { kind: 'camera', ref: '', name: '', on: true, live: true, shape: 'circle', box: { x: 0.7, y: 0.6, w: 0.2, h: 0.35 } }).stack;
      return addItem(stack, { kind: 'picture', path: logo, name: 'Logo', on: true, box: { x: 0.8, y: 0.03, w: 0.16, h: 0.1 } }).stack;
    };
    const cases = [['no page', null, false], ['page still', 'no', false], ['strip moving', 'strip', false], ['strip moving, tall too', 'strip', true], ['all moving', 'all', false]];
    const out = {};
    for (const [name, moving, tall] of cases) {
      const was = await seedSetup(js, { app: 'broadcast', stack: scene(moving), studio });
      kept ||= was;
      await win.webContents.reload();
      await pictureFirst(js, until);
      await until(() => js(`document.querySelector('.st-air-canvas')?.dataset.layers.includes('camera')`), 'the program', 15000);
      if (moving !== null) await until(() => js(`document.querySelector('.st-air-canvas').dataset.layers.includes('web')`), 'the page', 15000);
      if (tall) {
        await js(PANEL('setup'));
        await until(() => js(IN_PANEL('setup')), 'Set up', 5000);
        await js(`document.querySelector('.st-frame-shape [data-value="tall"]').click(), 1`);
      }
      await js(`window.__cost = { n: 0, mb: 0 }, window.rutbaOffice.on('web:frame', (f) => { window.__cost.n += 1; window.__cost.mb += f.bytes.byteLength / 1e6; }), window.rutbaOffice.onTexture(() => { window.__cost.n += 1; }), 1`);
      await wait(3000);
      // With the window's own time beside each count: a window that is behind answers late.
      const seen = () => js(`({ ...window.__cost, frames: Number((document.querySelector('.st-air-canvas') || document.querySelector('canvas[data-frames]')).dataset.frames), at: performance.now() })`);
      const w0 = await seen();
      const a = times();
      await wait(SECONDS * 1000);
      const b = times();
      const w1 = await seen();
      const s = (w1.at - w0.at) / 1000;
      out[name] = { ...spent(a, b), fps: Math.round((w1.frames - w0.frames) / s), pageFps: Math.round((w1.n - w0.n) / s), pageMbS: Math.round((w1.mb - w0.mb) / s), late: Math.round((s - (b.at - a.at) / 1000) * 10) / 10 };
      console.log(`COST ${name}: ${JSON.stringify(out[name])}`);
    }
    check('web cost: the program kept its rate in every case, and a page that moves was seen to (the figures are for reading)', Object.entries(out).every(([name, x]) => x.fps >= 20 && (!/moving/.test(name) || x.pageFps > 0)), JSON.stringify(out));
  } catch (err) {
    check('web cost: the measurement ran to the end', false, err?.message || String(err));
  } finally {
    if (js && kept) await restoreSetup(js, kept).catch(() => {});
    server.closeAllConnections?.();
    server.close();
  }
}
