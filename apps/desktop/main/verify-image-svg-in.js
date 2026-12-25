// An SVG opened and put in as shapes (S91), in a real window: the size dialog
// offers its shapes, and the picture made of them looks like the drawing the
// browser makes of the same file; one with a curve is not offered and stays a
// picture; and a drawing goes into an open picture as shapes in one undo step.
//
// Run alone with RUTBA_VERIFY_ONLY=image-svg-in.

import fs from 'node:fs';
import path from 'node:path';
import { imageDriver } from './verify-image-layers.js';

const NS = 'xmlns="http://www.w3.org/2000/svg"';

// 300 × 200, opened at twice its size: what the reader and the painter have to
// agree on with the browser, one of each.
const DRAWING = `<svg ${NS} width="300" height="200" viewBox="0 0 300 200">
  <title>A drawing</title>
  <rect width="300" height="200" fill="#f4efe4"/>
  <g id="roof" transform="translate(20 20) rotate(8)" fill="#c43c30">
    <polygon points="0,40 40,0 80,40" stroke="#201810" stroke-width="5"/>
    <path d="M100 0h50v50h-50z M112 12h26v26h-26z" fill-rule="evenodd"/>
  </g>
  <rect x="20" y="110" width="80" height="50" rx="12" fill="#2c56c8" stroke="#102040" stroke-width="4" stroke-dasharray="12 7"/>
  <rect x="120" y="110" width="60" height="50" fill="none" stroke="#108040" stroke-width="6"/>
  <polyline points="200,120 230,170 260,115 285,165" fill="#ffd040" stroke="#603080" stroke-width="4" stroke-linecap="round" stroke-linejoin="bevel"/>
  <path d="M200 20 L280 60 Z" stroke="#0a0a0a" stroke-width="3" fill="none"/>
  <g transform="matrix(-1 0 0.3 1 260 70)"><polygon points="0,0 40,0 50,25 0,30" fill="#40a0a0" fill-opacity="0.5"/></g>
  <ellipse cx="150" cy="182" rx="60" ry="10" fill="#805020" opacity="0.7"/>
  <line x1="20" y1="185" x2="70" y2="172" stroke="#d000d0" stroke-width="5" stroke-linecap="square"/>
</svg>`;
const SHAPES = 10;

const CURVE = `<svg ${NS} width="120" height="80"><rect width="120" height="80" fill="#f4efe4"/><path d="M10 70 C 10 10, 110 10, 110 70 Z" fill="#c43c30"/></svg>`;
const SMALL = `<svg ${NS} width="100" height="50"><polygon points="10,10 90,10 90,40 10,40" fill="#ff0000"/><polygon points="30,15 50,15 40,35" fill="#0000ff"/></svg>`;

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the files are made
 */
export async function verifyImageSvgIn(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const root = path.join(dir, 'image-svg-in');
  fs.mkdirSync(root, { recursive: true });
  const put = (name, text) => { const to = path.join(root, name); fs.writeFileSync(to, text); return to; };
  const files = { drawing: put('drawing.svg', DRAWING), curve: put('curve.svg', CURVE), small: put('small.svg', SMALL) };
  const ok = (fn, what, ms = 10000) => until(fn, what, ms).then(() => true).catch(() => false);
  const complaints = [];

  /** Open an SVG and wait for the size dialog; says whether its shapes are offered. */
  const openSvg = async (file) => {
    const win = await open('image', file);
    const d = imageDriver(win, { until, wait });
    const asked = await ok(() => d.js(`Boolean(document.querySelector('[data-role="resize-ok"]'))`), 'the size dialog');
    const tick = await d.js(`(() => { const t = document.querySelector('[data-role="svg-keep"]'); return t ? { on: t.checked, can: !t.disabled } : null; })()`);
    return { win, d, asked, tick };
  };
  const done = async (win) => { complaints.push(...await errorsIn(win)); win.close(); };

  // As shapes, at twice its size.
  {
    const { win, d, asked, tick } = await openSvg(files.drawing);
    await d.setInput('[data-role="resize-width"]', '600');
    await wait(200);
    await d.capture('image-svg-in-1-ask.png');
    await d.press('[data-role="resize-ok"]');
    const opened = await ok(async () => (await d.result()) === '600x400' && (await d.layers()) === SHAPES, 'the shapes in the picture');
    await d.settled('the shapes drawn');
    await d.capture('image-svg-in-2-shapes.png');
    const kinds = await d.rows();
    check('image svg in: a drawing of shapes offers them, and opens as one layer for each at the size chosen',
      asked && tick?.on === true && tick.can === true && opened && kinds.length === SHAPES && kinds.every((id) => /^shape-\d+$/.test(id)), JSON.stringify({ asked, tick, opened, kinds, result: await d.result(), layers: await d.layers() }));

    await d.tab('Export');
    await d.press('[data-format="png"]');
    const to = path.join(root, 'shapes.png');
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: to });
    await d.press('[data-role="export-now"]');
    await ok(() => fs.existsSync(to) && fs.statSync(to).size > 100, 'the PNG written');
    await wait(200);
    const png = fs.existsSync(to) ? fs.readFileSync(to).toString('base64') : '';
    const like = await d.js(`(async () => {
      const draw = async (data, type) => {
        const url = URL.createObjectURL(new Blob([Uint8Array.from(atob(data), (c) => c.charCodeAt(0))], { type }));
        const img = new Image();
        await new Promise((yes, no) => { img.onload = yes; img.onerror = () => no(new Error('not drawn: ' + type)); img.src = url; });
        const c = document.createElement('canvas'); c.width = 600; c.height = 400;
        const x = c.getContext('2d'); x.drawImage(img, 0, 0, 600, 400);
        return x.getImageData(0, 0, 600, 400).data;
      };
      const p = await draw(${JSON.stringify(png)}, 'image/png');
      const q = await draw(${JSON.stringify(Buffer.from(DRAWING).toString('base64'))}, 'image/svg+xml');
      // How far a pixel lies outside the colours round the same place in the other drawing. The graphics
      // card and the browser smooth an edge differently, by less than a pixel, and that is no difference here.
      const outside = (u, i, v) => {
        const x = (i / 4) % 600, y = Math.floor(i / 2400);
        let worst = 0;
        for (let n = 0; n < 4; n++) {
          let lo = 255, hi = 0;
          for (let b = Math.max(0, y - 1); b <= Math.min(399, y + 1); b++) for (let a = Math.max(0, x - 1); a <= Math.min(599, x + 1); a++) { const c = v[(b * 600 + a) * 4 + n]; lo = Math.min(lo, c); hi = Math.max(hi, c); }
          worst = Math.max(worst, lo - u[i + n], u[i + n] - hi);
        }
        return worst;
      };
      let far = 0, edge = 0, sum = 0; const at = [600, 400, 0, 0];
      for (let i = 0; i < p.length; i += 4) {
        const e = Math.max(...[0, 1, 2, 3].map((n) => Math.abs(p[i + n] - q[i + n]))); sum += e;
        if (e > 40) edge += 1;
        if (e > 40 && Math.max(outside(p, i, q), outside(q, i, p)) > 40) { far += 1; const x = (i / 4) % 600, y = Math.floor(i / 2400); at[0] = Math.min(at[0], x); at[1] = Math.min(at[1], y); at[2] = Math.max(at[2], x); at[3] = Math.max(at[3], y); }
      }
      return { far, edge, at, mean: sum / (p.length / 4) };
    })()`).catch((err) => ({ error: String(err?.message || err) }));
    // At this size round joins alone are 130 pixels, flat ends 160, a filled hole 2,700, and a shape 1.5 pixels out takes the mean to 0.8.
    check('image svg in: the picture made of the shapes looks like the drawing', 12 > like.far && 0.5 > like.mean, JSON.stringify(like));

    // Into the open picture: as shapes, in one undo step; one with a curve is not asked about.
    const insert = async (file) => {
      await d.tab('Insert');
      globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'open', answer: [file] });
      await d.press('[data-insert="picture"]');
    };
    await insert(files.small);
    const offered = await ok(() => d.js(`document.querySelector('[data-role="svg-keep"]')?.checked === true`), 'the shapes offered');
    await d.capture('image-svg-in-3-insert.png');
    await d.press('[data-role="svg-insert"]');
    const inside = await ok(async () => (await d.layers()) === SHAPES + 2, 'the two shapes put in');
    await d.settled('the two shapes drawn');
    const middle = { red: await d.patchAt(0.5 + 0.35 / 6, 0.5), blue: await d.patchAt(0.5 - 0.1 / 6, 0.49) };
    await d.js(`((document.activeElement || document.body).dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true })), 1)`);
    const undone = await ok(async () => (await d.layers()) === SHAPES, 'the two taken back in one step');
    const red = Array.isArray(middle.red) ? middle.red : Object.values(middle.red || {});
    check('image svg in: a drawing put into a picture goes in as shapes in the middle, and one Undo takes them all out',
      offered && inside && red[0] > 200 && 60 > red[2] && undone, JSON.stringify({ offered, inside, middle, undone, layers: await d.layers() }));

    await insert(files.curve);
    const one = await ok(async () => (await d.layers()) === SHAPES + 1, 'the curve put in as a picture');
    const asks = await d.js(`Boolean(document.querySelector('[data-role="svg-insert"]'))`);
    const id = (await d.rows()).find((r) => !/^shape-/.test(r));
    check('image svg in: a drawing with a curve goes in as one picture, with nothing asked', one && !asks && /^image-/.test(id || ''), JSON.stringify({ one, asks, id }));
    await done(win);
  }

  // A curve: nothing offered, a picture as before.
  {
    const { win, d, asked, tick } = await openSvg(files.curve);
    await d.press('[data-role="resize-ok"]');
    const opened = await ok(async () => (await d.result()) === '120x80', 'the curve drawn');
    check('image svg in: a drawing with a curve is not offered as shapes and opens as a picture', asked && tick === null && opened && (await d.layers()) === 0, JSON.stringify({ asked, tick, opened, layers: await d.layers() }));
    await done(win);
  }

  // Shapes offered and not wanted.
  {
    const { win, d, tick } = await openSvg(files.drawing);
    await d.press('[data-role="svg-keep"]');
    await wait(150);
    await d.press('[data-role="resize-ok"]');
    const opened = await ok(async () => (await d.result()) === '300x200', 'the drawing as a picture');
    check('image svg in: with the tick taken off, the drawing opens as a picture', tick?.on === true && opened && (await d.layers()) === 0, JSON.stringify({ tick, opened, layers: await d.layers() }));
    await done(win);
  }

  check('image svg in: no errors in the windows', complaints.length === 0, complaints.slice(0, 3).join(' | '));
}
