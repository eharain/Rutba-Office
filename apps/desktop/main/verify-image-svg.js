// An Image project saved as an SVG (S91), in a real window: the dialog says
// which layers stay shapes, which go in as a picture and which are left out,
// and the file agrees with it; drawn by the browser, the file looks like the
// PNG of the same project; and one shape can be saved alone. Then three small
// things about how shapes look (B262): no line joins the two outlines of a ring,
// a price tag or a gear, the panel shows a see-through colour as that colour,
// and Export's tip names SVG.
//
// Run alone with RUTBA_VERIFY_ONLY=image-svg.

import fs from 'node:fs';
import path from 'node:path';
import { emptyImage, pictureLayer } from '@rutba/studio/layers';
import { writeRimg } from '@rutba/studio/rimg';
import { boxRings } from '@rutba/studio/freeform';
import { imageDriver } from './verify-image-layers.js';
import { toolsDriver, toolsPicture } from './verify-image-tools.js';
import { labelKeyed } from './verify-keys.js';

const W = 600;
const H = 400;
const SIZE = { width: W, height: H };

function project() {
  const doc = emptyImage(SIZE);
  const own = (rings, more) => ({ type: 'shape', geometry: 'freeform', ...boxRings(rings, SIZE), shadow: false, ...more });
  return {
    ...doc,
    patches: [
      pictureLayer(doc, { url: 'rimg:bitmaps/background.png', ...SIZE, label: 'Photo', id: 'photo' }),
      own([[[40, 40], [200, 60], [160, 180], [60, 150]], [[90, 80], [130, 90], [110, 130]]], { id: 'hole', label: 'Hole & <edge>', rule: 'evenodd', fill: { kind: 'solid', color: '#d02020' } }),
      { id: 'star', type: 'shape', geometry: 'star', points: 5, label: 'Star', fx: 0.6, fy: 0.3, fw: 0.25, fh: 0.4, rot: 25, opacity: 0.6, shadow: false, fill: { kind: 'linear', angle: 30, stops: [[0, '#ffff00'], [1, '#0040ff']] }, stroke: { color: '#103010', width: 0.012 } },
      { id: 'words', type: 'textblock', text: 'WORDS', label: 'Words', fx: 0.5, fy: 0.8, fw: 0.5, sizeFrac: 0.1, color: '#ffffff' },
      { id: 'soft', type: 'shape', geometry: 'ellipse', label: 'Soft', fx: 0.2, fy: 0.75, fw: 0.2, fh: 0.2, shadow: true, fill: { kind: 'solid', color: '#20a040' } },
      { id: 'ring', type: 'shape', geometry: 'ellipse', label: 'Ring', fx: 0.85, fy: 0.75, fw: 0.15, fh: 0.3, skewX: 15, shadow: false, fill: null, stroke: { color: '#ff00ff', width: 0.01, dash: [0.02, 0.01] } },
      { id: 'away', type: 'shape', geometry: 'rect', label: 'Away', fx: 0.5, fy: 0.5, fw: 0.9, fh: 0.9, visible: false },
    ],
  };
}

/** A ring, a price tag and a gear with an outline, and a box whose colours can be seen through. */
function looks() {
  const doc = emptyImage(SIZE);
  const own = (id, geometry, fx, fy, fw, fh, more) => ({ id, type: 'shape', geometry, label: id, fx, fy, fw, fh, shadow: false, fill: { kind: 'solid', color: '#ffe000' }, stroke: { color: '#c000c0', width: 0.01 }, ...more });
  return {
    ...doc,
    patches: [
      own('paper', 'rect', 0.5, 0.5, 1, 1, { fill: { kind: 'solid', color: '#ffffff' }, stroke: null }),
      own('ring', 'ring', 0.2, 0.3, 0.3, 0.45),
      own('tag', 'tag', 0.7, 0.3, 0.4, 0.4),
      own('gear', 'gear', 0.2, 0.77, 0.27, 0.4),
      own('glass', 'rect', 0.7, 0.75, 0.3, 0.3, { fill: { kind: 'solid', color: 'rgba(32, 86, 200, 0.5)' }, stroke: { color: 'rgba(224, 64, 32, 0.4)', width: 0.02 } }),
    ],
  };
}

async function verifyLooks({ open, check, until, wait, errorsIn }, { root }) {
  const file = path.join(root, 'looks.rimg');
  fs.writeFileSync(file, writeRimg(looks(), {}));
  const win = await open('image', file);
  const d = imageDriver(win, { until, wait });
  await until(async () => (await d.result()) === `${W}x${H}` && (await d.js(`Number(document.querySelector('.im-canvas')?.dataset.drawn || 0)`)) > 0, 'the shapes on the canvas', 15000);
  await d.settled('the shapes drawn');
  // Any of the outline's colour where only the fill should be, on the way from the outer outline to the inner one.
  const outlined = (x, y) => d.js(`(() => { const c = document.querySelector('.im-canvas'); const k = c.width / ${W}; const p = c.getContext('2d', { willReadFrequently: true }).getImageData(Math.round((${x} - 4) * k), Math.round((${y} - 4) * k), Math.round(8 * k), Math.round(8 * k)).data; let n = 0; for (let i = 0; i < p.length; i += 4) if (p[i + 1] < 120 && p[i + 2] > 60) n += 1; return { n, middle: [...p.slice(p.length / 2, p.length / 2 + 3)] }; })()`);
  const yellow = ({ n, middle }) => n === 0 && middle[0] > 200 && middle[1] > 180 && middle[2] < 60;
  // The ring's line ran level from its right edge; the tag's from its top left corner to the eyelet; the gear's from its first tooth to the bore.
  const at = { ring: await outlined(120 + 90 * 0.8, 120), tag: await outlined(420 - 72.6, 120 - 40), gear: await outlined(120 + 5, 308 - 40) };
  await d.capture('image-shapes-outlined.png');
  check('image shapes: an outlined ring, price tag and gear have no line between their two outlines', yellow(at.ring) && yellow(at.tag) && yellow(at.gear), JSON.stringify(at));

  await d.pickRow('glass');
  await until(() => d.js(`Boolean(document.querySelector('[data-role="shape-outline-colour"]'))`), 'the shape in the panel', 5000).catch(() => {});
  const shown = await d.js(`({ outline: document.querySelector('[data-role="shape-outline-colour"]')?.value, fill: document.querySelector('[data-prop="colour"] input[type="color"]')?.value, chip: getComputedStyle(document.querySelector('.im-layer[data-layer="glass"] .im-layer-block')).backgroundColor })`);
  await d.capture('image-see-through-colours.png');
  check('image layers: a see-through colour is shown as that colour, not as black', shown.outline === '#e04020' && shown.fill === '#2056c8' && shown.chip === 'rgb(32, 86, 200)', JSON.stringify(shown));

  await d.tab('Home');
  await wait(300);
  const tip = await d.js(`(((list) => list.find((b) => ${labelKeyed('Export')}(b)) || list.find((b) => b.textContent.trim() === 'Export'))([...document.querySelectorAll('.rw-ribbon .rw-btn')]))?.dataset.tip || ''`);
  check('image: the tip on Export names SVG with the other kinds', /PNG|export-png-jpeg/.test(tip) && /SVG|svg-keeps-shapes/.test(tip), JSON.stringify(tip));
  const errs = await errorsIn(win);
  check('image shapes: no errors in the window', errs.length === 0, errs.slice(0, 3).join(' | '));
  win.close();
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the files are made
 */
export async function verifyImageSvg(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const root = path.join(dir, 'image-svg');
  fs.mkdirSync(root, { recursive: true });
  const file = path.join(root, 'shapes.rimg');
  fs.writeFileSync(file, writeRimg(project(), { 'bitmaps/background.png': new Uint8Array(toolsPicture().toPNG()) }));
  const win = await open('image', file);
  const d = imageDriver(win, { until, wait });
  const k = toolsDriver(d, { until, wait });
  const { js, capture, tab, press } = d;
  const ok = (fn, what, ms = 8000) => until(fn, what, ms).then(() => true).catch(() => false);
  await until(async () => (await d.result()) === `${W}x${H}` && (await js(`Number(document.querySelector('.im-canvas')?.dataset.drawn || 0)`)) > 0, 'the project on the canvas', 15000);
  await d.settled('the project drawn');

  const text = (role) => js(`document.querySelector('[data-role="${role}"]')?.textContent || ''`);
  const ready = () => ok(() => js(`Boolean(document.querySelector('[data-role="svg-save"]:not(:disabled)'))`), 'the SVG made');
  const save = async (name, button) => {
    const to = path.join(root, name);
    globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: to });
    await button();
    await ok(() => fs.existsSync(to) && fs.statSync(to).size > 100, `${name} written`);
    await wait(200);
    return fs.existsSync(to) ? fs.readFileSync(to) : Buffer.alloc(0);
  };
  const exportButton = () => js(`document.querySelector('[data-role="export-now"]')?.click(), 1`);
  /** A picture file drawn by the browser: its size, and how far it is from another of the same size. */
  const compare = (a, typeA, b, typeB) => js(`(async () => {
    const draw = async (data, type) => {
      const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
      const url = URL.createObjectURL(new Blob([bytes], { type }));
      const img = new Image();
      await new Promise((yes, no) => { img.onload = yes; img.onerror = () => no(new Error('not drawn: ' + type)); img.src = url; });
      const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight;
      const x = c.getContext('2d'); x.drawImage(img, 0, 0);
      return { w: c.width, h: c.height, data: x.getImageData(0, 0, c.width, c.height).data };
    };
    const p = await draw(${JSON.stringify(a.toString('base64'))}, '${typeA}');
    const q = await draw(${JSON.stringify(b.toString('base64'))}, '${typeB}');
    let far = 0, sum = 0;
    for (let i = 0; i < p.data.length; i += 4) { const e = Math.max(...[0, 1, 2, 3].map((n) => Math.abs(p.data[i + n] - q.data[i + n]))); sum += e; if (e > 24) far += 1; }
    return { size: [p.w, p.h, q.w, q.h], far: far / (p.data.length / 4), mean: sum / (p.data.length / 4) };
  })()`).catch((err) => ({ error: String(err?.message || err) }));

  await tab('Export');
  await press('[data-format="png"]');
  const png = await save('flat.png', exportButton);

  await press('[data-format="svg"]');
  const limits = await js(`['quality', 'long-side', 'max-size'].map((r) => document.querySelector('[data-role="' + r + '"]')?.disabled)`);
  await exportButton();
  const made = await ready();
  const said = { shapes: await text('svg-shapes'), pictures: await text('svg-pictures'), left: await text('svg-left') };
  const choice = await js(`Boolean(document.querySelector('[data-role="svg-alone"]'))`);
  await capture('image-svg-1-dialog.png');
  // Until a pack holds the labels the lines show their bare keys, without the names.
  const noWords = !said.shapes.includes('Star');
  const names = noWords || (/Hole & <edge>.*Star.*Ring/.test(said.shapes) && /Photo.*Words.*Soft/.test(said.pictures) && /Away/.test(said.left)
    && !/Photo|Words|Soft|Away/.test(said.shapes) && !/Star|Ring|Hole|Away/.test(said.pictures));
  check('image svg: the dialog says which layers stay shapes, which go in as a picture and which are left out, and the size limits rest',
    made && Boolean(said.shapes && said.pictures && said.left) && names && limits.every((v) => v === true), JSON.stringify({ made, said, noWords, limits, choice }));

  const svg = await save('whole.svg', () => press('[data-role="svg-save"]'));
  const words = svg.toString('utf8');
  const count = (tag) => (words.match(new RegExp(`<${tag}[ >]`, 'g')) || []).length;
  const order = [...words.matchAll(/<(image|path|polygon|ellipse|rect|linearGradient)[ >]/g)].map((m) => m[1]).join(' ');
  check('image svg: the file holds the shapes as shapes, everything else as pictures in their places, and the names escaped',
    order === 'linearGradient image path polygon image ellipse' && words.includes('<title>Hole &amp; &lt;edge&gt;</title>') && words.includes('fill-rule="evenodd"') && !words.includes('Away') && count('image') === 2,
    JSON.stringify({ order, length: words.length }));
  const like = await compare(svg, 'image/svg+xml', png, 'image/png');
  check('image svg: drawn by the browser, the file looks like the PNG of the same project',
    like.size?.join() === `${W},${H},${W},${H}` && 0.004 > like.far && 1 > like.mean, JSON.stringify(like));

  // One shape alone.
  await d.pickRow('star');
  await ok(() => js(`Boolean(document.querySelector('.im-stage-handle, .im-handle, [data-role="geometry"]'))`), 'the star chosen', 3000);
  await tab('Export');
  await exportButton();
  await ready();
  const offered = await js(`(() => { const r = document.querySelector('[data-role="svg-alone"]'); if (!r) return false; r.click(); return true; })()`);
  await wait(200);
  await ready();
  const only = { shapes: await text('svg-shapes'), pictures: await text('svg-pictures'), left: await text('svg-left') };
  await capture('image-svg-2-alone.png');
  const star = (await save('star.svg', () => press('[data-role="svg-save"]'))).toString('utf8');
  const box = /viewBox="([^"]+)"/.exec(star)?.[1].split(' ').map(Number) || [];
  check('image svg: the chosen shape is saved alone, cut to what it covers, with nothing else in the file',
    offered && Boolean(only.shapes) && !only.pictures && !only.left && (star.match(/<polygon /g) || []).length === 1 && !star.includes('<image') && !star.includes('<path') && W > box[2] && box[2] > 100, JSON.stringify({ offered, only, box, length: star.length }));

  // Given up, nothing is written and no save window is asked for.
  await exportButton();
  await ready();
  const waiting = globalThis.__rutbaCheckDialogAnswers?.length ?? 0;
  await js(`[...document.querySelectorAll('[data-role="svg-save"]')].map((b) => b.closest('[role="dialog"]')?.querySelector('button:not([data-role="svg-save"])')).filter(Boolean)[0]?.click(), 1`);
  const shut = await ok(() => js(`!document.querySelector('[data-role="svg-save"]')`), 'the dialog put away', 3000);
  check('image svg: Cancel puts the dialog away and saves nothing', shut && (globalThis.__rutbaCheckDialogAnswers?.length ?? 0) === waiting && fs.readdirSync(root).filter((f) => f.endsWith('.svg')).length === 2, JSON.stringify({ shut, files: fs.readdirSync(root) }));

  const errs = await errorsIn(win);
  check('image svg: no errors in the window', errs.length === 0, errs.slice(0, 3).join(' | '));
  await verifyLooks(h, { root });
}
