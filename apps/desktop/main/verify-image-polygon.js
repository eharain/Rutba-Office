// Drawing a polygon of your own in Image (S91), in a real window: corners put
// down one by one, taken back and given up by key, joined up three ways into
// one shape layer that is one step to undo; then the project saved, closed and
// opened again with the shape as it was. Every corner is read from the page and
// every colour from the picture drawn.
//
// Run alone with RUTBA_VERIFY_ONLY=image-polygon.

import fs from 'node:fs';
import path from 'node:path';
import { imageDriver } from './verify-image-layers.js';
import { toolsDriver, toolsPicture } from './verify-image-tools.js';

const W = 600;
const H = 400;
const RED = [208, 32, 32];
const near = (a, b, tol = 16) => b.every((v, i) => Math.abs(a[i] - v) <= tol);

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the files are made
 */
export async function verifyImagePolygon(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const root = path.join(dir, 'image-polygon');
  fs.mkdirSync(root, { recursive: true });
  const file = path.join(root, 'ground.png');
  fs.writeFileSync(file, toolsPicture().toPNG());

  const win = await open('image', file);
  const d = imageDriver(win, { until, wait });
  const k = toolsDriver(d, { until, wait });
  const { js, capture, settled, press, setInput } = d;
  await until(async () => (await d.result()) === `${W}x${H}` && (await js(`Number(document.querySelector('.im-canvas')?.dataset.drawn || 0)`)) > 0, 'the picture on the canvas', 15000);

  const corners = () => js(`Number(document.querySelector('.im-polygon-stage')?.dataset.points ?? -1)`);
  const count = (n) => until(async () => (await corners()) === n, `${n} corners down`, 3000).then(() => true).catch(() => false);
  const key = async (name, opts = {}) => {
    await js(`(() => { const t = document.activeElement || document.body; for (const type of ['keydown', 'keyup']) t.dispatchEvent(new KeyboardEvent(type, { key: ${JSON.stringify(name)}, bubbles: true, cancelable: true, ...${JSON.stringify(opts)} })); return 1; })()`);
    await wait(60);
  };
  /** Presses on the polygon stage at canvas pixels; `twice` ends with a real double-click's second press. */
  const press1 = (p, { shift = false, twice = false } = {}) => js(`(() => {
    const el = document.querySelector('.im-polygon-stage');
    if (!el) return 'no stage';
    const r = el.getBoundingClientRect();
    const k = r.width / ${W};
    const at = { clientX: r.left + ${p[0]} * k, clientY: r.top + ${p[1]} * k, bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', button: 0, buttons: 1, isPrimary: true, shiftKey: ${shift} };
    el.dispatchEvent(new PointerEvent('pointermove', at));
    for (let i = 0; i < ${twice ? 2 : 1}; i++) { el.dispatchEvent(new PointerEvent('pointerdown', at)); el.dispatchEvent(new PointerEvent('pointerup', at)); }
    if (${twice}) el.dispatchEvent(new MouseEvent('dblclick', at));
    return 'pressed';
  })()`);
  const place = async (pts) => { for (const p of pts) { await press1(p); await wait(40); } };
  const shapes = async () => (await d.rows()).filter((id) => /^shape-/.test(id));
  const made = (n) => until(async () => (await shapes()).length === n, `${n} polygons in the layers`, 5000).then(() => true).catch(() => false);

  // In hand: named, pressed, a cross for the pointer, and the words of what to do.
  await k.tool('brush');
  await setInput('[data-role="colour"]', '#d02020');
  const inHand = await k.tool('polygon');
  const named = await js(`(() => { const b = document.querySelector('.im-tool[data-tool-id="polygon"]'); const s = document.querySelector('.im-polygon-stage'); return { label: b?.getAttribute('aria-label'), pressed: b?.getAttribute('aria-pressed'), stage: s?.getAttribute('aria-label'), role: s?.getAttribute('role'), tab: s?.tabIndex, cursor: s && getComputedStyle(s).cursor, note: Boolean(document.querySelector('[data-role="polygon-note"]')?.textContent.trim()) }; })()`);
  check('image polygon: the tool is in the column with a name a screen reader says, its stage can take the keyboard, and the bar says what to do',
    inHand && Boolean(named.label) && named.pressed === 'true' && named.stage === named.label && named.role === 'group' && named.tab === 0 && named.cursor === 'crosshair' && named.note, JSON.stringify(named));

  // Fewer than three corners: Enter makes nothing and the drawing stays; Backspace and Ctrl+Z take back; Esc gives up, and Esc again leaves the tool.
  const start = await d.layers();
  await place([[300, 60], [380, 60]]);
  const two = await count(2);
  await key('Enter');
  const still = await count(2);
  await press1([380, 160]);
  const three = await count(3);
  await key('Backspace');
  const back = await count(2);
  await key('z', { ctrlKey: true });
  const undone = await count(1);
  await key('Escape');
  const gone = await count(0);
  const kept = (await d.layers()) === start;
  await key('Escape');
  const left = await until(() => js(`document.querySelector('.im-tool[data-tool-id="move"]')?.getAttribute('aria-pressed') === 'true'`), 'Move in hand', 3000).then(() => true).catch(() => false);
  check('image polygon: Enter on two corners makes nothing, Backspace and Ctrl+Z take back the last corner, Esc gives the drawing up and Esc again puts the tool away',
    two && still && three && back && undone && gone && kept && left, JSON.stringify({ two, still, three, back, undone, gone, kept, left }));

  // Joined up by a click on the first corner. The second side is kept straight by Shift.
  await k.tool('polygon');
  await press1([280, 60]);
  await press1([340, 66], { shift: true });
  await place([[340, 160]]);
  await count(3);
  await capture('image-polygon-1-drawing.png');
  await d.acted();
  await press1([282, 62]);
  const first = await made(1);
  await settled('the polygon drawn');
  const inside = await k.px(325, 80);
  const outside = await k.px(295, 140);
  const chosen = await js(`document.querySelector('.im-layer.sel, .im-layer[aria-selected="true"], .im-layer.on')?.dataset.layer || ''`);
  const kind = await js(`document.querySelector('[data-role="geometry"]')?.value || ''`);
  const moving = await js(`document.querySelector('.im-tool[data-tool-id="move"]')?.getAttribute('aria-pressed') === 'true'`);
  await capture('image-polygon-2-made.png');
  check('image polygon: a click on the first corner makes one shape layer in the colour in hand, chosen, with Move in hand and its kind in the panel',
    first && near(inside, RED) && !near(outside, RED, 60) && moving && kind === 'freeform', JSON.stringify({ first, inside, outside, chosen, kind, moving }));
  const straight = await k.px(320, 64);
  check('image polygon: Shift kept the first side level, so there is colour just under it all the way along', near(straight, RED), JSON.stringify(straight));

  // One step to undo, one to put back.
  await d.acted();
  await k.undo();
  const away = await until(async () => (await shapes()).length === 0, 'the polygon undone', 4000).then(() => true).catch(() => false);
  await k.redo();
  const again = await made(1);
  check('image polygon: the finished shape is one step to undo and one to put back', away && again, JSON.stringify({ away, again, rows: await d.rows() }));

  // Enter, then a double-click, finish it too.
  await k.tool('polygon');
  await place([[400, 20], [460, 20], [430, 50]]);
  await key('Enter');
  const byEnter = await made(2);
  await k.tool('polygon');
  await place([[480, 20], [560, 20]]);
  await press1([520, 50], { twice: true });
  const byDouble = await made(3);
  await settled('the polygons drawn');
  const [e1, e2] = [await k.px(430, 28), await k.px(520, 28)];
  check('image polygon: Enter finishes the shape, and so does a double-click on the last corner', byEnter && byDouble && near(e1, RED) && near(e2, RED), JSON.stringify({ byEnter, byDouble, e1, e2 }));

  // Saved as a project, closed, and opened again.
  const project = path.join(root, 'polygons.rimg');
  globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: project });
  await press('[data-role="save-project"]');
  const wrote = await until(() => fs.existsSync(project) && fs.statSync(project).size > 1000, 'the project file', 8000).then(() => true).catch(() => false);
  const before = await d.rows();
  const errs = await errorsIn(win);
  const reopened = await open('image', project);
  win.destroy();
  const d2 = imageDriver(reopened, { until, wait });
  const k2 = toolsDriver(d2, { until, wait });
  await until(async () => (await d2.rows()).length === before.length && (await d2.result()) === `${W}x${H}`, 'the project open again', 15000).catch(() => {});
  const redAgain = await k2.waitPx(325, 80, (p) => near(p, RED), 'the polygon drawn again', 10000);
  const row = (await d2.rows()).find((id) => /^shape-/.test(id));
  await d2.pickRow(row);
  await until(() => d2.js(`Boolean(document.querySelector('[data-role="geometry"]'))`), 'the shape in the panel', 4000).catch(() => {});
  const kindAgain = await d2.js(`document.querySelector('[data-role="geometry"]')?.value || ''`);
  const outAgain = await k2.px(295, 140);
  await d2.capture('image-polygon-3-reopened.png');
  check('image polygon: the project saved, closed and opened again has the same layers, and the polygon has its corners still',
    wrote && JSON.stringify(await d2.rows()) === JSON.stringify(before) && redAgain && near(outAgain, outside) && kindAgain === 'freeform', JSON.stringify({ wrote, before, after: await d2.rows(), redAgain, outAgain, kindAgain }));

  const all = [...errs, ...(await errorsIn(reopened))];
  check('image polygon: no errors in the windows', all.length === 0, all.slice(0, 3).join(' | '));
  // The last window stays: destroying it quits the app under the checks.
}
