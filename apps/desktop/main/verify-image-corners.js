/**
 * Moving a polygon's corners one by one (S91), in a real Image window: the
 * mode is reached from the panel and by a double-click on the shape, a corner
 * is dragged, added on a side and deleted, three always stay, the keyboard
 * does the same, every change is one undo step, and a ready-made shape with
 * straight sides is given corners when one is moved.
 */
import path from 'node:path';
import fs from 'node:fs';
import { imageDriver } from './verify-image-layers.js';
import { toolsDriver, toolsPicture } from './verify-image-tools.js';

const W = 600;
const H = 400;
const RED = [208, 32, 32];
const near = (p, want, by = 12) => Array.isArray(p) && want.every((v, i) => by >= Math.abs(p[i] - v));

export async function verifyImageCorners(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const root = path.join(dir, 'image-corners');
  fs.mkdirSync(root, { recursive: true });
  const file = path.join(root, 'ground.png');
  fs.writeFileSync(file, toolsPicture().toPNG());
  const win = await open('image', file);
  const d = imageDriver(win, { until, wait });
  const k = toolsDriver(d, { until, wait });
  const { js, capture, settled, setInput } = d;
  await until(async () => (await d.result()) === `${W}x${H}` && (await js(`Number(document.querySelector('.im-canvas')?.dataset.drawn || 0)`)) > 0, 'the picture on the canvas', 15000);

  const ok = (fn, what, ms = 4000) => until(fn, what, ms).then(() => true).catch(() => false);
  const key = async (name, opts = {}) => {
    await js(`(() => { const t = document.activeElement || document.body; for (const type of ['keydown', 'keyup']) t.dispatchEvent(new KeyboardEvent(type, { key: ${JSON.stringify(name)}, bubbles: true, cancelable: true, ...${JSON.stringify(opts)} })); return 1; })()`);
    await wait(60);
  };
  /** Presses, drags and lets go on a stage, at canvas pixels. */
  const drag = async (sel, pts) => {
    for (const [i, p] of [...pts, pts[pts.length - 1]].entries()) {
      const type = i === 0 ? 'pointerdown' : i === pts.length ? 'pointerup' : 'pointermove';
      await js(`(() => {
        const el = document.querySelector(${JSON.stringify(sel)});
        if (!el) return 'no stage';
        const r = el.getBoundingClientRect();
        const s = r.width / ${W};
        const at = { clientX: r.left + ${p[0]} * s, clientY: r.top + ${p[1]} * s, bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', button: 0, buttons: ${type === 'pointerup' ? 0 : 1}, isPrimary: true };
        el.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, at));
        return 1;
      })()`);
      await wait(40);
    }
  };
  const STAGE = '.im-corner-stage';
  const corners = () => js(`Number(document.querySelector('${STAGE}')?.dataset.corners ?? -1)`);
  const count = (n) => ok(async () => (await corners()) === n, `${n} corners shown`);
  const red = (x, y, what) => k.waitPx(x, y, (p) => near(p, RED), what, 5000);
  const clear = (x, y, what) => k.waitPx(x, y, (p) => !near(p, RED, 40), what, 5000);

  // A triangle: 300,60  360,60  360,160.
  await k.tool('brush');
  await setInput('[data-role="colour"]', '#d02020');
  await k.tool('polygon');
  for (const p of [[300, 60], [360, 60], [360, 160]]) await drag('.im-polygon-stage', [p]);
  await key('Enter');
  await ok(async () => (await d.rows()).some((id) => /^shape-/.test(id)), 'the triangle in the layers');
  await settled('the triangle drawn');

  await js(`document.querySelector('[data-role="edit-corners"]')?.click(), 1`);
  const inMode = await count(3);
  const named = await js(`(() => { const b = document.querySelector('[data-role="edit-corners"]'); const c = [...document.querySelectorAll('.im-corner')]; return { button: b?.textContent.trim(), pressed: b?.getAttribute('aria-pressed'), corners: c.map((x) => x.getAttribute('aria-label')), handles: document.querySelectorAll('.im-stage-handle, .im-handle').length }; })()`);
  // Until a language pack holds the label, every corner reads as the label's bare key, with no number in it
  // (tests/studio-shape-corners.test.js holds the label to its two numbers). With the words there, the names have to differ.
  const noWords = named.corners.every((c) => c === 'corner of');
  check('image corners: Edit corners is a pressed button, and each corner has a name of its own for a screen reader',
    inMode && Boolean(named.button) && named.pressed === 'true' && named.corners.length === 3 && named.corners.every(Boolean) && (noWords || new Set(named.corners).size === 3), JSON.stringify({ ...named, noWords }));

  // Drag the corner at 300,60 down to 300,160: the box follows and the other two stay.
  await drag(STAGE, [[300, 60], [300, 100], [300, 160]]);
  const filled = await red(310, 150, 'colour in the new corner');
  const emptied = await clear(312, 70, 'the old corner empty');
  const stayed = near(await k.px(356, 72), RED) && near(await k.px(356, 156), RED);
  await capture('image-corners-1-moved.png');
  check('image corners: a dragged corner goes where it is put and the others stay', filled && emptied && stayed, JSON.stringify({ filled, emptied, stayed }));
  await d.acted();
  await k.undo();
  const undone = await red(312, 64, 'the corner back');
  await k.redo();
  const redone = await clear(312, 70, 'the corner moved again');
  check('image corners: one drag is one step to undo, and the corners stay up for it', undone && redone && (await corners()) === 3, JSON.stringify({ undone, redone, corners: await corners() }));

  // Press on the long side, half way, and pull: a corner more.
  await drag(STAGE, [[330, 110], [320, 95], [300, 70]]);
  const four = await count(4);
  const pulled = await red(306, 78, 'colour out to the new corner');
  await capture('image-corners-2-added.png');
  await key('Delete');
  const three = await count(3);
  const shrunk = await clear(306, 78, 'the added corner gone');
  await key('Delete');
  await key('Backspace');
  await wait(200);
  const least = (await corners()) === 3 && (await d.rows()).some((id) => /^shape-/.test(id));
  check('image corners: a press on a side adds a corner, Delete takes it away, and three always stay (the layer too)', four && pulled && three && shrunk && least, JSON.stringify({ four, pulled, three, shrunk, least }));

  // The keyboard alone: Insert adds, the arrows move, Esc finishes.
  await js(`document.querySelector('.im-corner[data-corner="0-0"]')?.focus(), 1`);
  await key('Insert');
  const inserted = await count(4);
  const before = await js(`(() => { const c = document.querySelector('.im-corner[data-corner="0-1"]')?.getBoundingClientRect(); return c && [c.x, c.y]; })()`);
  await key('ArrowUp', { shiftKey: true });
  await key('ArrowUp', { shiftKey: true });
  await wait(150);
  const after = await js(`(() => { const c = document.querySelector('.im-corner[data-corner="0-1"]')?.getBoundingClientRect(); return c && [c.x, c.y, document.activeElement?.dataset.corner]; })()`);
  await key('Escape');
  const shut = await count(-1);
  const chosen = await js(`document.querySelector('[data-role="geometry"]')?.value || ''`);
  check('image corners: Insert adds a corner, the arrows move it, and Esc finishes with the shape still chosen',
    inserted && before && after && before[1] - after[1] > 5 && 1 > Math.abs(before[0] - after[0]) && after[2] === '0-1' && shut && chosen === 'freeform', JSON.stringify({ inserted, before, after, shut, chosen }));

  // A double-click on the shape opens its corners; a press away from it closes them.
  await js(`(() => {
    const el = document.querySelector('.im-stage-layers');
    const r = el.getBoundingClientRect();
    const at = { clientX: r.left + 350 * (r.width / ${W}), clientY: r.top + 120 * (r.width / ${W}), bubbles: true, cancelable: true, button: 0, detail: 2 };
    el.dispatchEvent(new MouseEvent('mousedown', { ...at, buttons: 1 }));
    window.dispatchEvent(new MouseEvent('mouseup', at));
    return 1;
  })()`);
  const byDouble = await count(4);
  await drag(STAGE, [[560, 380]]);
  const away = await count(-1);
  check('image corners: a double-click on a drawn polygon shows its corners, and a press away from it puts them away', byDouble && away, JSON.stringify({ byDouble, away }));

  const pick = (value) => js(`(() => { const s = document.querySelector('[data-role="geometry"]'); const set = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set; set.call(s, ${JSON.stringify(value)}); s.dispatchEvent(new Event('change', { bubbles: true })); return 1; })()`);
  const list = () => js(`(() => { const s = document.querySelector('[data-role="geometry"]'); return s && { value: s.value, offers: [...s.options].filter((o) => o.value === 'freeform' && o.textContent.trim()).length }; })()`);

  // The list of shapes names a drawn polygon; another shape picked there and undone brings the same corners back.
  const own4 = async () => {
    await js(`document.querySelector('[data-role="edit-corners"]')?.click(), 1`);
    const at = (await count(4)) ? await js(`JSON.stringify([...document.querySelectorAll('.im-corner')].map((c) => { const r = c.getBoundingClientRect(); return [Math.round(r.x), Math.round(r.y)]; }))`) : '';
    await js(`document.querySelector('[data-role="edit-corners"]')?.click(), 1`);
    await count(-1);
    return at;
  };
  const listed = await list();
  const cornersWere = await own4();
  await d.acted();
  await pick('rect');
  const asRect = await red(303, 64, 'the box filled');
  await k.undo();
  const backAgain = await clear(303, 64, 'the box empty again');
  const listedAgain = await list();
  const cornersAre = await own4();
  await pick('rect');
  await red(303, 64, 'the box filled again');
  await pick('freeform');
  const byList = await clear(303, 64, 'the drawn polygon picked again');
  check('image corners: the list of shapes names a drawn polygon, and another shape undone, or the polygon picked again, brings its corners back',
    listed?.value === 'freeform' && listed.offers === 1 && asRect && backAgain && listedAgain?.value === 'freeform' && Boolean(cornersWere) && cornersAre === cornersWere && byList && (await own4()) === cornersWere,
    JSON.stringify({ listed, asRect, backAgain, listedAgain, cornersWere, cornersAre, byList }));

  // Ready-made: a star has corners to move, an ellipse has none to offer.
  await pick('ellipse');
  const none = await ok(() => js(`document.querySelector('[data-role="geometry"]')?.value === 'ellipse' && !document.querySelector('[data-role="edit-corners"]')`), 'no corners on an ellipse');
  await pick('star');
  await ok(() => js(`Boolean(document.querySelector('[data-role="edit-corners"]'))`), 'corners on a star');
  await js(`document.querySelector('[data-role="edit-corners"]')?.click(), 1`);
  const star = await count(10);
  const still = await js(`document.querySelector('[data-role="geometry"]')?.value || ''`);
  await js(`document.querySelector('.im-corner[data-corner="0-0"]')?.focus(), 1`);
  await key('ArrowUp', { shiftKey: true });
  const own = await ok(() => js(`document.querySelector('[data-role="geometry"]')?.value === 'freeform'`), 'the star with corners of its own');
  await capture('image-corners-3-star.png');
  check('image corners: a star is ready to edit corner by corner and stays a star until one is moved; an ellipse does not offer it', none && star && still === 'star' && own && (await corners()) === 10, JSON.stringify({ none, star, still, own, corners: await corners() }));

  const errs = await errorsIn(win);
  check('image corners: no errors in the window', errs.length === 0, errs.slice(0, 3).join(' | '));
}
