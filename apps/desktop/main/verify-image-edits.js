// Image: the quick edits, pressed in the window and read back from the
// canvas and from the files exported. A picture of noise over a gradient
// (so a JPEG of it is large enough for quality and a size cap to show) is
// flipped upside down, resized to half, lightened by a curve, marked with a
// rectangle, straightened by five degrees, and exported as JPEG at two
// qualities, under a size cap and with its longest side capped as a PNG;
// each file's size and dimensions are read back. Copy puts the result on the
// clipboard; Paste opens a picture from it; Red eye records a spot; Auto
// enhance moves the levels. Run alone with RUTBA_VERIFY_ONLY=image-edits.
import fs from 'node:fs';
import path from 'node:path';
import { app, dialog, nativeImage } from 'electron';
import { clipboard, readImage, writeImage } from '@rutba/office-shell/electron/clipboard';
import { probeImage } from '@rutba/imaging/probe';
import { straightenRect } from '@rutba/imaging/pipeline';
import { labelKeyed } from './verify-keys.js';
import { raise } from './verify-steady.js';

/**
 * Image keeps its edits (A7.2, A7.3): Export offers "{name} edited" beside
 * the original, never the original's own name, and from an Edit in Image
 * window a name of the document's in Pictures, not the scratch file's; and
 * closing a window whose edits are in no file asks first, a picture without
 * layers and an Edit in Image window alike, and once exported closes
 * without a word. The platform's own Save and close questions are answered
 * here, and what they were asked is read.
 */
async function verifyImageKeepsEdits({ open, check, until, wait, press }, { root }) {
  const realSave = dialog.showSaveDialog;
  const realAsk = dialog.showMessageBox;
  const offered = [];
  const asked = [];
  let saveTo = null;
  dialog.showSaveDialog = async (...args) => {
    const opts = args.find((a) => a && typeof a === 'object' && 'defaultPath' in a) || {};
    offered.push(opts.defaultPath || '');
    return saveTo ? { canceled: false, filePath: saveTo } : { canceled: true, filePath: '' };
  };
  // Cancel: the window stays, so what it asked can be read.
  dialog.showMessageBox = async (...args) => {
    const opts = args.find((a) => a && typeof a === 'object' && 'buttons' in a) || {};
    asked.push(opts.message || '');
    return { response: 2 };
  };
  const flip = (js) => js(`(() => { const b = ((list) => list.find((n) => ${labelKeyed("Flip vertical", { tip: true, start: true })}(n) && !n.disabled) || list.find((n) => (n.dataset.tip || n.textContent || '').trim().startsWith('Flip vertical') && !n.disabled))([...document.querySelectorAll('.rw-btn')]); if (!b) return false; b.click(); return true; })()`);
  try {
    const file = path.join(root, 'harbour.png');
    fs.writeFileSync(file, noisyPicture(160, 100, 5).toPNG());
    const win = await open('image', file);
    const js = (code) => win.webContents.executeJavaScript(code);
    await until(() => js(`document.querySelector('.im-canvas-wrap')?.dataset.result === '160x100'`), 'the harbour picture', 10000);
    const flipped = await flip(js);
    await until(() => js(`[...document.querySelectorAll('.im-op')].some((n) => n.dataset.op === 'flip')`), 'the flip', 4000).catch(() => {});
    raise(win);
    await press(win.webContents, 'e', { modifiers: ['control'] });
    await until(() => offered.length >= 1, 'the Export dialog', 5000).catch(() => {});
    const name = offered[0] || '';
    win.close();
    await until(() => asked.length >= 1, 'the close question', 4000).catch(() => {});
    await wait(300);
    const askedClose = asked.length === 1 && /harbour\.png/.test(asked[0]) && !win.isDestroyed();
    check('image: Export offers "{name} edited" beside the original, never the original\'s own name, and closing with the edit in no file asks first',
      flipped && path.dirname(name) === path.dirname(file) && path.basename(name) === 'harbour edited.png' && askedClose,
      JSON.stringify({ flipped, offered: path.basename(name), sameFolder: path.dirname(name) === path.dirname(file), asked }));
    // Exported: the window closes without a word.
    saveTo = path.join(root, 'harbour edited.png');
    await press(win.webContents, 'e', { modifiers: ['control'] });
    const wrote = await until(() => fs.existsSync(saveTo), 'the edited copy', 8000).then(() => true).catch(() => false);
    await wait(400);
    const askedBefore = asked.length;
    win.close();
    const closed = await until(() => win.isDestroyed(), 'the window to close', 5000).then(() => true).catch(() => false);
    check('image: once the edit is exported, the window closes without asking, and the original is as it was',
      wrote && closed && asked.length === askedBefore && fs.readFileSync(file).equals(noisyPicture(160, 100, 5).toPNG()), JSON.stringify({ wrote, closed, asked: asked.slice(askedBefore) }));
    saveTo = null;

    // Edit in Image: the picture is a scratch file; the window says where it came from.
    const scratch = path.join(root, 'scratch.png');
    fs.writeFileSync(scratch, noisyPicture(120, 80, 9).toPNG());
    const ew = await open('image', scratch, { editFor: 'check-keeps-edits', editName: 'Quarterly report.docx', editType: 'image/png' });
    const ejs = (code) => ew.webContents.executeJavaScript(code);
    await until(() => ejs(`document.querySelector('.im-canvas-wrap')?.dataset.result === '120x80'`), 'the picture from the document', 10000);
    const eflipped = await flip(ejs);
    await until(() => ejs(`[...document.querySelectorAll('.im-op')].some((n) => n.dataset.op === 'flip')`), 'the flip there', 4000).catch(() => {});
    raise(ew);
    const offeredBefore = offered.length;
    await press(ew.webContents, 'e', { modifiers: ['control'] });
    await until(() => offered.length > offeredBefore, 'its Export dialog', 5000).catch(() => {});
    const ename = offered[offeredBefore] || '';
    const askedBeforeEdit = asked.length;
    ew.close();
    await until(() => asked.length > askedBeforeEdit, 'its close question', 4000).catch(() => {});
    await wait(300);
    const eAsked = asked.length === askedBeforeEdit + 1 && /Quarterly report/.test(asked[askedBeforeEdit] || '') && !ew.isDestroyed();
    check('image: from Edit in Image, Export offers a name of the document\'s in Pictures, not the scratch file, and closing with the edit not put back asks first',
      eflipped && /^Picture from Quarterly report( \(\d+\))?\.png$/.test(path.basename(ename)) && path.dirname(ename).toLowerCase() === app.getPath('pictures').toLowerCase() && eAsked,
      JSON.stringify({ eflipped, offered: ename.replace(app.getPath('home'), '~'), asked: asked.slice(askedBeforeEdit) }));
  } catch (err) {
    check('image: the Export name and close checks ran', false, err?.message || String(err));
  } finally {
    dialog.showSaveDialog = realSave;
    dialog.showMessageBox = realAsk;
  }
}

/** A w × h picture: a diagonal gradient with grain, as BGRA for nativeImage. */
export function noisyPicture(width, height, seed = 11) {
  const buf = Buffer.alloc(width * height * 4);
  let s = seed;
  const rand = () => ((s = (s * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const t = (x / width + y / height) / 2;
      const n = (rand() - 0.5) * 70;
      const i = (y * width + x) * 4;
      // Blue at the top left, orange at the bottom right; the bottom left a green.
      const r = 30 + 200 * t + n;
      const g = 60 + 120 * (y / height) + n;
      const b = 200 - 170 * t + n;
      buf[i] = Math.max(0, Math.min(255, b));
      buf[i + 1] = Math.max(0, Math.min(255, g));
      buf[i + 2] = Math.max(0, Math.min(255, r));
      buf[i + 3] = 255;
    }
  }
  return nativeImage.createFromBitmap(buf, { width, height });
}

/**
 * @param {object} h the harness: open, check, until, wait, press, errorsIn
 * @param {{ dir: string }} args where the files are made
 */
export async function verifyImageEdits({ open, check, until, wait, press, errorsIn }, { dir }) {
  const root = path.join(dir, 'image-edits');
  const keptText = await clipboard().readText();
  try {
    fs.mkdirSync(root, { recursive: true });
    const file = path.join(root, 'scene.png');
    fs.writeFileSync(file, noisyPicture(1200, 800).toPNG());
    const win = await open('image', file);
    const wc = win.webContents;
    const js = (code) => wc.executeJavaScript(code);
    const capture = async (name) => {
      if (!process.env.RUTBA_VERIFY_CAPTURE) return;
      wc.invalidate();
      await wait(700);
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, name), (await wc.capturePage()).toPNG());
    };
    const result = () => js(`document.querySelector('.im-canvas-wrap')?.dataset.result || ''`);
    const drawnTurn = () => js(`Number(document.querySelector('.im-canvas')?.dataset.drawn || 0)`);
    const ops = () => js(`[...document.querySelectorAll('.im-op')].map((n) => n.dataset.op)`);
    const tab = (name) => js(`((list) => list.find((t) => ${labelKeyed(name)}(t)) || list.find((t) => t.textContent.trim() === ${JSON.stringify(name)}))([...document.querySelectorAll('.rw-tab')])?.click(), 1`);
    const click = async (label, scope = '.rw-groups') => {
      const find = `((list) => list.find((n) => ${labelKeyed(label, { tip: true, start: true })}(n) && !n.disabled) || list.find((n) => (n.dataset.tip || n.textContent || '').trim().startsWith(${JSON.stringify(label)}) && !n.disabled))([...document.querySelectorAll(${JSON.stringify(`${scope} .rw-btn`)})])`;
      await until(() => js(`Boolean(${find})`), `the ${label} button`, 4000).catch(() => {});
      return js(`(() => { const b = ${find}; if (!b) return 'no button ' + ${JSON.stringify(label)}; b.click(); return 'clicked'; })()`);
    };
    const setRange = (selector, value) => js(`(() => { const i = document.querySelector(${JSON.stringify(selector)}); if (!i) return false; Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(i, ${JSON.stringify(String(value))}); i.dispatchEvent(new Event('input', { bubbles: true })); return true; })()`);
    const setSelect = (selector, value) => js(`(() => { const s = document.querySelector(${JSON.stringify(selector)}); if (!s) return false; Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(s, ${JSON.stringify(String(value))}); s.dispatchEvent(new Event('change', { bubbles: true })); return true; })()`);
    // A pixel of the preview, at a fraction of its width and height.
    const pixelAt = (fx, fy) => js(`(() => { const c = document.querySelector('.im-canvas'); const d = c.getContext('2d').getImageData(Math.floor(c.width * ${fx}), Math.floor(c.height * ${fy}), 1, 1).data; return [d[0], d[1], d[2]]; })()`);
    // The average of a 9 × 9 patch, so the grain does not decide a comparison.
    const patchAt = (fx, fy) => js(`(() => { const c = document.querySelector('.im-canvas'); const x = Math.max(0, Math.min(c.width - 9, Math.floor(c.width * ${fx}) - 4)); const y = Math.max(0, Math.min(c.height - 9, Math.floor(c.height * ${fy}) - 4)); const d = c.getContext('2d').getImageData(x, y, 9, 9).data; const s = [0, 0, 0]; for (let i = 0; i < d.length; i += 4) { s[0] += d[i]; s[1] += d[i + 1]; s[2] += d[i + 2]; } return s.map((v) => Math.round(v / 81)); })()`);
    const settled = async (what, timeout = 8000) => {
      // The preview is drawn a turn after the plan changes: wait for the turn to move, then to rest.
      const before = await drawnTurn();
      await until(async () => (await drawnTurn()) > before, what, timeout).catch(() => {});
      let last = await drawnTurn();
      for (let i = 0; i < 10; i++) {
        await wait(150);
        const now = await drawnTurn();
        if (now === last) break;
        last = now;
      }
    };

    await until(async () => (await result()) === '1200x800' && (await drawnTurn()) > 0, 'the picture on the canvas', 15000);

    // I1: Flip vertical. The top-left corner becomes what was the bottom-left.
    const topLeft = await patchAt(0.03, 0.03);
    const bottomLeft = await patchAt(0.03, 0.97);
    const flipClick = await click('Flip vertical');
    await until(async () => (await ops()).includes('flip'), 'the flip in the edit list', 4000).catch(() => {});
    await settled('the flipped picture');
    const flippedTop = await patchAt(0.03, 0.03);
    const near = (a, b, tol = 14) => a.every((v, i) => Math.abs(v - b[i]) <= tol);
    check('image: Flip vertical turns the picture upside down, the bottom-left corner now at the top-left, and records an edit',
      flipClick === 'clicked' && near(flippedTop, bottomLeft) && !near(flippedTop, topLeft, 30),
      JSON.stringify({ flipClick, topLeft, bottomLeft, flippedTop, ops: await ops() }));

    // I1: Resize to 50 percent, the shape kept.
    await click('Resize');
    await until(() => js(`Boolean(document.querySelector('[data-role="resize-width"]'))`), 'the Resize dialog', 4000).catch(() => {});
    await js(`(() => { const i = document.querySelector('[data-role="resize-width"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(i, '50'); i.dispatchEvent(new Event('input', { bubbles: true })); return 1; })()`);
    await wait(150);
    const dialogSays = await js(`document.querySelector('.im-resize .rw-hint')?.textContent || ''`);
    await capture('image-edits-resize.png');
    await js(`document.querySelector('[data-role="resize-ok"]')?.click(), 1`);
    await until(async () => (await result()) === '600x400', 'the picture at half size', 5000).catch(() => {});
    check('image: Resize at 50 percent with the shape kept makes 1200 × 800 into 600 × 400', (await result()) === '600x400', `${await result()}; the dialog said "${dialogSays}"`);

    // I3: a curve, the Lighter preset, lifts the middle tones.
    await tab('Adjust');
    await click('Curves');
    await until(() => js(`Boolean(document.querySelector('[data-role="curve-preset"]'))`), 'the curve', 4000).catch(() => {});
    const before = await patchAt(0.5, 0.5);
    await setSelect('[data-role="curve-preset"]', 'lighter');
    await settled('the lighter picture', 10000);
    const after = await patchAt(0.5, 0.5);
    const lum = (p) => 0.2126 * p[0] + 0.7152 * p[1] + 0.0722 * p[2];
    const curvePath = await js(`document.querySelector('.im-curve-line')?.getAttribute('d')?.length || 0`);
    await capture('image-edits-curve.png');
    check('image: Curves, Lighter: the middle of the picture lightens and the curve is drawn', lum(after) > lum(before) + 12 && curvePath > 100, JSON.stringify({ before, after, curvePath }));

    // Auto enhance moves the levels from where they were.
    const levelsBefore = await js(`document.querySelector('[data-level="inBlack"] input')?.value ?? null`);
    await click('Auto enhance');
    await settled('the enhanced picture', 10000);
    await js(`[...document.querySelectorAll('.im-sec-head')].find((b) => b.textContent.includes('Levels'))?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('[data-level="inBlack"] input'))`), 'the levels', 3000).catch(() => {});
    const levelsAfter = await js(`[...document.querySelectorAll('[data-level] input')].map((i) => i.value)`);
    check('image: Auto enhance sets levels from the picture, shown on the Levels sliders', Array.isArray(levelsAfter) && levelsAfter.length === 5 && (Number(levelsAfter[0]) > 0 || Number(levelsAfter[2]) < 255), JSON.stringify({ levelsBefore, levelsAfter }));

    // I1: a rectangle drawn with the mouse, editable, then kept.
    await tab('Draw');
    await js(`document.querySelector('[data-tool="rect"]')?.click(), 1`);
    await until(() => js(`Boolean(document.querySelector('.im-draw'))`), 'the drawing layer', 4000).catch(() => {});
    const drag = await js(`(() => {
      const layer = document.querySelector('.im-draw');
      const r = layer.getBoundingClientRect();
      const at = (fx, fy) => ({ clientX: r.left + r.width * fx, clientY: r.top + r.height * fy, bubbles: true, button: 0 });
      layer.dispatchEvent(new MouseEvent('mousedown', at(0.2, 0.25)));
      window.dispatchEvent(new MouseEvent('mousemove', at(0.4, 0.45)));
      window.dispatchEvent(new MouseEvent('mousemove', at(0.6, 0.65)));
      window.dispatchEvent(new MouseEvent('mouseup', at(0.6, 0.65)));
      return { w: r.width, h: r.height };
    })()`);
    const handles = await until(() => js(`document.querySelectorAll('.im-handle').length === 8`), 'the rectangle being edited', 4000).then(() => true).catch(() => false);
    await settled('the rectangle drawn');
    await capture('image-edits-draw.png');
    // Drawn in red: the left edge of the rectangle.
    const edge = await js(`(() => {
      const c = document.querySelector('.im-canvas');
      const x0 = Math.floor(c.width * 0.2) - 6; const y = Math.floor(c.height * 0.45);
      const d = c.getContext('2d').getImageData(x0, y, 12, 1).data;
      for (let i = 0; i < d.length; i += 4) if (d[i] > 180 && d[i + 1] < 110 && d[i + 2] < 110) return [d[i], d[i + 1], d[i + 2]];
      return null;
    })()`);
    await click('Done');
    await until(async () => (await ops()).includes('annotate'), 'the rectangle in the edit list', 4000).catch(() => {});
    const kept = await ops();
    check('image: a rectangle dragged with the Rectangle tool is drawn in red with eight handles to reshape it, and Done keeps it as an edit',
      handles && Boolean(edge) && kept.includes('annotate') && !(await js(`Boolean(document.querySelector('.im-handle'))`)),
      JSON.stringify({ drag, handles, edge, ops: kept }));

    // I1: an arrow dragged, and a text typed where it was clicked; each kept with Done.
    const dragWith = (tool, from, to) => js(`(() => {
      document.querySelector('[data-tool="${tool}"]')?.click();
      return new Promise((resolve) => setTimeout(() => {
        const layer = document.querySelector('.im-draw');
        if (!layer) return resolve(false);
        const r = layer.getBoundingClientRect();
        const at = (f) => ({ clientX: r.left + r.width * f[0], clientY: r.top + r.height * f[1], bubbles: true, button: 0 });
        layer.dispatchEvent(new MouseEvent('mousedown', at(${JSON.stringify(from)})));
        window.dispatchEvent(new MouseEvent('mousemove', at(${JSON.stringify(to)})));
        window.dispatchEvent(new MouseEvent('mouseup', at(${JSON.stringify(to)})));
        resolve(true);
      }, 150));
    })()`);
    await dragWith('arrow', [0.7, 0.8], [0.9, 0.6]);
    const arrowHandles = await until(() => js(`document.querySelectorAll('.im-handle.h-a, .im-handle.h-b').length === 2`), 'the arrow being edited', 4000).then(() => true).catch(() => false);
    await click('Done');
    await dragWith('text', [0.66, 0.12], [0.66, 0.12]);
    const typed = await until(() => js(`Boolean(document.querySelector('.im-text-input'))`), 'the text box', 4000).then(() => js(`(() => {
      const box = document.querySelector('.im-text-input');
      Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(box, 'Harbour');
      box.dispatchEvent(new Event('input', { bubbles: true }));
      return true;
    })()`)).catch(() => false);
    await wait(250);
    await capture('image-edits-text.png');
    await click('Done');
    await until(async () => (await ops()).filter((o) => o === 'annotate').length === 3, 'the arrow and the text in the edit list', 4000).catch(() => {});
    await settled('the text drawn');
    const marks = (await ops()).filter((o) => o === 'annotate').length;
    // The text is drawn into the picture in the colour chosen: red pixels where it was typed.
    const textRed = await js(`(() => {
      const c = document.querySelector('.im-canvas');
      const d = c.getContext('2d').getImageData(Math.floor(c.width * 0.66), Math.floor(c.height * 0.12), Math.floor(c.width * 0.2), Math.floor(c.height * 0.1)).data;
      let n = 0;
      for (let i = 0; i < d.length; i += 4) if (d[i] > 180 && d[i + 1] < 110 && d[i + 2] < 110) n++;
      return n;
    })()`);
    check('image: an arrow dragged has a handle at each end, a text typed where it was clicked is drawn into the picture, and Done keeps each as an edit',
      arrowHandles && typed === true && marks === 3 && textRed > 20, JSON.stringify({ arrowHandles, typed, marks, textRed }));

    // I2: straighten by five degrees, the crop following.
    await tab('Home');
    await until(() => js(`Boolean(document.querySelector('[data-role="straighten"]'))`), 'the straighten slider', 4000).catch(() => {});
    await setRange('[data-role="straighten"]', 5);
    const keep = straightenRect(1200, 800, 5);
    const want = `${Math.round(keep.width * 0.5)}x${Math.round(keep.height * 0.5)}`;
    await until(async () => (await result()) === want, 'the straightened size', 5000).catch(() => {});
    await settled('the straightened picture');
    await capture('image-edits-straighten.png');
    const corners = await Promise.all([[0.005, 0.005], [0.995, 0.005], [0.005, 0.995], [0.995, 0.995]].map(([x, y]) => js(`(() => { const c = document.querySelector('.im-canvas'); return c.getContext('2d').getImageData(Math.floor(c.width * ${x}), Math.floor(c.height * ${y}), 1, 1).data[3]; })()`)));
    check('image: Straighten 5 degrees keeps the largest upright rectangle inside the turned picture, with no empty corner',
      (await result()) === want && corners.every((a) => a === 255),
      JSON.stringify({ result: await result(), want, alphaAtCorners: corners, ops: await ops() }));

    // Copy: the result on the clipboard, at its size.
    clipboard().clear();
    await click('Copy');
    await until(async () => !(await readImage()).isEmpty(), 'the picture on the clipboard', 8000).catch(() => {});
    const copied = (await readImage()).getSize();
    check('image: Copy puts the edited picture on the clipboard at its size', `${copied.width}x${copied.height}` === want, JSON.stringify(copied));

    // Export: JPEG at 90 and at 30; then under 100 KB; then a PNG with its longest side 320.
    await tab('Export');
    await until(() => js(`Boolean(document.querySelector('[data-format="jpeg"]'))`), 'the Export tab', 4000).catch(() => {});
    await js(`document.querySelector('[data-format="jpeg"]')?.click(), 1`);
    await setRange('[data-role="quality"]', 90);
    const exportTo = async (name) => {
      const target = path.join(root, name);
      globalThis.__rutbaCheckDialogAnswers?.push({ kind: 'save', answer: target });
      await click('Export…');
      await until(() => fs.existsSync(target) && fs.statSync(target).size > 0, `${name} written`, 20000).catch(() => {});
      await wait(200);
      if (!fs.existsSync(target)) return { name, size: 0 };
      const bytes = fs.readFileSync(target);
      const info = probeImage(bytes) || {};
      return { name, size: bytes.length, width: info.width, height: info.height, jpeg: bytes[0] === 0xff && bytes[1] === 0xd8, png: bytes[1] === 0x50 };
    };
    const q90 = await exportTo('scene-q90.jpg');
    await setRange('[data-role="quality"]', 30);
    await wait(150);
    const q30 = await exportTo('scene-q30.jpg');
    await capture('image-edits-export.png');
    const [ww, wh] = want.split('x').map(Number);
    check('image: Export as JPEG writes the edited picture at its size, and quality 30 makes a smaller file than 90',
      q90.jpeg && q30.jpeg && q90.width === ww && q90.height === wh && q30.width === ww && q30.size < q90.size * 0.75,
      JSON.stringify({ q90, q30 }));
    await setRange('[data-role="quality"]', 95);
    await wait(150);
    const q95 = await exportTo('scene-q95.jpg');
    await setSelect('[data-role="max-size"]', 100);
    await wait(150);
    const capped = await exportTo('scene-capped.jpg');
    check('image: a size cap of 100 KB brings a JPEG that is larger at quality 95 under it, at the same dimensions',
      q95.size > 100 * 1024 && capped.jpeg && capped.size > 0 && capped.size <= 100 * 1024 && capped.width === ww,
      JSON.stringify({ q95, capped }));
    await setSelect('[data-role="max-size"]', 0);
    await js(`document.querySelector('[data-format="png"]')?.click(), 1`);
    await setSelect('[data-role="long-side"]', 320);
    await wait(150);
    const small = await exportTo('scene-small.png');
    check('image: Export as PNG with the longest side at 320 writes a PNG 320 wide, the shape kept', small.png && small.width === 320 && Math.abs(small.height - Math.round((320 * wh) / ww)) <= 1, JSON.stringify(small));

    // I4: Red eye, one click on the picture, recorded as an edit.
    await tab('Filters');
    await click('Red eye');
    await until(() => js(`Boolean(document.querySelector('.im-draw.tool-redeye'))`), 'the red-eye tool', 4000).catch(() => {});
    await js(`(() => { const layer = document.querySelector('.im-draw'); const r = layer.getBoundingClientRect(); layer.dispatchEvent(new MouseEvent('mousedown', { clientX: r.left + r.width / 2, clientY: r.top + r.height / 2, bubbles: true, button: 0 })); return 1; })()`);
    await until(async () => (await ops()).includes('redeye'), 'the red-eye spot', 4000).catch(() => {});
    await setRange('[data-slider="sharpen"] input', 40);
    await settled('the sharpened picture', 10000);
    await capture('image-edits-filters.png');
    check('image: Red eye records the spot clicked as an edit, and Sharpen is on the Filters tab', (await ops()).includes('redeye'), JSON.stringify(await ops()));

    // Undo takes the last edit back, one at a time (a slider is an undo step
    // of its own since a picture with no layers takes its sliders back one
    // at a time): first the Sharpen just set, then the red-eye spot.
    const count = (await ops()).length;
    const sharpenAt = () => js(`(() => { const i = document.querySelector('[data-slider="sharpen"] input'); return i ? Number(i.value) : null; })()`);
    await js(`document.body.focus(), 1`);
    await press(wc, 'z', { modifiers: ['control'] });
    await until(async () => (await sharpenAt()) === 0, 'the sharpen undone', 3000).catch(() => {});
    const firstUndo = { sharpen: await sharpenAt(), edits: (await ops()).length };
    await js(`document.body.focus(), 1`);
    await press(wc, 'z', { modifiers: ['control'] });
    await until(async () => (await ops()).length === count - 1, 'the red-eye spot undone', 3000).catch(() => {});
    const secondUndo = await ops();
    check('image: Ctrl+Z takes the last edit back',
      firstUndo.sharpen === 0 && firstUndo.edits === count && secondUndo.length === count - 1 && !secondUndo.includes('redeye'),
      `sharpen 40 → ${firstUndo.sharpen} with ${count} → ${firstUndo.edits} edits; then ${JSON.stringify(secondUndo)}`);

    const complaints = await errorsIn(win);
    check('image: the quick edits report nothing', complaints.length === 0, complaints.join(' | ') || 'nothing reported');

    // I5: Paste into an empty Image window opens the clipboard's picture.
    await writeImage(noisyPicture(90, 60, 3));
    const empty = await open('image');
    const ejs = (code) => empty.webContents.executeJavaScript(code);
    await until(() => ejs(`Boolean(document.querySelector('.rw-empty'))`), 'the empty window', 6000).catch(() => {});
    await ejs(`((list) => list.find((b) => ${labelKeyed("Paste")}(b)) || list.find((b) => b.textContent.trim() === 'Paste'))([...document.querySelectorAll('.rw-btn')])?.click(), 1`);
    await until(() => ejs(`document.querySelector('.im-canvas-wrap')?.dataset.result === '90x60'`), 'the pasted picture', 8000).catch(() => {});
    const pasted = await ejs(`({ result: document.querySelector('.im-canvas-wrap')?.dataset.result || '', title: document.title })`);
    check('image: Paste opens the clipboard\'s picture as a new picture', pasted.result === '90x60', JSON.stringify(pasted));

    await verifyImageKeepsEdits({ open, check, until, wait, press }, { root });
  } catch (err) {
    check('image: the quick-edit checks ran', false, err?.message || String(err));
  } finally {
    await clipboard().writeText(keptText || '');
  }
}
