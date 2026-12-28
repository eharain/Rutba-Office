// Urdu in Nastaliq (S37): a title's or a caption's face, chosen from a list
// that offers Noto Nastaliq Urdu (it comes with the font-aran pack; Office
// ships no fonts); an Urdu caption drawn right to left in that face, its
// lines far enough apart for Nastaliq; the faces a project names loaded
// before it is drawn; and every installed pack's faces loaded in every
// window, so the face draws in a window in English too.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import '../packages/studio/src/toolset.js';
import { buildPlan, paintFrame, isNastaliq, lineGapOf } from '../packages/studio/src/index.js';
import { emptyProject, planPatches } from '../packages/studio/src/project.js';
import { NASTALIQ, TEXT_FONTS, familiesIn, fontHere, loadFamilies, onFacesChanged } from '../apps/desktop/renderer/apps/video/fonts.js';
import { windowFaces, windowFonts, fontSlots } from '../packages/office-shell/src/electron/language-fonts.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');

/** A canvas that writes down each line of words drawn, with the face, direction and alignment it was drawn in. */
function wordsCanvas() {
  const drawn = [];
  const stack = [];
  let st = { font: '', direction: 'ltr', textAlign: 'start' };
  const ctx = {
    canvas: { width: 640, height: 360 },
    save() { stack.push({ ...st }); },
    restore() { if (stack.length) st = stack.pop(); },
    measureText: (s) => ({ width: String(s).length * 9 }),
    fillText(text, x, y) { drawn.push({ text, x, y, ...st }); },
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
    createLinearGradient: () => ({ addColorStop() {} }),
    createRadialGradient: () => ({ addColorStop() {} }),
  };
  for (const k of ['font', 'direction', 'textAlign']) Object.defineProperty(ctx, k, { get: () => st[k], set: (v) => { st[k] = v; } });
  const proxy = new Proxy(ctx, { get: (o, k) => (k in o ? o[k] : () => {}), set: (o, k, v) => { o[k] = v; return true; } });
  return { canvas: { width: 640, height: 360, getContext: () => proxy }, ctx: proxy, drawn };
}

const URDU = 'یہ ہماری نئی دکان کا پہلا دن ہے اور آپ سب کو دعوت ہے کہ آئیں اور دیکھیں';

function drawnWith(patch) {
  const doc = { ...emptyProject(), options: { ...emptyProject().options, frame: { width: 640, height: 360 } }, patches: [patch] };
  const c = wordsCanvas();
  const plan = buildPlan({ canvas: c.canvas, images: [], options: doc.options, layerPatches: planPatches(doc), videos: {}, assets: {} });
  paintFrame(c.ctx, plan, 3);
  return { drawn: c.drawn.filter((d) => d.text && d.text.trim()), plan };
}
const steps = (drawn) => drawn.slice(1).map((d, i) => Math.round(d.y - drawn[i].y));

test('the faces offered: the usual ones and Noto Nastaliq Urdu; a project\'s faces named once each', () => {
  assert.equal(NASTALIQ, 'Noto Nastaliq Urdu');
  assert.ok(TEXT_FONTS.includes('Segoe UI') && TEXT_FONTS.at(-1) === NASTALIQ);
  assert.equal(new Set(TEXT_FONTS).size, TEXT_FONTS.length);
  const doc = { patches: [
    { type: 'text', fontFamily: NASTALIQ }, { type: 'caption', fontFamily: ' Georgia ' },
    { type: 'caption', fontFamily: NASTALIQ }, { type: 'image', fontFamily: 'Arial' }, { type: 'text' },
  ] };
  assert.deepEqual(familiesIn(doc), [NASTALIQ, 'Georgia']);
  assert.deepEqual(familiesIn({}), []);
});

test('whether this computer has a face: drawn in it, the words measure other than in the generic face alone', () => {
  const widths = { Here: 1.2, Gone: 1 };
  const measure = (font, text) => {
    const named = /"([^"]+)"/.exec(font)?.[1];
    return text.length * 10 * (named ? widths[named] ?? 1 : 1);
  };
  assert.equal(fontHere('Here', measure), true);
  assert.equal(fontHere('Gone', measure), false);
  assert.equal(fontHere('', measure), true, 'the usual face is always here');
  let asked = '';
  fontHere(NASTALIQ, (font, text) => { asked = text; return 1; });
  assert.match(asked, /[ےڈ]/, 'Nastaliq is tried on the Urdu letters only it draws in its style');
});

test('a face that arrives while its line says it is not here is told of: loaded by the page, or added to the computer while another window had the focus (B290)', () => {
  const fonts = new EventTarget();
  const win = new EventTarget();
  let told = 0;
  const stop = onFacesChanged(() => { told += 1; }, { fonts, win });
  assert.equal(told, 0, 'nothing has changed yet');
  fonts.dispatchEvent(new Event('loadingdone'));
  assert.equal(told, 1);
  win.dispatchEvent(new Event('focus'));
  assert.equal(told, 2);
  stop();
  fonts.dispatchEvent(new Event('loadingdone'));
  win.dispatchEvent(new Event('focus'));
  assert.equal(told, 2, 'no longer told once the properties are closed');
  // A page with neither is no error.
  onFacesChanged(() => {}, { fonts: null, win: null })();
  // The Font row looks again each time.
  const row = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(row, /onFacesChanged\(\(\) => setFaces/);
  assert.match(row, /fontHere\(family, canvasMeasure\(\)\), \[family, faces\]/);
});

test('the faces a project names are loaded before drawing; one this computer lacks is no error', async () => {
  const asked = [];
  const fonts = {
    load: async (font) => {
      asked.push(font);
      if (font.includes('Broken')) throw new Error('bad file');
      return font.includes(NASTALIQ) ? [{ family: NASTALIQ }] : [];
    },
  };
  assert.deepEqual(await loadFamilies([NASTALIQ, 'Segoe UI', 'Broken'], fonts), [NASTALIQ]);
  assert.deepEqual(asked, [`40px "${NASTALIQ}"`, '40px "Segoe UI"', '40px "Broken"']);
  assert.deepEqual(await loadFamilies([NASTALIQ], undefined), []);
  assert.deepEqual(await loadFamilies([], fonts), []);
});

test('a Nastaliq face: its lines stand nearly twice its size apart; any other face as before', () => {
  assert.equal(isNastaliq(NASTALIQ), true);
  assert.equal(isNastaliq('Jameel Noori Nastaleeq'), true);
  assert.equal(isNastaliq('Segoe UI'), false);
  assert.equal(lineGapOf(NASTALIQ, 1.25), 1.9);
  assert.equal(lineGapOf('Arial', 1.25), 1.25);
  assert.equal(lineGapOf(NASTALIQ, 2.2), 2.2);
});

test('an Urdu caption in Nastaliq: drawn right to left, from the right, in its face, its lines further apart', () => {
  const patch = { id: 'cap', type: 'caption', text: URDU, reveal: 'all', fontFamily: NASTALIQ, timing: { start: 0, end: 10 } };
  const { drawn, plan } = drawnWith(patch);
  assert.equal(plan.layers.find((l) => l.id === 'cap').fontFamily, NASTALIQ);
  assert.ok(drawn.length >= 2, `${drawn.length} lines`);
  for (const d of drawn) {
    assert.match(d.font, /^500 \d+px "Noto Nastaliq Urdu", "Segoe UI"/);
    assert.equal(d.direction, 'rtl');
    assert.equal(d.textAlign, 'right');
    assert.ok(d.x > 320, 'from the right edge');
  }
  assert.equal(drawn.map((d) => d.text).join(' ').replace(/\s+/g, ' ').trim(), URDU, 'every word, in order');
  const size = Number(/(\d+)px/.exec(drawn[0].font)[1]);
  for (const s of steps(drawn)) assert.ok(Math.abs(s - Math.round(size * 1.9)) <= 1, `${s} apart at ${size}px`);
  // The same caption in the usual face: its lines as close as they always were.
  const usual = drawnWith({ ...patch, fontFamily: undefined }).drawn;
  assert.doesNotMatch(usual[0].font, /Nastaliq/);
  for (const s of steps(usual)) assert.ok(s < size * 1.5, `${s} apart in the usual face`);
});

test('an Urdu title in Nastaliq: its face, right to left, its two lines further apart', () => {
  const { drawn, plan } = drawnWith({ id: 'title', type: 'text', text: 'خوش آمدید\nرتبہ آفس', fontFamily: NASTALIQ, sizeFrac: 0.05, timing: { start: 0, end: 10 } });
  const layer = plan.layers.find((l) => l.id === 'title');
  assert.equal(layer.rtl, true);
  assert.match(layer.font, /"Noto Nastaliq Urdu"/);
  assert.equal(drawn.length, 2);
  assert.ok(drawn.every((d) => d.direction === 'rtl' && /Nastaliq/.test(d.font)));
  assert.equal(steps(drawn)[0], Math.round(layer.sizePx * 1.9));
});

test('every installed pack\'s faces are loaded in every window; only the window\'s own language puts one in its words', () => {
  const packFaces = [
    { pack: 'font-aran', family: NASTALIQ, rel: 'NotoNastaliqUrdu.ttf', first: true },
    { pack: 'font-hebr', family: 'Noto Sans Hebrew', rel: 'NotoSansHebrew.ttf' },
  ];
  const urlOf = (f) => `rutba://app/addons/${f.pack}/${f.rel}`;
  const english = windowFonts('en', { packFaces, urlOf });
  assert.deepEqual(english, []);
  assert.deepEqual(windowFaces(english, packFaces, urlOf).map((f) => f.family), [NASTALIQ, 'Noto Sans Hebrew']);
  assert.deepEqual(fontSlots(english), { first: '', last: '' }, 'an English window\'s own words keep their faces');
  const urdu = windowFonts('ur', { packFaces, urlOf });
  const faces = windowFaces(urdu, packFaces, urlOf);
  assert.deepEqual(faces.map((f) => f.url), [urlOf(packFaces[0]), urlOf(packFaces[1])], 'each once');
  assert.equal(fontSlots(urdu).first, `"${NASTALIQ}",`);
  assert.deepEqual(windowFaces([{ family: 'Jameel Noori Nastaleeq', url: null, first: true }], [], urlOf), [], 'a computer\'s own face is not loaded');
});

test('wired: the font row on titles and captions, loaded before the stage and Export draw, every pack face to every window', () => {
  const insp = read('apps/desktop/renderer/apps/video/inspector.js');
  assert.match(insp, /function FontRow\(\{ clip, set \}\)/);
  assert.equal(insp.match(/<FontRow clip=\{clip\} set=\{set\} \/>/g).length, 2, 'on a title and on a caption');
  assert.match(insp, /set\(t\('common\.font'\), \{ fontFamily: e\.target\.value \|\| undefined \}\)/);
  assert.match(read('apps/desktop/renderer/apps/video/index.js'), /loadFamilies\(familiesKey\.split\('\\n'\)\)/);
  assert.match(read('apps/desktop/renderer/apps/video/export.js'), /const started = performance\.now\(\);\s*\/\/[^\n]*\s*await loadFamilies\(familiesIn\(doc\)\);/);
  assert.match(read('apps/desktop/main/main.js'), /const faces = windowFaces\(list, packFacesNow\(\), urlOf\);/);
  assert.match(read('packages/office-shell/src/electron/language-fonts.js'), /Office ships no fonts/);
});
