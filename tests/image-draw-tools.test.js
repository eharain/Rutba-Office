// Image's Draw tools: the options bar speaks of the tool in hand (B281), and a
// press with the Curve bends the line just drawn wherever it lands (B286). A
// layer is made the size asked for (B287). The components are built from their
// own source and called without a window: React keeps nothing between calls
// here, so each call is given the mark as it stands.

import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { createRequire } from 'node:module';
import { buildSync } from 'esbuild';
import { resizePatch } from '../packages/studio/src/index.js';

const root = path.join(import.meta.dirname, '..');
const image = path.join(root, 'apps', 'desktop', 'renderer', 'apps', 'image');

/** What a module of Image's exports, with React and the window's controls stood in for. */
function load(file) {
  const { outputFiles } = buildSync({
    entryPoints: [path.join(image, file)], bundle: true, write: false, format: 'cjs', platform: 'node', jsx: 'transform',
    loader: { '.js': 'jsx' }, external: ['react', '@rutba/office-ui'], logLevel: 'silent',
  });
  const React = {
    createElement: (type, props, ...children) => ({ type, props: { ...props, children } }), Fragment: 'fragment',
    useRef: (v) => ({ current: v }), useState: (v) => [v, () => {}], useEffect() {}, useMemo: (f) => f(), useCallback: (f) => f,
  };
  const ui = new Proxy({ t: (key) => key }, { get: (o, k) => o[k] ?? k });
  const module = { exports: {} };
  const real = createRequire(import.meta.url);
  new Function('module', 'exports', 'require', outputFiles[0].text)(module, module.exports, (id) => (id === 'react' ? Object.assign(React, { default: React }) : id === '@rutba/office-ui' ? ui : real(id)));
  return module.exports;
}

const every = (node, out = []) => {
  if (Array.isArray(node)) node.forEach((n) => every(n, out));
  else if (node != null && typeof node === 'object') { out.push(node); every(node.props?.children, out); } else if (typeof node === 'string') out.push(node);
  return out;
};
const words = (node) => every(node).filter((n) => typeof n === 'string');

test('the options bar names the Draw tool in hand and says how it is used, not how Move is (B281)', () => {
  const { OptionsBar, DEFAULT_OPTIONS } = load('tools.js');
  const bar = (props) => OptionsBar({ tool: 'move', options: DEFAULT_OPTIONS, onOptions() {}, act: {}, state: {}, ...props });
  const pencil = bar({ draw: { id: 'pencil', label: 'Pencil', icon: 'pencil', tip: 'Draw freehand' } });
  assert.deepEqual(words(pencil), ['Pencil', 'Draw freehand']);
  assert.equal(pencil.props['data-tool'], 'pencil');
  // With none in hand it is Move's, as it was.
  const move = bar({ draw: null });
  assert.ok(words(move).includes('image.tools.click-layer-picture'));
  assert.equal(move.props['data-tool'], 'move');
});

const LINE = { shape: 'curve', x1: 20, y1: 20, x2: 120, y2: 80, width: 4, colour: '#e0393e' };

/** The Draw layer over a mark, the mouse played on it: `press` is on the mark's frame, and goes on to the layer unless it is stopped. */
function stage(mark) {
  const { DrawLayer } = load('marks.js');
  const said = { drafts: [], committed: 0 };
  const heard = new Map();
  globalThis.window = { addEventListener: (k, f) => heard.set(k, f), removeEventListener: (k) => heard.delete(k) };
  let layer;
  const draw = (draft) => {
    layer = DrawLayer({ tool: 'curve', draft, scale: 1, style: {}, onDraft: (m) => said.drafts.push(m), onCommit: () => { said.committed += 1; } });
    layer.props.ref.current = { getBoundingClientRect: () => ({ left: 0, top: 0 }) };
    return every(layer).find((n) => n.props?.className === 'im-draft');
  };
  const press = (x, y, to = null) => {
    let stopped = false;
    const e = { button: 0, clientX: x, clientY: y, preventDefault() {}, stopPropagation() { stopped = true; } };
    const frame = draw(mark);
    frame.props.onMouseDown?.(e);
    if (!stopped) layer.props.onMouseDown(e);
    if (to) heard.get('mousemove')?.({ clientX: to[0], clientY: to[1] });
    heard.get('mouseup')?.({ clientX: x, clientY: y });
    return said;
  };
  return { press, frame: () => draw(mark) };
}

/** The point a bent curve passes through half way along. */
const middle = (m) => [(m.x1 + 2 * m.ctrl.x + m.x2) / 4, (m.y1 + 2 * m.ctrl.y + m.y2) / 4];

test('a press inside the box round a line just drawn with the Curve bends it to there, and leaves its ends (B286)', () => {
  const { drafts, committed } = stage(LINE).press(90, 40);
  assert.equal(committed, 0);
  assert.equal(drafts.length, 1);
  assert.deepEqual(middle(drafts[0]), [90, 40]);
  assert.deepEqual([drafts[0].x1, drafts[0].y1, drafts[0].x2, drafts[0].y2], [20, 20, 120, 80]);
  // Dragged on, the bend follows.
  assert.deepEqual(middle(stage(LINE).press(90, 40, [60, 70]).drafts.at(-1)), [60, 70]);
});

test('once it is bent, by a press or by its middle handle, a click there finishes it and a drag moves it', () => {
  for (const bent of [{ ...LINE, ctrl: { x: 110, y: 30 }, bent: true }, { ...LINE, ctrl: { x: 110, y: 30 } }]) {
    const click = stage(bent).press(90, 40);
    assert.deepEqual([click.committed, click.drafts.length], [1, 0]);
    const drag = stage(bent).press(90, 40, [100, 45]);
    assert.equal(drag.committed, 0);
    assert.deepEqual([drag.drafts.at(-1).x1, drag.drafts.at(-1).y1, drag.drafts.at(-1).ctrl.x], [30, 25, 120]);
  }
});

test('a kept curve picked up again is moved by its box, not bent', () => {
  const s = stage({ ...LINE, from: 2 }).press(90, 40, [100, 45]);
  assert.deepEqual([s.committed, s.drafts.at(-1).x1, s.drafts.at(-1).ctrl], [0, 30, undefined]);
});

/** A canvas 1600 by 900 and a picture layer on it, `fw` of its width, in its own shape. */
const PLAN = { W: 1600, H: 900, layers: [] };
const picture = (fw, x = 0, y = 0) => ({ id: 'p', type: 'image', fw, fx: x / 1600, fy: y / 900, x, y, w: 1600 * fw, h: 900 * fw });
const widthOf = (patch) => Math.round(patch.fw * 1600);

test('a layer as large as the canvas is made larger when a larger size is typed in Image, about its middle, and smaller when a smaller one is (B287)', () => {
  globalThis.document = { createElement: () => ({ getContext: () => ({}) }) };
  const { scaledAboutMiddle } = load('stage.js');
  const typed = (layer, width) => scaledAboutMiddle(PLAN, layer, { x: layer.x, y: layer.y, w: layer.w, h: layer.h }, width / layer.w);
  const large = typed(picture(1), 2720);
  assert.equal(widthOf(large), 2720);
  assert.deepEqual([Math.round(large.fx * 1600), Math.round(large.fy * 900)], [-560, -315]);
  assert.equal(widthOf(typed(picture(1.7, -560, -315), 1600)), 1600);
  assert.equal(widthOf(typed(picture(0.25), 20)), 20);
});

test('a corner pulled outwards never makes a layer smaller, nor one pushed inwards larger, in Video too, whose sizes stay in bounds (B287)', () => {
  const pulled = (layer, k, how) => resizePatch({}, PLAN, layer, 'se', k, how).fw;
  assert.equal(pulled(picture(1), 1.3), 1);
  assert.equal(pulled(picture(0.5), 3), 0.9);
  assert.equal(pulled(picture(0.02), 0.5), 0.02);
  assert.equal(pulled(picture(0.1), 0.1), 0.03);
  assert.equal(pulled(picture(1), 1.3, { free: true }), 1.3);
});
