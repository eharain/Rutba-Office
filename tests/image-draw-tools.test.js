// Image's Draw tools: the options bar speaks of the tool in hand (B281). The
// components are built from their own source and called without a window: React
// keeps nothing between calls here, so each call is given its state.

import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { createRequire } from 'node:module';
import { buildSync } from 'esbuild';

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
