// What is asked before Go live, and said over the picture before it: a new
// session while setups are saved (S80), and a scene whose camera is left out
// because the camera is off (S78). The question's own window is looked at in
// verify-broadcast-live.js.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { addItem, emptyStack, updateItem } from '../packages/studio/src/stack.js';

const studio = path.join(path.dirname(fileURLToPath(import.meta.url)), '../apps/desktop/renderer/studio');
const out = await esbuild.build({
  stdin: { contents: "export * from './before-live.js';", resolveDir: studio, loader: 'js' }, outfile: 'm.mjs',
  bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent', loader: { '.js': 'jsx' }, jsx: 'automatic', external: ['react', 'react-dom'],
});
const { questionBefore, hiddenCamera, showsScreen, CameraOffNote } = await import(`data:text/javascript;base64,${Buffer.from(out.outputFiles.find((f) => f.path.endsWith('.mjs')).text.replace(/from "(react[^"]*)"/g, (m, n) => `from "${import.meta.resolve(n)}"`)).toString('base64')}`);

const scene = (more = {}, camera = true) => {
  const { stack } = addItem({ ...emptyStack(), items: [] }, { kind: camera ? 'camera' : 'title', text: 'T' });
  return { ...stack, video: 'on', cameraOff: true, ...more };
};
const NEW = { clean: true };
const SAVED = { id: 's1', name: 'Shop', clean: false };

test('a new session with setups saved is asked about; one arranged, one opened by a tool, a saved setup or no setups is not', () => {
  const stack = scene({ cameraOff: false });
  assert.equal(questionBefore({ stack, setup: NEW, count: 2 }), 'setups');
  assert.equal(questionBefore({ stack, setup: NEW, count: 0 }), null, 'nothing to open');
  assert.equal(questionBefore({ stack, setup: NEW, count: 2, changed: true }), null, 'the person arranged it');
  assert.equal(questionBefore({ stack, setup: { ...NEW, tools: true }, count: 2 }), null);
  assert.equal(questionBefore({ stack, setup: SAVED, count: 2 }), null);
  assert.equal(questionBefore({ stack, setup: null, count: 2 }), null, 'before the setup is read');
});

test('a scene whose camera is left out is asked about: only when the camera is in the frame, switched off, and the picture is on', () => {
  const ask = (stack) => questionBefore({ stack, setup: SAVED, count: 2 });
  assert.equal(ask(scene()), 'camera');
  assert.equal(ask(scene({ cameraOff: false })), null);
  assert.equal(ask(scene({}, false)), null, 'no camera in it');
  assert.equal(ask(scene({ video: 'off' })), null, 'no picture at all is another matter');
  const out1 = scene();
  assert.equal(ask(updateItem(out1, out1.items[0].id, { on: false })), null, 'a camera not in the frame');
});

test('the setups are asked about first, then the camera, and neither again once answered', () => {
  const p = { stack: scene(), setup: NEW, count: 1 };
  assert.equal(questionBefore({ ...p, asked: {} }), 'setups');
  assert.equal(questionBefore({ ...p, asked: { setups: true } }), 'camera');
  assert.equal(questionBefore({ ...p, asked: { setups: true, camera: true } }), null);
});

test('the whole screen is only said to be shown when one is', () => {
  const { stack } = addItem({ ...emptyStack(), items: [] }, { kind: 'screen' });
  assert.equal(showsScreen({ ...stack, video: 'on' }), true);
  assert.equal(showsScreen({ ...stack, video: 'off' }), false);
  assert.equal(showsScreen(scene()), false);
});

test('the line over the picture is there with its button while the camera is left out, and not otherwise', () => {
  const draw = (stack) => renderToStaticMarkup(createElement(CameraOffNote, { stack, onTurnOn() {} }));
  const said = draw(scene());
  assert.match(said, /The camera is off, so this scene is shown without it\./);
  assert.match(said, /<button[^>]*>Turn the camera on<\/button>/);
  assert.equal(draw(scene({ cameraOff: false })), '');
  assert.equal(draw(scene({}, false)), '');
  assert.equal(hiddenCamera(null), null);
});
