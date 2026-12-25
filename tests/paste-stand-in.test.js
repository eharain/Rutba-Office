// The browser's own paste in a check run carries the run's clipboard, not the person's
// (apps/desktop/main/paste-stand-in.js, B203).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';
import { isPaste, partsOf, pasteScript, standInPaste } from '../apps/desktop/main/paste-stand-in.js';
import { fakeClipboard } from '../packages/office-shell/src/electron/machine-fakes.js';

const MAIN = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'apps', 'desktop', 'main');
const read = (f) => fs.readFileSync(path.join(MAIN, f), 'utf8');

/** A page with one box holding the keys: `takes` names the events its own code prevents. */
function page({ box = { tagName: 'DIV', isContentEditable: true }, takes = [] } = {}) {
  const heard = [];
  const put = [];
  const listeners = new Set();
  class Carried {
    constructor() { this.held = {}; this.files = []; this.items = { add: (f) => this.files.push(f) }; }
    setData(type, words) { this.held[type] = words; }
  }
  const made = (kind) => class { constructor(type, init) { Object.assign(this, init, { kind, type, isTrusted: false }); } };
  Object.assign(box, {
    dispatchEvent(e) {
      for (const f of listeners) if (e.type === 'paste') f(e);
      const data = e.clipboardData || e.dataTransfer;
      heard.push({ type: e.type, inputType: e.inputType, held: data.held, files: data.files.map((f) => `${f.name} ${f.type} ${f.size}`) });
      return !takes.includes(e.type);
    },
  });
  const window = {
    addEventListener: (type, f, capture) => { assert.deepEqual([type, capture], ['paste', true], 'before anything on the page has it'); listeners.add(f); },
    removeEventListener: (_type, f) => listeners.delete(f),
  };
  const context = vm.createContext({
    window, atob, TextDecoder, Uint8Array, File, DataTransfer: Carried,
    ClipboardEvent: made('clipboard'), InputEvent: made('input'),
    document: { activeElement: box, execCommand: (name, _ui, words) => put.push([name, words]) },
  });
  return {
    heard, put, listeners,
    wc: { executeJavaScript: async (code) => vm.runInContext(code, context) },
    /** The browser's paste, holding what the person copied: any reading of it is a fault. */
    browserPastes() {
      const done = [];
      const event = {
        type: 'paste', isTrusted: true, target: box,
        get clipboardData() { throw new Error("the person's clipboard was read"); },
        preventDefault: () => done.push('prevented'),
        stopImmediatePropagation: () => done.push('stopped'),
      };
      for (const f of [...listeners]) f(event);
      return done.sort().join(' ');
    },
  };
}

const item = (parts) => ({ types: Object.keys(parts), getType: async (type) => new Blob([parts[type]], { type }) });
async function holding(...items) {
  const clip = fakeClipboard();
  await clip.write(items.map(item));
  return clip;
}

test('the paste the browser makes is stopped at the window, and the page is given the run\'s own clipboard', async () => {
  const p = page({ takes: ['beforeinput'] });
  const clip = await holding({ 'text/plain': 'héllo </script>', 'text/html': '<b>héllo</b>' });
  assert.equal(await standInPaste(p.wc, clip), true);
  assert.equal(p.browserPastes(), 'prevented stopped');
  const held = { 'text/plain': 'héllo </script>', 'text/html': '<b>héllo</b>' };
  assert.deepEqual(p.heard, [
    { type: 'paste', inputType: undefined, held, files: [] },
    { type: 'beforeinput', inputType: 'insertFromPaste', held, files: [] },
  ]);
  assert.deepEqual(p.put, [], 'the page took it, so the browser puts nothing in');
});

test('a picture comes as a file, as the browser gives it, with no words beside it', async () => {
  const p = page({ takes: ['beforeinput'] });
  await standInPaste(p.wc, await holding({ 'image/png': new Uint8Array([137, 80, 78, 71]) }));
  p.browserPastes();
  assert.deepEqual(p.heard.map((h) => [h.type, h.held, h.files]), [['paste', {}, ['image.png image/png 4']], ['beforeinput', {}, ['image.png image/png 4']]]);
});

test('Ctrl+Shift+V carries the words alone', async () => {
  const p = page();
  await standInPaste(p.wc, await holding({ 'text/plain': 'words', 'text/html': '<b>words</b>' }), { plain: true });
  p.browserPastes();
  assert.deepEqual(p.heard[0].held, { 'text/plain': 'words' });
  assert.deepEqual(p.put, [['insertText', 'words']]);
});

test('what the browser does next: nothing after a page that took the paste, the words in a text box, nothing where nothing is written', async () => {
  const clip = await holding({ 'text/plain': 'words' });
  const taken = page({ takes: ['paste'] });
  await standInPaste(taken.wc, clip);
  taken.browserPastes();
  assert.deepEqual([taken.heard.length, taken.put], [1, []]);
  const box = page({ box: { tagName: 'INPUT' } });
  await standInPaste(box.wc, clip);
  box.browserPastes();
  assert.deepEqual([box.heard.map((h) => h.type), box.put], [['paste'], [['insertText', 'words']]]);
  const list = page({ box: { tagName: 'DIV', isContentEditable: false } });
  await standInPaste(list.wc, clip);
  list.browserPastes();
  assert.deepEqual([list.heard.map((h) => h.type), list.put], [['paste'], []]);
});

test('each paste carries what the clipboard holds then, once', async () => {
  const p = page({ takes: ['paste'] });
  await standInPaste(p.wc, await holding({ 'text/plain': 'first' }));
  await standInPaste(p.wc, await holding({ 'text/plain': 'second' }));
  assert.equal(p.listeners.size, 1);
  p.browserPastes();
  assert.deepEqual(p.heard.map((h) => h.held), [{ 'text/plain': 'second' }]);
});

test('in the machine lane, where the computer\'s clipboard is the one in use, nothing is put in the way and nothing is read', async () => {
  const wc = { executeJavaScript: () => assert.fail('the page was touched') };
  const system = { kind: 'system', read: () => assert.fail('the clipboard was read') };
  assert.equal(await standInPaste(wc, system), false);
});

test('which keys are a paste, and the script holds together with nothing on the clipboard', async () => {
  assert.equal(isPaste('V', ['control']), true);
  assert.equal(isPaste('v', ['control', 'shift']), true);
  assert.equal(isPaste('V'), false);
  assert.equal(isPaste('V', ['alt', 'shift']), false);
  assert.equal(isPaste('C', ['control']), false);
  assert.deepEqual(await partsOf(fakeClipboard()), []);
  new vm.Script(pasteScript([]));
});

test('every paste a check sends goes through the stand-in', () => {
  const apps = read('verify-apps.js');
  const press = /async function press\([\s\S]*?\n\}/.exec(apps)?.[0] || '';
  const before = press.indexOf('await standInPaste(wc, clipboard()');
  assert.ok(/if \(isPaste\(keyCode, modifiers\)\)/.test(press) && before > 0 && before < press.indexOf('sendInputEvent'), 'press() gives the page the run\'s clipboard before the key goes');
  let presses = 0;
  let pastes = 0;
  for (const file of fs.readdirSync(MAIN).filter((f) => /^verify.*\.js$/.test(f))) {
    const lines = read(file).split(/\r?\n/);
    lines.forEach((line, i) => {
      const at = `${file}:${i + 1}`;
      if (/\w\((?:[\w.]+, )?'V'(?:, (?:\{|\[)|\))/.test(line)) {
        presses += 1;
        assert.match(line, /\bpress\([\w.]+, 'V', \{ modifiers: \[/, `${at} presses V by a key helper of its own`);
        assert.match(read(file), /export async function \w+\(\{[^}]*\bpress\b[^}]*\}|\}, \{[^}]*\bpress\b[^}]*\}\) \{/, `${file} is given press() by verify-apps.js`);
      }
      if (/webContents\.paste(?:AndMatchStyle)?\(\)|\bwc\.paste(?:AndMatchStyle)?\(\)/.test(line)) {
        pastes += 1;
        assert.match(lines.slice(Math.max(0, i - 3), i).join('\n'), /await standInPaste\(/, `${at} asks the browser to paste with nothing put in its way`);
      }
    });
  }
  // The scan finds what is there today: with neither, it would hold nothing.
  assert.ok(presses >= 8 && pastes >= 1, `${presses} presses, ${pastes} pastes`);
});
