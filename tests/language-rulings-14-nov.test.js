// B23 (2.29.0): the owner's two rulings of 14 November, in the shared code.
//
// D-2026-11-14-22: with no language pack, a menu or list item shows its key's
// name, and its full key as a tip, as every other element does. An item may
// show the person's own words (a file named "save"), so it never takes a call
// as it is drawn: once the draw is committed it takes a call of its words that
// no element the code draws took.
//
// D-2026-11-14-21: apps are branded by their English names in every language.
// The registry's names stay English, a pack's own word kept beside them; a
// window titled with its app's name shows the English name; the tray and a
// notification with nobody named say the English name.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';
import { t, setBare, setLanguage, endDraw, awaitCall, callWaiting, labelOfCall } from '@rutba/office-ui/messages';

const here = path.dirname(fileURLToPath(import.meta.url));
const read = (rel) => fs.readFileSync(path.join(here, '..', rel), 'utf8');
const nextTask = () => new Promise((resolve) => setTimeout(resolve, 5));

test('with no pack, a menu item waiting for its call takes the one no element took, once the draw is committed (D-2026-11-14-22)', async () => {
  await nextTask();
  setLanguage('en');
  setBare(true);
  try {
    const shown = t('common.close');
    assert.equal(shown, 'close');
    assert.equal(callWaiting(shown), true);
    let took = null;
    awaitCall(shown, (label) => { took = label; });
    assert.equal(took, null, 'nothing is taken as the item is drawn');
    endDraw();
    assert.deepEqual(took, { key: 'common.close', scope: 'common', name: 'close', bare: true });
    assert.equal(callWaiting(shown), false, 'taken, so gone');
  } finally {
    setBare(null);
  }
});

test('with no pack, a list item "save" beside a Save button finds the button took the call, and gets no key', async () => {
  await nextTask();
  setLanguage('en');
  setBare(true);
  try {
    const shown = t('common.save');
    // The button takes its call as it is drawn.
    assert.equal(labelOfCall(shown)?.key, 'common.save');
    assert.equal(callWaiting('save'), false);
    // A file named "save" in a list: it waits, and nothing is left to take.
    let took = null;
    awaitCall('save', (label) => { took = label; });
    endDraw();
    assert.equal(took, null);
  } finally {
    setBare(null);
  }
});

test('with no pack, items take the calls left in the order they were drawn, and a wait from an earlier task is gone', async () => {
  await nextTask();
  setLanguage('en');
  setBare(true);
  try {
    t('common.close');
    t('common.close');
    const took = [];
    awaitCall('close', (l) => took.push(['first', l.key]));
    awaitCall('close', (l) => took.push(['second', l.key]));
    awaitCall('close', (l) => took.push(['third', l.key]));
    endDraw();
    assert.deepEqual(took, [['first', 'common.close'], ['second', 'common.close']], 'two calls, two items; the third is the person\'s own words');

    // An item drawn in a draw never committed (written to text) leaves no wait into a later task.
    let stale = null;
    awaitCall('close', (l) => { stale = l; });
    await nextTask();
    t('common.close');
    endDraw();
    assert.equal(stale, null);
  } finally {
    setBare(null);
  }
});

test('the kit: a menu item and a list item wait for their call with no pack, and show the key\'s name cut to fit with the full key as their tip', () => {
  const index = read('packages/office-ui/src/index.js');
  assert.match(index, /awaitCall\(/);
  assert.match(index, /callWaiting\(/);
  assert.match(index, /rw-menu-label\$\{itemMarks\[i\]\?\.bare \? ' bare' : ''\}/);
  const css = read('packages/office-ui/src/theme.css');
  assert.match(css, /\.rw-menu-label\.bare \{[^}]*text-overflow: ellipsis;/);
});

let bundles = 0;
/** The registry's words bundled for node, with the messages module they read. */
async function registryWords() {
  const out = await esbuild.build({
    stdin: {
      contents: "export { registryInLanguage, brandName, appInSentence, localAppWord } from './apps/desktop/renderer/registry-words.js';"
        + " export { APPS } from '@rutba/office-formats/registry';"
        + " export { registerCatalogue, setLanguage, setBare } from './packages/office-ui/src/messages.js';",
      resolveDir: path.join(here, '..'),
      loader: 'js',
    },
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    loader: { '.js': 'jsx', '.css': 'empty' },
    jsx: 'automatic',
    external: ['react', 'react-dom', 'react/jsx-runtime'],
  });
  const file = path.join(here, '..', 'node_modules', `.language-rulings-${process.pid}-${(bundles += 1)}.mjs`);
  fs.writeFileSync(file, out.outputFiles[0].text);
  try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
}

test('apps keep their English names in every language, a pack\'s own word kept beside them (D-2026-11-14-21)', async () => {
  const w = await registryWords();
  w.setLanguage('en');
  w.registryInLanguage();
  assert.equal(w.APPS.mail.short, 'Mail');
  assert.equal(w.APPS.mail.name, 'Rutba Mail');
  assert.equal(w.APPS.mail.local, '', 'English has no word of its own for Mail');

  // No pack at all: the key's name is the English name in other letters, not a local word.
  w.setBare(true);
  try {
    w.registryInLanguage();
    assert.equal(w.APPS.sheets.short, 'Worksheets');
    assert.equal(w.APPS.sheets.local, '');
    assert.equal(w.brandName('worksheets', 'sheets'), 'Worksheets', 'a window titled with the key\'s name shows the English name');
  } finally {
    w.setBare(null);
  }

  w.registerCatalogue('ur', { Mail: 'میل', Worksheets: 'ورک شیٹس', 'Rutba Worksheets': 'رتبہ ورک شیٹس' });
  w.setLanguage('ur');
  try {
    w.registryInLanguage();
    assert.equal(w.APPS.mail.short, 'Mail', 'a short label: the English name alone');
    assert.equal(w.APPS.mail.name, 'Rutba Mail');
    assert.equal(w.APPS.mail.local, 'میل', 'the pack\'s word kept beside it');
    assert.equal(w.appInSentence('mail'), 'Mail');
    assert.equal(w.appInSentence('mail', { withLocal: true }), 'Mail (میل)', 'in a sentence that needs it, the local word beside the English');
    assert.equal(w.appInSentence('talk', { withLocal: true }), 'Talk', 'no local word, none added');
    // The title bar: a window titled with its app's word in the pack shows the English name.
    assert.equal(w.brandName('ورک شیٹس', 'sheets'), 'Worksheets');
    assert.equal(w.brandName('رتبہ ورک شیٹس', 'sheets'), 'Rutba Worksheets');
    // Only that window's app: another app's word, or a document's own name, stays as it is.
    assert.equal(w.brandName('ورک شیٹس', 'mail'), 'ورک شیٹس');
    assert.equal(w.brandName('Budget 2027.xlsx', 'sheets'), 'Budget 2027.xlsx');
    assert.equal(w.brandName('', 'sheets'), '');
    assert.equal(w.brandName(undefined, 'sheets'), undefined);
  } finally {
    w.setLanguage('en');
  }
});

test('the shared places that draw an app\'s name: the title bar, the tray and a notification with nobody named', () => {
  const shell = read('apps/desktop/renderer/shell.js');
  assert.match(shell, /const title = brandName\(given, app\?\.key\);/);
  const tray = read('packages/office-shell/src/electron/tray.js');
  assert.match(tray, /const APP_NAMES = \{ talk: 'Talk', mail: 'Mail', calendar: 'Calendar' \};/);
  assert.doesNotMatch(tray, /t\('common\.(talk|mail|calendar)'\)/);
  const notifier = read('packages/office-shell/src/electron/notifier.js');
  assert.match(notifier, /const who = from \|\| 'Talk';/);
});
