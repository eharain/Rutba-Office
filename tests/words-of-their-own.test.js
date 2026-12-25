// A picture cut is not the clipboard's Cut, and the Trash of files is not
// Mail's deleted items: English has one word for each pair, other languages
// have two. Each place names the label with its own meaning, so a language
// pack can word it (B212, B213).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (file) => fs.readFileSync(path.join(root, file), 'utf8');
const { labels } = JSON.parse(read('packages/office-ui/src/catalogues/labels.json'));
const RENDERER = 'apps/desktop/renderer';

/** The files under a folder that call a label by this key. */
const callers = (dir, key) => fs.readdirSync(path.join(root, dir), { recursive: true })
  .map((f) => `${dir}/${String(f).split(path.sep).join('/')}`)
  .filter((f) => f.endsWith('.js') && read(f).includes(`'${key}'`));

test('a picture cut and a picture fade have labels of their own, apart from the clipboard\'s Cut', () => {
  assert.deepEqual(callers(`${RENDERER}/studio`, 'common.cut'), [], 'Recorder and Live Broadcast have no clipboard Cut');
  assert.match(read(`${RENDERER}/studio/live-panel.js`), /\['cut', t\('common\.straight-cut'\)\], \['fade', t\('common\.fade-between'\)\]/);
  const motion = read(`${RENDERER}/apps/slides/motion.js`);
  assert.doesNotMatch(motion, /'common\.(cut|fade)'/);
  assert.match(motion, /\['cut', t\('common\.straight-cut'\)/);
  assert.match(motion, /\['fade', t\('common\.fade-between'\)/);
  assert.match(motion, /cut: \[\['smooth', t\('common\.straight-cut'\)\]/);
  const video = read(`${RENDERER}/apps/video/ribbon.js`);
  assert.doesNotMatch(video, /'common\.cut'/, 'the group that splits and trims');
  assert.match(video, /<Group label=\{t\('video\.ribbon\.cut-and-trim'\)\}>\s*<C cmds=\{cmds\} id="edit\.split"/);
  for (const key of ['common.straight-cut', 'common.fade-between', 'video.ribbon.cut-and-trim']) {
    assert.ok(labels[key], key);
    assert.notEqual(labels[key].source, labels['common.cut'].source, 'a pack finds its words by the English, so the English differs');
    assert.notEqual(labels[key].source, labels['common.fade'].source);
  }
});

test('Show control in More names the two buttons as the buttons name themselves (B244)', () => {
  assert.match(read(`${RENDERER}/studio/more-panel.js`), /t\('studio\.more-panel\.next-take-cut'\)/);
  const says = labels['studio.more-panel.next-take-cut'].english;
  for (const key of ['common.straight-cut', 'common.fade-between']) assert.ok(says.includes(labels[key].english), `${says}: ${labels[key].english}`);
});

test('the Trash outside Mail does not take the name of Mail\'s deleted items', () => {
  const all = [...callers(RENDERER, 'common.trash'), ...callers('packages/office-online/browser', 'common.trash')];
  assert.deepEqual(all, [`${RENDERER}/apps/mail.js`]);
  assert.match(read(`${RENDERER}/apps/pictures.js`), /icon="trash" label=\{t\('pictures\.move-to-trash'\)\}/, 'the button says what it does, as its menu item does');
  assert.match(read('packages/office-online/browser/start.js'), /tab\('trash', t\('common\.trash-can'\)/);
  assert.notEqual(labels['common.trash-can'].source, labels['common.trash'].source);
});
