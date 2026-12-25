// Words still open in a presentation's text box, table cell or notes are in its recovery copy (B246): a crash,
// or a Locker lock, loses none of them. The presentation on the screen does not change by it, and words given
// up are in no copy.
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { createMemoryFiles, setMemoryFiles, unsavedOf } from '../apps/desktop/main/memory-files.js';
import { buildPptx, Deck } from '@rutba/presentation';

after(() => setMemoryFiles(null));

async function deckBytes() {
  const d = Deck.open(buildPptx({ title: 'Plan', slides: [{ layout: 'title', title: 'Spring', body: ['One'] }, { layout: 'title', title: 'Second' }] }));
  d.addTable(0, { rows: 2, cols: 2, cells: [['Tea', ''], ['', '']] });
  return Buffer.from(await d.save());
}
const words = (text, more = {}) => [{ runs: [{ text, ...more }] }];
const slideOf = (bytes, i = 0) => {
  const reader = createDocumentService({ holdBlob: () => ({}) });
  const file = path.join(tempDir('rl-box-read-'), 'Copy.pptx');
  fs.writeFileSync(file, bytes);
  return JSON.stringify(reader.model({ id: reader.open({ path: file }).id, slide: i }).slide);
};

async function setup() {
  const home = tempDir('rl-box-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = path.join(home, 'Plan.pptx');
  fs.writeFileSync(file, await deckBytes());
  const { id } = service.open({ path: file });
  const shapes = service.model({ id, slide: 0 }).slide.shapes;
  const title = shapes.find((s) => JSON.stringify(s).includes('Spring')).id;
  const table = shapes.find((s) => JSON.stringify(s).includes('Tea')).id;
  const run = (...ops) => service.apply({ id, ops });
  const hold = (op) => run({ op: 'holdEntry', words: op });
  const copies = () => (fs.existsSync(recoveryDir) ? fs.readdirSync(recoveryDir) : []).filter((f) => f.endsWith('.pptx')).map((f) => fs.readFileSync(path.join(recoveryDir, f)));
  return { file, service, id, title, table, run, hold, copies, now: () => service.autosave({ now: true }) };
}

test('the recovery copy has the words still open in a text box, and the presentation does not change', async () => {
  const d = await setup();
  d.hold({ op: 'setText', slide: 0, shape: d.title, paragraphs: words('Spring sa', { bold: true }) });
  assert.equal(d.service.meta({ id: d.id }).dirty, false, 'typing in a box is no change yet');
  assert.equal(d.now().length, 1, 'a presentation with nothing else unsaved is copied');
  assert.match(slideOf(d.copies()[0]), /Spring sa/);
  assert.deepEqual(d.now(), [], 'the same words are not copied twice');
  d.hold({ op: 'setText', slide: 0, shape: d.title, paragraphs: words('Spring sale') });
  d.now();
  assert.equal(d.copies().length, 1);
  assert.match(slideOf(d.copies()[0]), /Spring sale/, 'what was typed since is copied');
  assert.doesNotMatch(JSON.stringify(d.service.model({ id: d.id, slide: 0 }).slide), /Spring sa/);
  d.service.save({ id: d.id });
  assert.doesNotMatch(slideOf(fs.readFileSync(d.file)), /Spring sa/, 'the copy put nothing in the presentation itself');
});

test('a table cell and the notes still being typed are in the copy', async () => {
  const d = await setup();
  d.hold({ op: 'setTableCell', slide: 0, shape: d.table, row: 0, col: 0, paragraphs: words('Tea and cake') });
  d.now();
  assert.match(slideOf(d.copies()[0]), /Tea and cake/);
  d.hold({ op: 'setNotes', slide: 1, text: 'Thank the staff' });
  d.now();
  assert.match(slideOf(d.copies()[0], 1), /Thank the staff/);
  assert.doesNotMatch(slideOf(d.copies()[0]), /Tea and cake/, 'only what is open now');
});

test('the words go on the slide they were typed on when the slides have moved, and nowhere when it is gone', async () => {
  const d = await setup();
  d.hold({ op: 'setText', slide: 0, shape: d.title, paragraphs: words('Mine') });
  d.run({ op: 'moveSlide', from: 0, to: 1 });
  d.now();
  assert.doesNotMatch(slideOf(d.copies()[0], 0), /Mine/);
  assert.match(slideOf(d.copies()[0], 1), /Mine/);
  d.run({ op: 'removeSlide', slide: 1 });
  d.now();
  assert.equal(d.copies().length, 1, 'the rest of the work is still copied');
  assert.doesNotMatch(slideOf(d.copies()[0], 0), /Mine/);
});

test('words given up are in no copy, and an unsaved change beside them still is', async () => {
  const d = await setup();
  d.hold({ op: 'setText', slide: 0, shape: d.title, paragraphs: words('Changed my mind') });
  d.now();
  assert.equal(d.copies().length, 1);
  d.hold(null);
  d.now();
  assert.equal(d.copies().length, 0, 'the copy goes with them');
  d.run({ op: 'setNotes', slide: 0, text: 'Kept note' });
  d.hold({ op: 'setText', slide: 0, shape: d.title, paragraphs: words('Changed my mind') });
  d.now();
  d.hold(null);
  d.now();
  assert.match(slideOf(d.copies()[0]), /Kept note/);
  assert.doesNotMatch(slideOf(d.copies()[0]), /Changed my mind/);
});

test('only words can be held, never another operation', async () => {
  const d = await setup();
  for (const op of ['removeSlide', 'constructor', 'toString']) d.hold({ op, slide: 0 });
  assert.deepEqual(d.now(), []);
  assert.equal(d.service.model({ id: d.id, slide: 0 }).slideCount ?? 2, 2);
});

test('a lock of a presentation from the Locker is handed the open words', async () => {
  const table = createMemoryFiles({ root: path.join(tempDir('rl-box-mem-'), 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}) });
  const p = table.add({ name: 'Plan.pptx', bytes: await deckBytes(), save: async () => {}, recover: async () => true, forget: async () => {} });
  const { id } = service.open({ path: p });
  assert.equal(await unsavedOf(p), null, 'nothing unsaved');
  const shape = service.model({ id, slide: 0 }).slide.shapes.find((s) => JSON.stringify(s).includes('Spring')).id;
  service.apply({ id, ops: [{ op: 'holdEntry', words: { op: 'setText', slide: 0, shape, paragraphs: words('Typed') } }] });
  const got = await unsavedOf(p);
  assert.match(slideOf(got.bytes), /Typed/);
});
