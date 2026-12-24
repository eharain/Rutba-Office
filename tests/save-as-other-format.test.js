/**
 * Save As to another of the kind's formats makes that the document's file
 * (B205). In 2.29.0 only workbooks did (B91): a document saved as .rtf, .odt,
 * .txt, .md or .html, and a presentation saved as .odp, kept its first file, so
 * the next Ctrl+S wrote over the person's original and the new file never got
 * the later words. A PDF, and File, Export, stay copies.
 */
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { createMemoryFiles, setMemoryFiles } from '../apps/desktop/main/memory-files.js';
import { buildDocx } from '@rutba/ooxml/build';
import { buildPptx } from '@rutba/presentation';

after(() => setMemoryFiles(null));

function setup(options = {}) {
  const home = tempDir('rl-saveas-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir, ...options });
  const file = (name) => path.join(home, name);
  const docx = (name = 'Report.docx', paragraphs = ['FIRSTWORDS here.']) => {
    fs.writeFileSync(file(name), buildDocx({ paragraphs }));
    return file(name);
  };
  return { home, recoveryDir, service, file, docx };
}

/** Typed at the very start of the document. */
const type = (service, id, text) => service.apply({ id, ops: [{ op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } }, { op: 'insertText', text }] });

/** A document's words as the file holds them, read by opening it again. */
function wordsOf(service, file) {
  const opened = service.open({ path: file });
  const words = JSON.stringify(opened.model.blocks ?? opened.model);
  service.close({ id: opened.id });
  return words;
}

const DOC_FORMATS = ['rtf', 'odt', 'txt', 'md', 'html'];

for (const how of ['save', 'saveAsync']) {
  for (const format of DOC_FORMATS) {
    test(`Save As .${format} (${how}) makes it the document's file, and the first one is never written again`, async () => {
      const { service, file, docx } = setup();
      const original = docx();
      const before = fs.readFileSync(original);
      const opened = service.open({ path: original });
      const target = file(`Report-copy.${format}`);
      const saved = await service[how]({ id: opened.id, path: target });
      assert.equal(saved.id, opened.id, 'the answer is the document');
      assert.equal(saved.path, target);
      assert.equal(saved.name, `Report-copy.${format}`, 'the window takes the new name');
      assert.equal(saved.dirty, false);
      assert.equal(saved.source, format);
      assert.equal(saved.converted.from, format);
      assert.equal(saved.converted.writesBack, true);

      type(service, opened.id, 'LATERWORDS ');
      const again = await service[how]({ id: opened.id });
      assert.equal(again.path, target, 'Ctrl+S writes the new file');
      assert.equal(again.dirty, false);
      assert.match(wordsOf(service, target), /LATERWORDS/);
      assert.deepEqual(fs.readFileSync(original), before, 'the first file is as it was');
      service.close({ id: opened.id });
    });
  }
}

test('Save As back to .docx clears the converted state, and Ctrl+S then writes the .docx', async () => {
  const { service, file, docx } = setup();
  const opened = service.open({ path: docx() });
  await service.saveAsync({ id: opened.id, path: file('Report.rtf') });
  const rich = fs.readFileSync(file('Report.rtf'));
  const back = await service.saveAsync({ id: opened.id, path: file('Back.docx') });
  assert.equal(back.name, 'Back.docx');
  assert.equal(back.converted, null);
  assert.equal(back.source, 'docx');
  type(service, opened.id, 'LATERWORDS ');
  await service.saveAsync({ id: opened.id });
  assert.match(wordsOf(service, file('Back.docx')), /LATERWORDS/);
  assert.deepEqual(fs.readFileSync(file('Report.rtf')), rich);
});

test('a new document saved as .rtf takes that name, and Ctrl+S does not ask again', async () => {
  const { service, file } = setup();
  const made = service.new({ kind: 'doc' });
  type(service, made.id, 'FIRSTWORDS ');
  const saved = await service.saveAsync({ id: made.id, path: file('Rota.rtf') });
  assert.equal(saved.name, 'Rota.rtf');
  type(service, made.id, 'LATERWORDS ');
  const again = await service.saveAsync({ id: made.id });
  assert.equal(again.path, file('Rota.rtf'));
  assert.match(wordsOf(service, file('Rota.rtf')), /LATERWORDS/);
});

test('words typed while a slow Save As ran stay marked unsaved, and the next Save writes them to the new file', async () => {
  let release;
  const held = new Promise((r) => { release = r; });
  const kept = [];
  const { service, file, docx } = setup({ keepFile: async (p) => { kept.push(path.basename(p)); if (kept.length === 1) await held; } });
  const original = docx();
  const before = fs.readFileSync(original);
  const opened = service.open({ path: original });
  type(service, opened.id, 'SOONWORDS ');
  const saving = service.saveAsync({ id: opened.id, path: file('Report.rtf') });
  while (!kept.length) await new Promise((r) => setTimeout(r, 5));
  type(service, opened.id, 'LATERWORDS ');
  release();
  const saved = await saving;
  assert.equal(saved.name, 'Report.rtf');
  assert.equal(saved.dirty, true, 'what was typed meanwhile is not in the file');
  assert.doesNotMatch(wordsOf(service, file('Report.rtf')), /LATERWORDS/);
  // Its recovery copy is made under the new file's name, never the old one's.
  const copies = service.autosave({ now: true }).filter((c) => c.path !== null);
  assert.deepEqual(copies.map((c) => [c.name, c.path]), [['Report.rtf', file('Report.rtf')]]);
  const again = await service.saveAsync({ id: opened.id });
  assert.equal(again.dirty, false);
  assert.match(wordsOf(service, file('Report.rtf')), /LATERWORDS/);
  assert.deepEqual(kept, ['Report.rtf', 'Report.rtf']);
  assert.deepEqual(fs.readFileSync(original), before);
});

test('Save As forgets the recovery copy made under the first name', async () => {
  const { service, file, docx, recoveryDir } = setup();
  const opened = service.open({ path: docx() });
  type(service, opened.id, 'UNSAVED ');
  assert.equal(service.autosave({ now: true }).length, 1);
  await service.saveAsync({ id: opened.id, path: file('Report.odt') });
  assert.deepEqual(fs.readdirSync(recoveryDir).filter((n) => n.endsWith('.docx')), []);
});

test('a PDF is a copy: the name, the unsaved mark and the file Ctrl+S writes stay', async () => {
  for (const how of ['save', 'saveAsync']) {
    const { service, file, docx } = setup();
    const original = docx();
    const opened = service.open({ path: original });
    type(service, opened.id, 'UNSAVED ');
    const made = await service[how]({ id: opened.id, path: file('Report.pdf') });
    assert.equal(made.id, undefined, 'the window keeps what it had');
    const again = await service[how]({ id: opened.id });
    assert.equal(again.path, original);
    assert.equal(again.converted, null);
    assert.match(wordsOf(service, original), /UNSAVED/);
  }
});

test('File, Export writes a copy and leaves the document on its own file', () => {
  const { service, file, docx } = setup();
  const original = docx();
  const opened = service.open({ path: original });
  type(service, opened.id, 'UNSAVED ');
  for (const format of DOC_FORMATS) service.export({ id: opened.id, format, path: file(`copy.${format}`) });
  const saved = service.save({ id: opened.id });
  assert.equal(saved.path, original);
  assert.equal(saved.converted, null);
});

test('a Markdown file keeps its front matter over more than one Save, and through another format and back', async () => {
  const { service, file } = setup();
  const md = file('notes.md');
  fs.writeFileSync(md, '---\ntitle: Kept\n---\n\nFIRSTWORDS here.\n');
  const opened = service.open({ path: md });
  await service.saveAsync({ id: opened.id });
  type(service, opened.id, 'SOONWORDS ');
  await service.saveAsync({ id: opened.id });
  assert.match(fs.readFileSync(md, 'utf8'), /^---\ntitle: Kept\n---/);
  await service.saveAsync({ id: opened.id, path: file('notes.rtf') });
  await service.saveAsync({ id: opened.id, path: file('again.md') });
  assert.match(fs.readFileSync(file('again.md'), 'utf8'), /^---\ntitle: Kept\n---/);
});

test('Save As .odp makes it the presentation\'s file, and the first one is never written again', async () => {
  for (const how of ['save', 'saveAsync']) {
    const { service, file } = setup();
    const original = file('Talk.pptx');
    fs.writeFileSync(original, buildPptx({ title: 'D', slides: [{ layout: 'title', title: 'Hi' }] }));
    const before = fs.readFileSync(original);
    const opened = service.open({ path: original });
    const saved = await service[how]({ id: opened.id, path: file('Talk.odp') });
    assert.equal(saved.name, 'Talk.odp');
    assert.equal(saved.dirty, false);
    assert.equal(saved.converted.from, 'odp');
    assert.equal(saved.converted.writesBack, true);
    service.apply({ id: opened.id, ops: [{ op: 'setNotes', slide: 0, text: 'LATERWORDS' }] });
    const again = await service[how]({ id: opened.id });
    assert.equal(again.path, file('Talk.odp'));
    const back = service.open({ path: file('Talk.odp') });
    assert.match(String(back.model.slide?.notes || ''), /LATERWORDS/);
    assert.deepEqual(fs.readFileSync(original), before);
  }
});

test('a file opened from the Locker says what it is after each Save, and a .md keeps its front matter there too', async () => {
  const home = tempDir('rl-saveas-mem-');
  const table = createMemoryFiles({ root: path.join(home, 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}) });
  const sealed = [];
  const p = table.add({ name: 'notes.md', bytes: Buffer.from('---\ntitle: Kept\n---\n\nFIRSTWORDS here.\n'), save: async (b) => { sealed.push(Buffer.from(b).toString('utf8')); } });
  const opened = service.open({ path: p });
  const first = await service.saveAsync({ id: opened.id });
  assert.equal(first.converted?.from, 'md', 'still a Markdown file');
  assert.equal(first.converted.writesBack, true);
  type(service, opened.id, 'LATERWORDS ');
  await service.saveAsync({ id: opened.id });
  assert.match(sealed[1], /^---\ntitle: Kept\n---/);
  assert.match(sealed[1], /LATERWORDS/);
  setMemoryFiles(null);
});

/* ── the second spellings, .htm and .markdown (B209) ─────────────────────── */

const SPELLINGS = [
  ['page.htm', 'html', '<!doctype html><html><head><title>p</title></head><body><p>FIRSTWORDS here.</p></body></html>', /<p[ >][\s\S]*LATERWORDS/],
  ['notes.markdown', 'md', '---\ntitle: Kept\n---\n\nFIRSTWORDS here.\n', /^---\ntitle: Kept\n---[\s\S]*LATERWORDS/],
];

for (const how of ['save', 'saveAsync']) {
  for (const [name, format, text, written] of SPELLINGS) {
    test(`Ctrl+S (${how}) writes an opened ${name} back to the same file`, async () => {
      const { service, file, home } = setup();
      fs.writeFileSync(file(name), text);
      const opened = service.open({ path: file(name) });
      assert.equal(opened.converted.writesBack, true, 'the window is told it saves back');
      type(service, opened.id, 'LATERWORDS ');
      const saved = await service[how]({ id: opened.id });
      assert.equal(saved.path, file(name));
      assert.equal(saved.dirty, false);
      assert.equal(saved.converted.from, format);
      assert.equal(saved.converted.writesBack, true);
      assert.match(fs.readFileSync(file(name), 'utf8').replace(/\r\n/g, '\n'), written);
      assert.deepEqual(fs.readdirSync(home).filter((f) => !f.startsWith('recovery')), [name], 'no second file');
      service.close({ id: opened.id });
    });

    test(`Save As to a ${path.extname(name)} name (${how}) makes it the document's file`, async () => {
      const { service, file, docx } = setup();
      const opened = service.open({ path: docx() });
      const target = file(`Copy${path.extname(name)}`);
      const saved = await service[how]({ id: opened.id, path: target });
      assert.equal(saved.path, target);
      assert.equal(saved.name, path.basename(target));
      assert.equal(saved.converted.from, format);
      type(service, opened.id, 'LATERWORDS ');
      assert.equal((await service[how]({ id: opened.id })).path, target);
      assert.match(wordsOf(service, target), /LATERWORDS/);
    });
  }
}

test('a .markdown opened from the Locker is written back under its own name', async () => {
  const home = tempDir('rl-saveas-mem-');
  const table = createMemoryFiles({ root: path.join(home, 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}) });
  const sealed = [];
  const p = table.add({ name: 'notes.markdown', bytes: Buffer.from('FIRSTWORDS here.\n'), save: async (b) => { sealed.push(Buffer.from(b).toString('utf8')); } });
  const opened = service.open({ path: p });
  type(service, opened.id, 'LATERWORDS ');
  const saved = await service.saveAsync({ id: opened.id });
  assert.equal(saved.path, p);
  assert.match(sealed[0], /LATERWORDS/);
  setMemoryFiles(null);
});
