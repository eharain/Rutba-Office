// Undo and Redo after a save, in every app that saves a file: Save, Save As and the recovery copy
// have what the window shows, not the value that was undone (B245, found in Worksheets).
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { setMemoryFiles } from '../apps/desktop/main/memory-files.js';
import { buildDocx, buildXlsx } from '@rutba/ooxml/build';
import { buildPptx } from '@rutba/presentation';

after(() => setMemoryFiles(null));

const typed = (text) => [{ op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } }, { op: 'insertText', text }];
// Two cells: one typed over twice in a moment is one step to undo.
const cell = (value) => [{ op: 'setCell', row: value === 'FIRST' ? 0 : 1, col: 0, value }];
const FORMATS = [
  ['docx', () => buildDocx({ paragraphs: ['One.', 'Two.'] }), typed],
  ['txt', () => Buffer.from('One line.\n'), typed],
  ['md', () => Buffer.from('One line.\n'), typed],
  ['pptx', () => buildPptx({ title: 'D', slides: [{ layout: 'title', title: 'Hi' }] }), (text) => [{ op: 'setNotes', slide: 0, text }]],
  ['xlsx', () => buildXlsx({ sheets: [{ name: 'Sheet1', rows: [['Kept']] }] }), cell],
  ['csv', () => Buffer.from('Kept,1\n'), cell],
];

for (const [ext, make, edit] of FORMATS) {
  test(`${ext}: the file has what is shown after Undo and Redo, by Save, Save As and the recovery copy`, () => {
    const home = tempDir('rl-undo-');
    const recoveryDir = path.join(home, 'recovery');
    const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
    const file = path.join(home, 'File.' + ext);
    fs.writeFileSync(file, make());
    const { id } = service.open({ path: file });
    // Read by a service of its own, so nothing the first one holds can answer for the file.
    const has = (p, word) => {
      const reader = createDocumentService({ holdBlob: () => ({}), recoveryDir: path.join(home, 'reader') });
      const opened = reader.open({ path: p });
      return JSON.stringify(reader.model({ id: opened.id })).includes(word);
    };
    const copy = () => {
      service.autosave({ now: true });
      const found = fs.readdirSync(recoveryDir).filter((f) => !f.startsWith('index.json'));
      assert.equal(found.length, 1);
      return path.join(recoveryDir, found[0]);
    };
    service.apply({ id, ops: edit('FIRST') });
    service.save({ id });
    assert.equal(has(file, 'FIRST'), true);
    service.apply({ id, ops: edit('SECOND') });
    service.save({ id });
    assert.equal(has(file, 'SECOND'), true);
    service.undo({ id });
    assert.equal(has(copy(), 'SECOND'), false, 'the recovery copy');
    service.save({ id });
    assert.equal(has(file, 'SECOND'), false, 'Save');
    assert.equal(has(file, 'FIRST'), true, 'the change before it stays');
    service.redo({ id });
    assert.equal(has(copy(), 'SECOND'), true, 'the recovery copy after Redo');
    service.save({ id });
    assert.equal(has(file, 'SECOND'), true, 'Save after Redo');
    service.undo({ id });
    service.undo({ id });
    const other = path.join(home, 'Other.' + ext);
    service.save({ id, path: other });
    assert.equal(has(other, 'SECOND') || has(other, 'FIRST'), false, 'Save As with both undone');
  });
}
