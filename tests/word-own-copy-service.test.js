/**
 * Copy in one Documents window and paste in another, through the service the
 * windows share (S68): the copy is held by its token, and a token that is not
 * the last copy's brings the words alone.
 */
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { METHODS } from '@rutba/office-shell/contract';
import { buildDocx } from '@rutba/ooxml/build';

const at = (block, offset) => ({ block, offset });
const select = (anchor, focus = anchor) => ({ op: 'setSelection', anchor, focus });

function setup() {
  const home = tempDir('rl-owncopy-');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir: path.join(home, 'recovery') });
  const open = (name, paragraphs) => {
    fs.writeFileSync(path.join(home, name), buildDocx({ paragraphs }));
    return service.open({ path: path.join(home, name) });
  };
  const from = open('from.docx', ['zzheavy words', 'more']);
  const made = service.apply({ id: from.id, ops: [select(at(0, 0), at(0, 7)), { op: 'toggleFormat', tag: 'b' }] });
  const to = open('to.docx', ['Before ', 'After']);
  const runs = () => service.model({ id: to.id }).blocks[0].runs.filter((r) => r.text).map((r) => [r.text, Boolean(r.bold)]);
  return { service, from: { ...from, version: made.version }, to, runs };
}

const take = (service, doc, token, more = {}) => service.takeCopy({ id: doc.id, token, version: doc.version, anchor: at(0, 0), focus: at(0, 7), ...more });

test('a copy in one document is pasted in another with its formatting', () => {
  const { service, from, to, runs } = setup();
  assert.ok(METHODS.doc.includes('takeCopy'), 'the window can ask for it');
  assert.equal(take(service, from, 'one'), true);
  // The words are cut, and the document closed: the copy is whole all the same.
  service.apply({ id: from.id, ops: [select(at(0, 0), at(0, 7)), { op: 'deleteSelection' }] });
  service.close({ id: from.id });
  const after = service.apply({ id: to.id, ops: [select(at(0, 7)), { op: 'pasteOwn', token: 'one', text: 'zzheavy' }] });
  assert.equal(after.opResult, 'copy');
  assert.equal(after.dirty, true);
  assert.deepEqual(runs(), [['Before ', false], ['zzheavy', true]]);
  service.undo({ id: to.id });
  assert.deepEqual(runs(), [['Before ', false]], 'one Undo takes it away');
});

test('a token that is not the last copy brings the words alone', () => {
  const { service, from, to, runs } = setup();
  const paste = (token) => service.apply({ id: to.id, ops: [select(at(0, 7)), { op: 'pasteOwn', token, text: 'zzheavy' }] }).opResult;
  const plain = () => { assert.deepEqual(runs(), [['Before zzheavy', false]]); service.undo({ id: to.id }); };
  assert.equal(paste('never'), 'words');
  plain();
  take(service, from, 'one');
  take(service, from, 'two');
  assert.equal(paste('one'), 'words', 'an older copy is not held');
  plain();
  assert.equal(paste('two'), 'copy');
  service.undo({ id: to.id });
  assert.equal(take(service, from, 'three', { version: from.version - 1 }), false, 'the window had drawn an older document');
  assert.equal(paste('three'), 'words');
  plain();
  assert.equal(paste('two'), 'words', 'and nothing older is left behind');
  plain();
  assert.equal(paste(undefined), 'words');
  plain();
});

test('a copy with an equation comes back whole while it is held, and as its lines after that', () => {
  const { service, from, to } = setup();
  const lines = [[{ text: 'zzheavy' }]];
  const paste = (token) => {
    service.apply({ id: to.id, ops: [select(at(0, 7)), { op: 'pasteRuns', lines, token }] });
    const bold = service.model({ id: to.id }).blocks[0].runs.some((r) => r.text?.includes('zzheavy') && r.bold);
    const there = service.model({ id: to.id }).blocks[0].text.includes('zzheavy');
    service.undo({ id: to.id });
    return { bold, there };
  };
  take(service, from, 'one');
  assert.deepEqual(paste('one'), { bold: true, there: true });
  assert.deepEqual(paste('gone'), { bold: false, there: true });
  assert.deepEqual(paste(undefined), { bold: false, there: true });
});

test('a protected document takes no paste of a copy', () => {
  const { service, from, to } = setup();
  take(service, from, 'one');
  service.apply({ id: to.id, ops: [{ op: 'setProtection', edit: 'readOnly' }] });
  assert.throws(() => service.apply({ id: to.id, ops: [select(at(0, 7)), { op: 'pasteOwn', token: 'one', text: 'zzheavy' }] }), /selection is locked/);
});
