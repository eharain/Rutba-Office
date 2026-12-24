/**
 * A document with a password, saved as a format that cannot hold one (B208).
 * The file on disk is plain, so the window no longer says it is encrypted, and
 * the save says once that the new file has no password. The session keeps the
 * password: Save As back to .docx, .xlsx or .pptx is encrypted under it again.
 * The recovery copy stays encrypted whatever the file is.
 */
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { buildDocx, buildXlsx } from '@rutba/ooxml/build';
import { buildPptx } from '@rutba/presentation';
import { isEncryptedPackage } from '@rutba/office-formats/crypt';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PASSWORD = 'Tr0ub4dor&3';

const KINDS = {
  doc: { own: 'docx', plain: ['rtf', 'odt', 'txt', 'md', 'html'], build: () => buildDocx({ paragraphs: ['FIRSTWORDS here.'] }) },
  sheet: { own: 'xlsx', plain: ['csv', 'tsv', 'ods'], build: () => buildXlsx({ sheets: [{ name: 'S', rows: [['FIRSTWORDS', 1]] }] }) },
  deck: { own: 'pptx', plain: ['odp'], build: () => buildPptx({ slides: [{ title: 'FIRSTWORDS', bullets: ['here'] }] }) },
};

function setup() {
  const home = tempDir('rl-plain-');
  const recoveryDir = path.join(home, 'recovery');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const file = (name) => path.join(home, name);
  const write = (name, bytes) => {
    fs.writeFileSync(file(name), bytes);
    return file(name);
  };
  /** A file of `kind` with a password, saved with it and open. */
  const locked = async (kind = 'doc') => {
    const { own, build } = KINDS[kind];
    const opened = service.open({ path: write(`Secret.${own}`, build()) });
    service.setPassword({ id: opened.id, password: PASSWORD });
    await service.saveAsync({ id: opened.id });
    assert.equal(isEncryptedPackage(fs.readFileSync(file(`Secret.${own}`))), true);
    return opened.id;
  };
  return { home, recoveryDir, service, file, write, locked };
}

const meta = (service, id) => service.sessions().find((s) => s.id === id);

for (const [kind, { own, plain }] of Object.entries(KINDS)) {
  for (const how of ['save', 'saveAsync']) {
    for (const format of plain) {
      test(`a ${kind} with a password, saved as .${format} (${how}): not encrypted, said once, and encrypted again as .${own}`, async () => {
        const { service, file, locked } = setup();
        const id = await locked(kind);

        const saved = await service[how]({ id, path: file(`Out.${format}`) });
        assert.equal(isEncryptedPackage(fs.readFileSync(file(`Out.${format}`))), false, 'the new file is plain');
        assert.equal(saved.encrypted, false, 'the window does not say it is encrypted');
        assert.equal(saved.noPassword, format.toUpperCase(), 'the save says the new file has no password');
        assert.equal(meta(service, id).encrypted, false);

        const again = await service[how]({ id });
        assert.equal(again.noPassword, undefined, 'told once');
        assert.equal(again.encrypted, false);

        const back = await service[how]({ id, path: file(`Back.${own}`) });
        assert.equal(back.encrypted, true, 'the sign is back');
        assert.equal(back.noPassword, undefined);
        assert.equal(isEncryptedPackage(fs.readFileSync(file(`Back.${own}`))), true, 'under the same password');
        assert.equal(service.open({ path: file(`Back.${own}`), password: PASSWORD }).encrypted, true);
      });
    }
  }
}

test('a document with no password saved as .rtf says nothing about one', async () => {
  const { service, file, write } = setup();
  const opened = service.open({ path: write('Open.docx', KINDS.doc.build()) });
  const saved = await service.saveAsync({ id: opened.id, path: file('Open.rtf') });
  assert.equal(saved.encrypted, false);
  assert.equal(saved.noPassword, undefined);
});

test('a PDF made by Save As from a document with a password says it has none, and the document is as it was', async () => {
  const { service, file, locked } = setup();
  const id = await locked();
  const saved = await service.saveAsync({ id, path: file('Copy.pdf') });
  assert.equal(saved.noPassword, 'PDF');
  assert.equal(meta(service, id).encrypted, true, 'the document is still in its encrypted .docx');
});

test('an .rtf opened and given a password is not called encrypted, and each of the two is told the file has none', async () => {
  const { service, file, write } = setup();
  const source = service.open({ path: write('Source.docx', KINDS.doc.build()) });
  await service.saveAsync({ id: source.id, path: file('Plain.rtf') });
  const opened = service.open({ path: file('Plain.rtf') });
  const set = service.setPassword({ id: opened.id, password: PASSWORD });
  assert.equal(set.encrypted, false, 'the .rtf on disk is plain');
  assert.equal(set.noPassword, 'RTF');
  const saved = await service.saveAsync({ id: opened.id });
  assert.equal(saved.noPassword, 'RTF', 'said as the save is made');
  assert.equal((await service.saveAsync({ id: opened.id })).noPassword, undefined);
  const back = await service.saveAsync({ id: opened.id, path: file('Now.docx') });
  assert.equal(back.encrypted, true);
  assert.equal(isEncryptedPackage(fs.readFileSync(file('Now.docx'))), true);
});

test('an old .doc, .xls or .ppt opened with its password is still marked, and is written as the newer format under it', async () => {
  const { service, file, write } = setup();
  for (const [name, own] of [['locked.doc', 'docx'], ['locked.xls', 'xlsx'], ['locked.ppt', 'pptx']]) {
    const bytes = fs.readFileSync(path.join(HERE, 'fixtures', 'binary', name));
    const opened = service.open({ path: write(name, bytes), password: 'Rutba-1' });
    assert.equal(opened.encrypted, true, `${name} is protected on disk`);
    const saved = await service.saveAsync({ id: opened.id, path: file(`${name}.${own}`) });
    assert.equal(saved.encrypted, true);
    assert.equal(saved.noPassword, undefined);
    assert.equal(isEncryptedPackage(fs.readFileSync(file(`${name}.${own}`))), true);
  }
});

test('the recovery copy of a document saved as .rtf stays encrypted, and recovers as the plain file it stands on', async () => {
  const { service, file, locked, recoveryDir } = setup();
  const id = await locked();
  await service.saveAsync({ id, path: file('Out.rtf') });
  service.apply({ id, ops: [{ op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } }, { op: 'insertText', text: 'UNSAVED ' }] });
  let entry = null;
  for (let i = 0; i < 800 && !entry; i++) {
    entry = service.autosave().find((e) => e.name === 'Out.rtf');
    if (!entry) await new Promise((r) => setTimeout(r, 25));
  }
  const copy = fs.readFileSync(path.join(recoveryDir, entry.file));
  assert.equal(entry.encrypted, true);
  assert.equal(isEncryptedPackage(copy), true, 'never the words in the clear');

  const after = createDocumentService({ holdBlob: () => ({}), recoveryDir });
  const recovered = after.recover({ file: entry.file, password: PASSWORD });
  assert.equal(recovered.encrypted, false, 'the .rtf it stands on is plain');
  const saved = await after.saveAsync({ id: recovered.id });
  assert.equal(saved.noPassword, 'RTF');
});
