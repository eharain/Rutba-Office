/**
 * A text or tab file is written back under the ending it has (B215): .log,
 * .yml, .conf, .tab, or none. Open took them and Save refused. Programs read
 * these files, so what nobody touched comes back byte for byte, and a file
 * that cannot be written back so is refused and left as it is.
 */
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { tempDir } from './temp-dirs.js';
import { createDocumentService } from '../apps/desktop/main/documents.js';
import { createMemoryFiles, setMemoryFiles } from '../apps/desktop/main/memory-files.js';
import { buildDocx } from '@rutba/ooxml/build';
import { isEncryptedPackage } from '@rutba/office-formats/crypt';

after(() => setMemoryFiles(null));

function setup() {
  const home = tempDir('rl-endings-');
  const service = createDocumentService({ holdBlob: () => ({}), recoveryDir: path.join(home, 'recovery') });
  const file = (name) => path.join(home, name);
  const open = (name, bytes) => {
    fs.writeFileSync(file(name), bytes);
    return service.open({ path: file(name) });
  };
  return { home, service, file, open, read: (name) => fs.readFileSync(file(name)) };
}
const type = (service, id, text, block = 0) =>
  service.apply({ id, ops: [{ op: 'setSelection', anchor: { block, offset: 0 }, focus: { block, offset: 0 } }, { op: 'insertText', text }] });

const YAML = 'site:\n  name: "x"\n\n\n  ports:\n    - 80\n\t# end\n';
const TEXTS = [
  ...['.text', '.log', '.json', '.xml', '.yml', '.yaml', '.conf', '.ini', ''].map((ext) => [`settings${ext}`, YAML]),
  ['windows.conf', YAML.replace(/\n/g, '\r\n')],
  ['no-last-line.conf', YAML.trimEnd()],
  ['utf8-mark.log', '\uFEFFcaf\u00e9\n\nb\n'],
  ['utf16.log', Buffer.from('\uFEFFcaf\u00e9\r\n\r\nb\r\n', 'utf16le')],
  ['old-windows.log', Buffer.from('caf\u00e9 \u00a3\n\nb\n', 'latin1')],
  ['plain.txt', YAML.replace(/\n/g, '\r\n')],
];

for (const how of ['save', 'saveAsync']) {
  test(`a text file is written back to its own name with only the typed words changed (${how})`, async () => {
    for (const [name, content] of TEXTS) {
      const { home, service, file, open, read } = setup();
      const before = Buffer.from(content);
      const { id } = open(name, before);
      const saved = await service[how]({ id });
      assert.equal(saved.path, file(name), name);
      assert.deepEqual(read(name), before, `${name}: nothing typed, nothing changed`);
      type(service, id, 'NEW');
      assert.equal((await service[how]({ id })).dirty, false, name);
      const start = before[0] === 0xff ? 2 : before[0] === 0xef ? 3 : 0;
      const typed = Buffer.from('NEW', start === 2 ? 'utf16le' : 'utf8');
      assert.deepEqual(read(name), Buffer.concat([before.subarray(0, start), typed, before.subarray(start)]), `${name}: the words typed, and nothing else`);
      assert.deepEqual(fs.readdirSync(home).filter((f) => f !== 'recovery'), [name], 'no second file');
      service.close({ id });
    }
  });

  test(`a tab file and a comma file with an ending of their own are written back (${how})`, async () => {
    for (const [name, content, after] of [
      ['a.tab', 'a\tb\r\n1\t2\r\n', 'NEW\tb\r\n1\t2\r\n'],
      ['a.dat', 'a,b\n"x ""y""",2\n', 'NEW,b\n"x ""y""",2\n'],
      ['b.dat', Buffer.from('caf\u00e9 x,b\n1,2\n', 'latin1'), 'NEW,b\n1,2\n'],
    ]) {
      const { service, file, open, read } = setup();
      const { id } = open(name, content);
      await service[how]({ id });
      assert.deepEqual(read(name), Buffer.from(content), `${name}: nothing typed, nothing changed`);
      service.apply({ id, ops: [{ op: 'select', row: 0, col: 0 }, { op: 'beginEdit' }, { op: 'updateDraft', text: 'NEW' }, { op: 'commitEdit', move: 'none' }] });
      const saved = await service[how]({ id });
      assert.equal(saved.path, file(name));
      assert.equal(read(name).toString('utf8'), after, name);
    }
  });

  test(`a file whose bytes would not come back is refused, and left as it is (${how})`, async () => {
    for (const [name, content] of [
      ['two-endings.log', 'a\r\nb\nc\n'],
      ['control.log', 'a\u0001b\n\nc\n'],
      ['quoted.dat', '"a","b"\n"1","2"\n'],
    ]) {
      const { service, open, read } = setup();
      const { id } = open(name, content);
      await assert.rejects(async () => service[how]({ id }), /cannot write (LOG|DAT) yet/, name);
      assert.deepEqual(read(name), Buffer.from(content), name);
    }
  });
}

test('empty lines stay where they were around the paragraphs that are still there', () => {
  const { service, open, read } = setup();
  const { id } = open('a.log', 'one\n\n\n\ntwo\n\nthree\n\n\nfour\n');
  service.apply({ id, ops: [{ op: 'setSelection', anchor: { block: 1, offset: 3 }, focus: { block: 1, offset: 3 } }, { op: 'splitParagraph' }, { op: 'insertText', text: 'new' }] });
  service.save({ id });
  assert.equal(read('a.log').toString(), 'one\n\n\n\ntwo\n\nnew\n\nthree\n\n\nfour\n');
});

test('the refusal names a file that has no ending, and a Word file is not written under another ending', () => {
  const { service, file, open } = setup();
  const { id } = open('Letter.docx', buildDocx({ paragraphs: ['Words'] }));
  assert.throws(() => service.save({ id, path: file('LETTER') }), /cannot write LETTER yet/);
  assert.throws(() => service.save({ id, path: file('Letter.log') }), /cannot write LOG yet/);
  assert.equal(fs.existsSync(file('LETTER')) || fs.existsSync(file('Letter.log')), false);
});

test('a page of HTML named .doc is refused: the name promises Word', () => {
  const { service, open, read } = setup();
  const html = '<html><body><p>Hi</p></body></html>';
  const { id } = open('page.doc', html);
  assert.throws(() => service.save({ id }), /cannot write DOC yet/);
  assert.equal(read('page.doc').toString(), html);
});

test('a .tab says what a tab file cannot keep, as a .tsv does', () => {
  const { service, file, open } = setup();
  const { id } = open('a.tab', 'a\tb\n1\t2\n');
  service.apply({ id, ops: [{ op: 'select', row: 0, col: 0 }, { op: 'beginEdit' }, { op: 'updateDraft', text: '=1+1' }, { op: 'commitEdit', move: 'none' }] });
  const lost = service.saveLosses({ id }).lost;
  assert.deepEqual(lost, service.saveLosses({ id, path: file('a.tsv') }).lost);
  assert.ok(lost.length, 'a formula is not kept');
});

test('a .log opened from the Locker is written back under its own name', async () => {
  const table = createMemoryFiles({ root: path.join(tempDir('rl-endings-mem-'), 'locker', 'mem') });
  setMemoryFiles(table);
  const service = createDocumentService({ holdBlob: () => ({}) });
  const sealed = [];
  const p = table.add({ name: 'a.log', bytes: Buffer.from('one\r\n\r\n\r\ntwo'), save: async (b) => { sealed.push(Buffer.from(b).toString('utf8')); } });
  const { id } = service.open({ path: p });
  type(service, id, 'NEW');
  assert.equal((await service.saveAsync({ id })).path, p);
  assert.deepEqual(sealed, ['NEWone\r\n\r\n\r\ntwo']);
});

test('File, Export says when the copy has no password, and the window knows one is held', async () => {
  const { service, file, open, read } = setup();
  const { id } = open('Secret.docx', buildDocx({ paragraphs: ['Words'] }));
  assert.equal(service.export({ id, format: 'txt', path: file('a.txt') }).noPassword, undefined, 'no password, nothing to say');
  service.setPassword({ id, password: 'Tr0ub4dor&3' });
  await service.saveAsync({ id });
  for (const format of ['txt', 'rtf', 'odt', 'pdf', 'html', 'md']) {
    assert.equal(service.export({ id, format, path: file(`b.${format}`) }).noPassword, format.toUpperCase());
  }
  assert.equal(service.export({ id, format: 'docx', path: file('c.docx') }).noPassword, undefined);
  assert.equal(isEncryptedPackage(read('c.docx')), true, 'a copy in its own format is encrypted');
  const plain = await service.saveAsync({ id, path: file('Out.txt') });
  assert.equal(plain.encrypted, false);
  assert.equal(plain.holdsPassword, true, 'a plain file, and the password still held');
  assert.equal(service.setPassword({ id, password: '' }).holdsPassword, false);
  await service.saveAsync({ id, path: file('d.docx') });
  assert.equal(isEncryptedPackage(read('d.docx')), false, 'taken off, it is off');
});
