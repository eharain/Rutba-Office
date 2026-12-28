// An attachment whose base64 is damaged: what can be read is read, from the
// right place in the file, and the attachment says that it is damaged, so
// Mail can say it beside the name. A body only written untidily, as senders
// do write them, is read whole and says nothing.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { parseMessage, decodeBase64, readBase64 } from '@rutba/mailbox/mime';
import { MailStore } from '@rutba/mailbox/store';
import { OlmArchive } from '@rutba/mailbox/olm';
import { ZipEntry, writeZip } from '../packages/ooxml/src/zip.js';

const CRLF = '\r\n';
/** Bytes that differ all along, so that a file moved by one byte is not the same file. */
const file = (n, seed = 7) => Uint8Array.from({ length: n }, (_, i) => (i * 31 + (i >> 8) * 17 + seed) % 256);
const base64 = (bytes) => Buffer.from(bytes).toString('base64');
const lines = (text, n = 76) => text.match(new RegExp(`.{1,${n}}`, 'g'));
const same = (got, want, why) => assert.ok(Buffer.from(got).equals(Buffer.from(want)), `${why}: ${got.length} bytes of ${want.length}`);

const message = (body, name = 'figures.bin') =>
  [
    'From: Ann <ann@example.test>',
    'To: bob@example.test',
    'Subject: The figures',
    'Date: Mon, 28 Dec 2026 09:00:00 +0000',
    `Message-ID: <damaged-${name}@example.test>`,
    'MIME-Version: 1.0',
    'Content-Type: multipart/mixed; boundary="b"',
    '',
    '--b',
    'Content-Type: text/plain',
    '',
    'Here they are.',
    '--b',
    `Content-Type: application/octet-stream; name="${name}"`,
    `Content-Disposition: attachment; filename="${name}"`,
    'Content-Transfer-Encoding: base64',
    '',
    body,
    '--b--',
    '',
  ].join(CRLF);
const attached = (body) => parseMessage(message(body)).attachments[0];

test('two finished blocks joined are both read, and the attachment says it is damaged', () => {
  const [a, b] = [file(100), file(200, 90)];
  const whole = Buffer.concat([a, b]);
  for (const [how, body] of [
    ['on lines of their own', [...lines(base64(a)), ...lines(base64(b))].join(CRLF)],
    ['on one line', base64(a) + base64(b)],
    ['joined, then cut into lines', lines(base64(a) + base64(b)).join(CRLF)],
  ]) {
    const got = attached(body);
    same(got.bytes, whole, how);
    assert.equal(got.size, 300);
    assert.equal(got.damaged, true, how);
  }
});

test('an extra line of the wrong length does not move what comes after it', () => {
  const whole = file(300);
  const rows = lines(base64(whole));
  for (const extra of ['abc', 'ab', 'a']) {
    for (const at of [1, 3, rows.length - 1]) {
      const got = attached([...rows.slice(0, at), extra, ...rows.slice(at)].join(CRLF));
      same(got.bytes, whole, `"${extra}" before line ${at + 1}`);
      assert.equal(got.damaged, true);
    }
  }
});

test('a line that lost a letter costs that line only', () => {
  const whole = file(300);
  const rows = lines(base64(whole));
  const got = attached(rows.map((r, i) => (i === 1 ? r.slice(0, -1) : r)).join(CRLF));
  assert.equal(got.damaged, true);
  assert.equal(got.bytes.length, 297);
  same(got.bytes.slice(0, 111), whole.slice(0, 111), 'before it');
  same(got.bytes.slice(111), whole.slice(114), 'after it');
});

test('one letter over at the end is left out, not the whole file with it', () => {
  const got = attached(`${base64(file(300))}A`);
  same(got.bytes, file(300), 'one letter over');
  assert.equal(got.damaged, true);
});

test('a body only written untidily is read whole and is not called damaged', () => {
  for (const n of [298, 299, 300]) {
    const whole = file(n);
    const text = base64(whole);
    const rows = lines(text);
    for (const [how, body] of [
      ['as it should be', rows.join(CRLF)],
      ['on one line', text],
      ['no ending', rows.join(CRLF).replace(/=+$/, '')],
      ['an ending too long', `${rows.join(CRLF)}=`],
      ['spaces and a stray mark', rows.map((r, i) => ` ${r.slice(0, 20)} ${r.slice(20)}${i === 1 ? '!' : ''} `).join(CRLF)],
      ['empty lines', rows.join(CRLF + CRLF)],
      // A group may run over a line's end: the lines' length is the sender's own affair.
      ['lines of 75', lines(text, 75).join(CRLF)],
      ['lines of uneven lengths', [text.slice(0, 50), text.slice(50, 126), text.slice(126, 141), text.slice(141)].join(CRLF)],
    ]) {
      const got = attached(body);
      same(got.bytes, whole, `${n}, ${how}`);
      assert.equal('damaged' in got, false, `${n}, ${how}`);
    }
  }
  assert.deepEqual(readBase64(''), { bytes: new Uint8Array(0), damaged: false }, 'an empty file is not a damaged one');
  assert.equal(readBase64('????').damaged, true, 'something that is no base64 at all');
  assert.equal(decodeBase64('SGk=').length, 2);
});

test('the mail kept on this computer remembers that an attachment is damaged, moved or not', () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-damaged-'));
  try {
    const store = new MailStore(root);
    const body = base64(file(100)) + base64(file(200));
    const id = store.put('acct', 'Inbox', parseMessage(message(body, 'one.bin')));
    assert.equal(store.get('acct', 'Inbox', id).attachments[0].damaged, true);
    const moved = store.put('acct', 'Archive', store.get('acct', 'Inbox', id));
    const there = store.get('acct', 'Archive', moved).attachments[0];
    assert.equal(there.damaged, true);
    assert.equal(store.attachmentBytes('acct', 'Archive', moved, there.stored).length, 300);
    const many = store.putMany?.('acct', 'Imported', [parseMessage(message(body, 'two.bin')), parseMessage(message(base64(file(50)), 'three.bin'))]);
    if (many) {
      const kept = store.list('acct', 'Imported', { limit: 9 }).rows.map((r) => store.get('acct', 'Imported', r.id).attachments[0]);
      assert.deepEqual(kept.map((a) => Boolean(a.damaged)).sort(), [false, true]);
    }
  } finally {
    fs.rmSync(root, { recursive: true, force: true });
  }
});

test('an attachment in an Outlook for Mac archive is read the same way', () => {
  const entry = new ZipEntry({ name: 'Local/Inbox/Messages/message_0001.xml', method: 8 });
  entry.data = Buffer.from(
    '<?xml version="1.0" encoding="UTF-8"?>\n<emails><email OPFMessageIsRead="1"><OPFMessageCopySubject>Figures</OPFMessageCopySubject><OPFMessageCopyAttachmentList>' +
      `<messageAttachment OPFAttachmentName="joined.bin">${base64(file(100))}${base64(file(200, 90))}</messageAttachment>` +
      `<messageAttachment OPFAttachmentName="whole.bin">${base64(file(50))}</messageAttachment>` +
      '</OPFMessageCopyAttachmentList></email></emails>\n',
    'utf8',
  );
  const [m] = [...new OlmArchive(writeZip([entry])).messages()];
  same(m.attachments[0].bytes, Buffer.concat([file(100), file(200, 90)]), 'joined.bin');
  assert.deepEqual(m.attachments.map((a) => [a.filename, Boolean(a.damaged)]), [['joined.bin', true], ['whole.bin', false]]);
});
