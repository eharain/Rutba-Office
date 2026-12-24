// However long a header line is, and however broken, a message is read in the
// time its length asks for. Each line here is read in well under a tenth of a
// second; the limit is far above that, so that a busy computer does not fail it.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readAddresses } from '@rutba/office-shell/addresses';
import { attachmentFileName, parseMessage, withoutTrailing } from '@rutba/mailbox/mime';
import { authenticationReport, insightFor, listName, senderVouched } from '../apps/desktop/main/mail-insight.js';
import { stampOf, trustedHeaders } from '../apps/desktop/main/mail-server.js';
import { emlFileName } from '../apps/desktop/main/mail-eml.js';

const LIMIT = 3000;
const within = (what, run) => {
  const from = performance.now();
  const answer = run();
  const took = performance.now() - from;
  assert.ok(took < LIMIT, `${what} took ${Math.round(took)} ms`);
  return answer;
};
const message = (...lines) => parseMessage(Buffer.from(`${lines.join('\r\n')}\r\n\r\nHello`));

test('a long broken address line is read quickly, and kept whole as it was written', () => {
  const line = `<${'@'.repeat(60000)}"`;
  const [one, ...more] = within('the address line', () => readAddresses(line));
  assert.equal(one.address, line);
  assert.equal(more.length, 0);
  assert.equal(within('the message', () => message(`From: ${line}`)).from[0].address, line);
});

test('a long line of colons is read quickly', () => {
  const line = `a@b.example${':'.repeat(250000)}`;
  assert.equal(within('the line', () => readAddresses(line)).length, 1);
});

test('a broken entry that ends in one address gives that address; one with none gives what was written', () => {
  assert.deepEqual(readAddresses('"Ann <ann@a.example>').map((a) => a.address), ['ann@a.example']);
  for (const line of ['"Ann <@>', '"Ann <a@>', '"Ann <@a>', '"Ann <a b@c>', '"Ann <a@b> <c@d>']) {
    assert.deepEqual(readAddresses(line).map((a) => a.address), [line]);
  }
});

test('a long date line is read quickly, and the zone name after a date is left out', () => {
  assert.equal(within('the date', () => message(`Date: ${'('.repeat(100000)}`)).date, null);
  const at = '2026-12-01T10:00:00.000Z';
  for (const zone of ['+0000', '+0000 (UTC)', '+0500 (Pakistan Standard Time)', '+0000 (UTC) ']) {
    const said = message(`Date: Tue, 1 Dec 2026 ${zone.startsWith('+05') ? '15' : '10'}:00:00 ${zone}`).date;
    assert.equal(said, at);
  }
});

test('a long List-Unsubscribe, List-ID or picture tag never closed is read quickly', () => {
  const open = '<'.repeat(60000);
  const mail = message('From: a@b.example', `List-Unsubscribe: ${open}`, `List-ID: ${open}`);
  within('the report', () => insightFor(mail));
  assert.equal(within('the list name', () => listName(open)), open);
  within('the pictures', () => insightFor({ ...mail, html: '<img'.repeat(60000) }));
  assert.equal(listName('"Weekly News" <news.example.com>'), 'Weekly News');
  assert.equal(listName('<news.example.com>'), 'news.example.com');
  assert.equal(listName('News <a> <b'), 'News  <b');
});

const DOTS = `${'.'.repeat(100000)}x`;
const NAMES = ['mx.host.example'];

test('a long server name in Authentication-Results is read quickly', () => {
  const mail = message('From: a@b.example', `Authentication-Results: ${DOTS}; dmarc=pass`);
  within('the stamp', () => stampOf(mail));
  within('the headers', () => trustedHeaders(mail, NAMES));
  within('the report', () => authenticationReport(mail, NAMES));
  assert.equal(within('the sender', () => senderVouched(mail, NAMES)).ok, false);
});

test('a long domain in header.from or in the From is read quickly', () => {
  const said = (from, checked) => message(`From: ${from}`, `Authentication-Results: mx.host.example; dmarc=pass header.from=${checked}`);
  assert.equal(within('header.from', () => senderVouched(said('a@b.example', DOTS), NAMES)).ok, false);
  assert.equal(within('the From', () => senderVouched(said(`a@${DOTS}`, 'b.example'), NAMES)).ok, false);
  assert.equal(senderVouched(said('a@b.example', 'b.example.'), NAMES).ok, true);
});

test('a long file name or subject is made into a file name quickly', () => {
  assert.equal(within('the attachment', () => attachmentFileName(DOTS)).length, 200);
  within('the subject', () => emlFileName({ subject: DOTS }));
  assert.equal(attachmentFileName('report.pdf. .'), 'report.pdf');
  assert.equal(emlFileName({ subject: 'Hello...' }), 'Hello.eml');
});

test('only what stands at the end is taken off', () => {
  assert.equal(withoutTrailing('a..b. .', '. '), 'a..b');
  assert.equal(withoutTrailing('a.b', '.'), 'a.b');
  assert.equal(withoutTrailing('...', '.'), '');
  assert.equal(withoutTrailing('', '.'), '');
});
