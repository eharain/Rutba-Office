// B13 (2.29.0): the rest of the Print "Should fix" list of the screen review of 22 November.
//
// Print sits in one place in every app; Image's Print says it is busy and is one job however often it
// is pressed; a picture is printed no larger than its own size unless asked, at the pixels to the inch
// its file says, or at a photo size; Mail fetches a message's pictures from the web once for a print
// and says on the paper when some are left out, and prints a whole conversation when asked; Calendar's
// paper names its calendars, says the agenda's dates, writes times as the computer's clock does and
// says when a month is empty; Contacts says what a search matched; Pictures says why Print is grey;
// the print service's own sentences are shown in the window's language.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { t, tn, setBare } from '@rutba/office-ui/messages';
import { pixelsPerInch } from '@rutba/imaging/probe';
import { pictureSheets, tilesFor, ownSizeMm, photoSheet, PHOTO_SIZES_MM } from '../apps/desktop/renderer/print-page.js';
import { imagePrintHtml, IMAGE_PRINT_SIZES } from '../apps/desktop/renderer/apps/image/print.js';
import { remotePictureUrls, messagePrintHtml, conversationPrintHtml } from '../apps/desktop/renderer/apps/mail/print.js';
import { calendarPrintHtml, clockWords } from '../apps/desktop/renderer/apps/calendar-print.js';
import { contactListPrintHtml } from '../apps/desktop/renderer/apps/contacts-print.js';
import { printFault } from '../apps/desktop/renderer/print-faults.js';
import { createPrintService, WEB_PICTURE_LIMIT } from '../apps/desktop/main/print.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const read = (rel) => fs.readFileSync(path.join(HERE, '..', rel), 'utf8');
const count = (text, piece) => text.split(piece).length - 1;

/* ── the resolution a picture's file says ───────────────────────────────── */

const be32 = (n) => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const ascii = (s) => [...s].map((c) => c.charCodeAt(0));
const chunk = (type, data) => [...be32(data.length), ...ascii(type), ...data, 0, 0, 0, 0];
const png = (phys) => new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  ...chunk('IHDR', [...be32(640), ...be32(480), 8, 2, 0, 0, 0]),
  ...(phys ? chunk('pHYs', [...be32(phys.x), ...be32(phys.x), phys.unit]) : []),
  ...chunk('IDAT', [1, 2, 3]),
  ...chunk('IEND', []),
]);
const jfif = (units, density) => new Uint8Array([
  0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, ...ascii('JFIF'), 0, 1, 1, units, density >> 8, density & 255, density >> 8, density & 255, 0, 0,
  0xff, 0xda, 0x00, 0x02, 0xff, 0xd9,
]);
/** A JPEG whose only resolution is in its EXIF, little-endian: XResolution as a fraction, and its unit. */
const exifJpeg = (num, den, unit) => {
  const tiff = [
    0x49, 0x49, 0x2a, 0x00, 8, 0, 0, 0,
    2, 0,
    0x1a, 0x01, 5, 0, 1, 0, 0, 0, 38, 0, 0, 0,
    0x28, 0x01, 3, 0, 1, 0, 0, 0, unit, 0, 0, 0,
    0, 0, 0, 0,
    num & 255, (num >> 8) & 255, 0, 0, den & 255, (den >> 8) & 255, 0, 0,
  ];
  const app1 = [...ascii('Exif'), 0, 0, ...tiff];
  const len = app1.length + 2;
  return new Uint8Array([0xff, 0xd8, 0xff, 0xe1, len >> 8, len & 255, ...app1, 0xff, 0xda, 0x00, 0x02, 0xff, 0xd9]);
};

test('a picture\'s own pixels to the inch are read from its PNG, JFIF or EXIF, and nonsense is none', () => {
  assert.equal(pixelsPerInch(png({ x: 11811, unit: 1 })), 300, '11811 pixels to the metre is 300 to the inch');
  assert.equal(pixelsPerInch(png({ x: 11811, unit: 0 })), null, 'a ratio with no unit says no size');
  assert.equal(pixelsPerInch(png(null)), null);
  assert.equal(pixelsPerInch(jfif(1, 72)), 72);
  assert.equal(pixelsPerInch(jfif(2, 118)), 299.72, 'dots to the centimetre');
  assert.equal(pixelsPerInch(jfif(0, 1)), null, 'an aspect ratio only');
  assert.equal(pixelsPerInch(exifJpeg(350, 1, 2)), 350);
  assert.equal(pixelsPerInch(exifJpeg(118, 1, 3)), 299.72);
  assert.equal(pixelsPerInch(jfif(1, 1)), null, 'a camera that writes 1 means nothing by it');
  assert.equal(pixelsPerInch(new Uint8Array(4)), null);
  assert.equal(pixelsPerInch(null), null);
});

/* ── picture sizes on paper ─────────────────────────────────────────────── */

test('a picture fitted to the page is made no larger than its own size, unless Fill is asked', () => {
  const own = ownSizeMm({ width: 300, height: 150, ppi: 300 });
  assert.ok(Math.abs(own.width - 25.4) < 1e-9 && Math.abs(own.height - 12.7) < 1e-9);
  const small = pictureSheets({ pictures: [{ url: 'rutba://blob/1', width: 300, height: 150, ppi: 300 }] });
  assert.ok(small.body.includes('style="max-width:25.4mm;max-height:12.7mm"'), small.body);
  const filled = pictureSheets({ pictures: [{ url: 'rutba://blob/1', width: 300, height: 150, ppi: 300 }], enlarge: true });
  assert.ok(!filled.body.includes('max-width:25.4mm'));
  const unknown = pictureSheets({ pictures: [{ url: 'rutba://blob/1' }] });
  assert.ok(!unknown.body.includes('max-width:'), 'a picture of no known size is fitted as before');

  assert.ok(imagePrintHtml({ url: 'rutba://blob/2', width: 300, height: 150, ppi: 300 }).includes('max-width:25.4mm'));
  assert.ok(!imagePrintHtml({ url: 'rutba://blob/2', width: 300, height: 150, ppi: 300, size: 'fill' }).includes('max-width:25.4mm'));
  assert.ok(imagePrintHtml({ url: 'rutba://blob/2', width: 96, height: 96 }).includes('max-width:25.4mm'), '96 to the inch when the file says nothing');
});

test('at its own size a picture is measured at the pixels to the inch its file says', () => {
  assert.equal(tilesFor({ width: 3000, height: 2000 }).sheets, 10);
  assert.equal(tilesFor({ width: 2000, height: 3000, ppi: 300 }).sheets, 1, '6.7 by 10 inches is one A4 sheet');
  assert.ok(tilesFor({ width: 2000, height: 3000 }).sheets > 1, 'the same pixels at 96 to the inch are not');
  const actual = imagePrintHtml({ url: 'rutba://blob/3', width: 2000, height: 3000, ppi: 300, size: 'actual' });
  assert.equal(count(actual, '<section class="sheet tile"'), 1);
});

test('a photo size prints the picture at that size, turned to its shape, smaller only on smaller paper', () => {
  assert.deepEqual(IMAGE_PRINT_SIZES, ['fit', 'fill', 'actual', '9x13', '10x15', '13x18', '15x20', '20x25']);
  const wide = photoSheet({ url: 'rutba://blob/4', width: 1800, height: 1200, size: '10x15' });
  assert.deepEqual(wide.box, { width: 152, height: 102 });
  assert.equal(wide.shrunk, false);
  assert.ok(wide.body.includes('width:152mm;height:102mm;object-fit:contain'));
  const tall = photoSheet({ url: 'rutba://blob/4', width: 1200, height: 1800, size: '10x15' });
  assert.deepEqual(tall.box, { width: 102, height: 152 });
  const onA5 = photoSheet({ url: 'rutba://blob/4', width: 1600, height: 2000, size: '20x25', options: { paper: 'A5' } });
  assert.equal(onA5.shrunk, true);
  assert.ok(onA5.box.width <= 148 - 25.4 + 1e-9);
  const html = imagePrintHtml({ url: 'rutba://blob/4', width: 1800, height: 1200, size: '13x18' });
  assert.equal(count(html, '<section class="sheet'), 1);
  assert.ok(html.includes(`width:${PHOTO_SIZES_MM['13x18'][1]}mm;height:${PHOTO_SIZES_MM['13x18'][0]}mm`));
});

/* ── Mail: pictures from the web, and conversations ─────────────────────── */

const LETTER = {
  subject: 'March news',
  from: [{ name: 'Shop', address: 'news@example.com' }],
  date: '2026-11-20T10:00:00Z',
  html: '<p>Hi</p><img src="https://img.example.com/a.png?x=1&amp;y=2"><img src="https://img.example.com/t.gif"><img src="http://plain.example.com/b.png">',
};

test('the pictures from the web a message draws are the ones the pane fetches, http and https, each once', () => {
  assert.deepEqual(remotePictureUrls(LETTER), ['https://img.example.com/a.png?x=1&y=2', 'https://img.example.com/t.gif', 'http://plain.example.com/b.png']);
  assert.deepEqual(remotePictureUrls({ html: '' }), []);
  assert.deepEqual(remotePictureUrls(null), []);
});

test('with the pictures held for the print the page reaches nothing on the web, and says what was left out', () => {
  const held = { 'https://img.example.com/a.png?x=1&y=2': 'rutba://blob/w1' };
  const html = messagePrintHtml(LETTER, { remote: true, held });
  assert.ok(html.includes('src="rutba://blob/w1"'));
  assert.ok(!/img-src[^;]*https:/.test(html), 'the print window fetches nothing');
  assert.ok(html.includes(t('Some pictures from the web could not be fetched, and are not printed.')));
  const whole = messagePrintHtml(LETTER, { remote: true, held: { 'https://img.example.com/a.png?x=1&y=2': 'rutba://blob/w1', 'https://img.example.com/t.gif': 'rutba://blob/w2' } });
  assert.ok(whole.includes(t('Some pictures from the web could not be fetched, and are not printed.')), 'the http picture was not fetched, and that is said');
  const all = messagePrintHtml(LETTER, { remote: true, held: { 'https://img.example.com/a.png?x=1&y=2': 'rutba://blob/w1', 'https://img.example.com/t.gif': 'rutba://blob/w2', 'http://plain.example.com/b.png': 'rutba://blob/w3' } });
  assert.ok(all.includes('src="rutba://blob/w3"') && !all.includes('class="note"'), 'a picture at an http address prints as the others do');
  const shut = messagePrintHtml(LETTER, {});
  assert.ok(shut.includes(t('Pictures from the web are not printed, as the message does not show them.')));
  const none = messagePrintHtml({ subject: 'Plain', html: '<p>no pictures</p>' }, {});
  assert.ok(!none.includes('class="note"'));
  assert.ok(messagePrintHtml(LETTER, { remote: true }).includes('https:;'), 'without held copies the old way still works');
});

test('a whole conversation prints oldest first, the open message with its pictures as shown', () => {
  const older = { id: 'm1', subject: 'Re: Plans', date: '2026-11-01T09:00:00Z', from: [{ address: 'a@example.com' }], html: '<p>First</p><img src="https://img.example.com/a.png">' };
  const newer = { id: 'm2', subject: 'Re: Plans', date: '2026-11-03T09:00:00Z', from: [{ address: 'b@example.com' }], html: '<p>Second</p><img src="https://img.example.com/b.png">' };
  const html = conversationPrintHtml([newer, older], { open: 'm2', remote: true, held: { 'https://img.example.com/b.png': 'rutba://blob/b' } });
  assert.ok(html.indexOf('First') < html.indexOf('Second'), 'oldest first');
  assert.equal(count(html, '<section class="one">'), 2);
  assert.ok(html.includes(tn(2, 'The conversation: {count} message.', 'The conversation: {count} messages, oldest first.')));
  assert.ok(html.includes('src="rutba://blob/b"'));
  assert.equal(count(html, t('Pictures from the web are not printed, as the message does not show them.')), 1, 'the other message\'s are not fetched');
  assert.ok(!/img-src[^;]*https:/.test(html));
});

test('each message of a conversation prints as the pane shows it, a decrypted one not signed by anyone known as plain text (R3)', () => {
  const UNSAFE = { encrypted: { status: 'decrypted' }, signed: null };
  const SIGNED = { encrypted: { status: 'decrypted' }, signed: { status: 'valid' } };
  const open = { id: 'm2', subject: 'Re: Pay', date: '2026-11-03T09:00:00Z', smime: SIGNED, html: '<p><b>Second</b></p><img src="https://img.example.com/b.png">' };
  const other = { id: 'm1', subject: 'Re: Pay', date: '2026-11-01T09:00:00Z', smime: UNSAFE, html: '<p><b>First</b> <a href="https://evil.example.com/x">here</a></p><img src="https://evil.example.com/y.png">' };
  const html = conversationPrintHtml([open, other], { open: 'm2', remote: true, links: true });
  const [first, second] = html.split('<section class="one">').slice(1);
  assert.ok(first.includes('<pre class="plain">'), 'the other message, decrypted and not signed, prints plain');
  assert.ok(!first.includes('<b>First</b>') && !first.includes('evil.example.com/x"') && !first.includes('<img'));
  assert.ok(second.includes('<b>Second</b>'), 'the open one, signed, prints as it is shown');
  assert.ok(/img-src[^;]*https:/.test(html), 'the open one\'s pictures as the pane shows them');

  // The open message decrypted and not signed: it prints plain with nothing fetched; the other, signed, as it is.
  const turned = conversationPrintHtml([{ ...open, smime: UNSAFE }, { ...other, smime: SIGNED }], { open: 'm2', remote: true, links: true });
  const [one, two] = turned.split('<section class="one">').slice(1);
  assert.ok(one.includes('<b>First</b>'));
  assert.ok(two.includes('<pre class="plain">') && !two.includes('<b>Second</b>'));
  assert.ok(!/img-src[^;]*https:/.test(turned), 'nothing is fetched for a message printed plain');
  // One message alone, the same rule.
  assert.ok(messagePrintHtml(other, { remote: true, links: true }).includes('<pre class="plain">'));
  // The dialog hands the pane's own plain on, and the page decides each message.
  assert.match(read('apps/desktop/renderer/apps/mail.js'), /const words = \{ options, remote: pictures === 'all', safe: pictures === 'safe', plain, links: !safety, held, \.\.\.pageWords\(\) \};/);
});

test('a message\'s pictures from the web are fetched once, only pictures, without cookies', async () => {
  const asked = [];
  // Answers as net.fetch gives them: a Response, its body a stream.
  const reply = (status, type, bytes, length = null) => new Response(status === 200 ? bytes : null, { status, headers: { 'content-type': type, ...(length ? { 'content-length': length } : {}) } });
  // A body that says no length and keeps coming, a megabyte at a time: how much of it was asked for is counted (R4).
  const MB = 1024 * 1024;
  let pulled = 0;
  const endless = new ReadableStream({
    pull(controller) {
      pulled += MB;
      if (pulled > WEB_PICTURE_LIMIT + 10 * MB) controller.close();
      else controller.enqueue(new Uint8Array(MB));
    },
  }, { highWaterMark: 0 });
  const web = {
    'https://img.example.com/a.png': reply(200, 'image/png', new Uint8Array([1, 2, 3])),
    'http://plain.example.com/b.png': reply(200, 'image/png', new Uint8Array([4, 5])),
    'https://img.example.com/page': reply(200, 'text/html', new Uint8Array([60])),
    'https://img.example.com/gone.png': reply(404, 'image/png', new Uint8Array([])),
    'https://img.example.com/huge.png': reply(200, 'image/png', new Uint8Array([1]), String(WEB_PICTURE_LIMIT + 1)),
    'https://img.example.com/endless.png': new Response(endless, { status: 200, headers: { 'content-type': 'image/png' } }),
  };
  const holds = [];
  const print = createPrintService({
    docs: {},
    holdBlob: (bytes, type, name, o) => { holds.push({ type, o }); return { url: `rutba://blob/${holds.length}`, size: bytes.length }; },
    webFetch: async (url, init) => {
      asked.push({ url, init });
      if (url.endsWith('throws.png')) throw new Error('offline');
      return web[url];
    },
  });
  const { held } = await print.webPictures({ urls: ['https://img.example.com/a.png', 'https://img.example.com/a.png', 'http://plain.example.com/b.png', 'file:///C:/a.png', 'rutba://blob/x', 'https://img.example.com/page', 'https://img.example.com/gone.png', 'https://img.example.com/huge.png', 'https://img.example.com/endless.png', 'https://img.example.com/throws.png'] });
  assert.deepEqual(held, { 'https://img.example.com/a.png': 'rutba://blob/1', 'http://plain.example.com/b.png': 'rutba://blob/2' });
  assert.ok(pulled <= WEB_PICTURE_LIMIT + 2 * MB, `a body with no length is read only to the limit (${pulled} bytes asked for)`);
  assert.equal(asked.filter((a) => a.url === 'https://img.example.com/a.png').length, 1, 'each address once');
  assert.ok(asked.every((a) => /^https?:/.test(a.url)), 'nothing but web addresses');
  assert.ok(asked.every((a) => a.init.credentials === 'omit' && a.init.referrerPolicy === 'no-referrer'));
  assert.deepEqual(holds[0], { type: 'image/png', o: { group: 'print-web', generation: '1' } });
  assert.deepEqual(await print.webPictures({ urls: [] }), { held: {} });
});

/* ── Calendar ───────────────────────────────────────────────────────────── */

const at = (day, h, m = 0) => new Date(2026, 10, day, h, m).getTime();

test('times are written as the computer\'s clock writes them, the hour in two digits', () => {
  assert.equal(clockWords(at(4, 9, 5), { hourCycle: 'h23' }), '09:05');
  assert.equal(clockWords(at(4, 21, 30), { hourCycle: 'h23' }), '21:30');
  assert.match(clockWords(at(4, 21, 30), { hourCycle: 'h12' }), /^09:30\s?PM$/i);
  const week = calendarPrintHtml({ view: 'week', from: new Date(2026, 10, 1), to: new Date(2026, 10, 8), slots: [{ summary: 'Late', start: at(3, 21), end: at(3, 22) }], hourCycle: 'h12' });
  assert.match(week, /<div class="t">09:00\s?PM – 10:00\s?PM<\/div>/i);
});

test('the paper names each calendar, says the agenda\'s dates, and says when a month is empty', () => {
  const calendars = [{ id: 'w', name: 'Work', colour: '#1a56c4' }, { id: 'h', name: 'Home <2>', colour: '#c0392b' }, { id: 'x', name: 'Unused', colour: '#000000' }];
  const slots = [{ summary: 'Stand-up', calendarId: 'w', start: at(10, 9), end: at(10, 9, 30) }, { summary: 'Dentist', calendarId: 'h', start: at(12, 15), end: at(12, 16) }];
  const agenda = calendarPrintHtml({ view: 'agenda', from: new Date(2026, 10, 1), to: new Date(2026, 11, 1), slots, calendars, title: 'Next 30 days' });
  assert.ok(agenda.includes(`<h1>${t('Agenda, {from} to {to}', { from: 'Sunday, November 1, 2026', to: 'Monday, November 30, 2026' })}</h1>`), 'its dates, not "the next 30 days"');
  assert.ok(agenda.includes('<p class="key">'));
  assert.ok(agenda.includes('Work</span>') && agenda.includes('Home &lt;2&gt;</span>'));
  assert.ok(!agenda.includes('Unused'), 'only the calendars on the paper');
  assert.ok(agenda.includes('Stand-up<span class="c"> · Work</span>'), 'named beside the event, not told by colour alone');
  const one = calendarPrintHtml({ view: 'day', from: new Date(2026, 10, 10), to: new Date(2026, 10, 11), slots: [slots[0]], calendars, title: 'Tuesday' });
  assert.ok(!one.includes('class="key"') && !one.includes('class="c"'), 'one calendar needs no key');

  const empty = calendarPrintHtml({ view: 'month', from: new Date(2026, 10, 30), cursor: new Date(2026, 11, 15), to: new Date(2027, 0, 11), slots, title: 'December 2026' });
  assert.ok(empty.includes(t('Nothing is on the calendar this month.')));
  const busy = calendarPrintHtml({ view: 'month', from: new Date(2026, 9, 26), cursor: new Date(2026, 10, 15), to: new Date(2026, 11, 7), slots, title: 'November 2026' });
  assert.ok(!busy.includes(t('Nothing is on the calendar this month.')));
});

/* ── Contacts, and the service's sentences ──────────────────────────────── */

test('a list printed with a search active says what was matched', () => {
  const cards = [{ display: 'Amina' }, { display: 'Bilal' }];
  const matched = contactListPrintHtml(cards, { matched: '  Karachi ' });
  assert.ok(matched.includes(tn(2, '{count} contact matching “{words}”', '{count} contacts matching “{words}”', { words: 'Karachi' }).replace(/“/g, '“')));
  assert.ok(contactListPrintHtml(cards).includes(tn(2, 'contacts.count-contact')));
});

/** print-faults.js with the Locker's sentences, bundled for node with the messages module they read (locker-words.js reads the JSX index). */
async function lockedFaults() {
  const { default: esbuild } = await import('esbuild');
  const out = await esbuild.build({
    stdin: {
      contents: "import './apps/desktop/renderer/print-locked-faults.js'; export { printFault } from './apps/desktop/renderer/print-faults.js'; export { setBare } from './packages/office-ui/src/messages.js';",
      resolveDir: path.join(HERE, '..'),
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
  const file = path.join(HERE, '..', 'node_modules', `.print-locked-faults-${process.pid}.mjs`);
  fs.writeFileSync(file, out.outputFiles[0].text);
  try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
}

test('the print service\'s own sentences come to the window in its words, names and numbers in place', async () => {
  assert.equal(printFault(new Error("Error invoking remote method 'print:page': Error: There is nothing to print.")), t('There is nothing to print.'));
  assert.equal(printFault(new Error('There is no page 9: this print has 3 pages.')), tn(3, 'There is no page {page}: this print has {count} page.', 'There is no page {page}: this print has {count} pages.', { page: '9' }));
  assert.equal(printFault(new Error('There is no page 2: this print has one page.')), tn(1, 'There is no page {page}: this print has {count} page.', 'There is no page {page}: this print has {count} pages.', { page: '2' }));
  // Save as PDF refused for pages of a file that opens only with its password (R1): the PDF app's own label.
  setBare(true);
  assert.equal(printFault(new Error("Error invoking remote method 'print:page-pdf': Error: This PDF is protected")), 'pdf protected');
  setBare(false);
  assert.equal(printFault(new Error('This PDF is protected')), t('pdf.pdf-protected'));
  // The Locker's sentences, kept apart with the Locker's words (print-locked-faults.js): bundled, as a build with the Locker has them.
  const locked = await lockedFaults();
  locked.setBare(true);
  assert.equal(locked.printFault(new Error('Payslip.pdf is in the Locker, and could not be printed without writing it out.')), 'name locker could', 'bare: the key, so it is a label of its own');
  assert.equal(locked.printFault(new Error('Payslip.pdf is in the Locker, so a PDF of it is not written outside it. To have a copy somewhere else, use Unlock or Send in the Locker.')), 'name locker pdf');
  locked.setBare(false);
  assert.equal(locked.printFault(new Error('Payslip.pdf is in the Locker, and could not be printed without writing it out.')), 'Payslip.pdf is in the Locker, and could not be printed without writing it out.');
  assert.equal(locked.printFault(new Error('There is nothing to print.')), 'There is nothing to print.');
  assert.equal(printFault(new Error('Payslip.pdf is in the Locker, so a PDF of it is not written outside it.')), 'Payslip.pdf is in the Locker, so a PDF of it is not written outside it.', 'not part of the shared list');
  assert.doesNotMatch(read('apps/desktop/renderer/print-faults.js').replace(/^\s*\/\/.*$/gm, ''), /Locker/, 'no Locker sentence in the shared list');
  assert.match(read('apps/desktop/renderer/print-faults.js'), /if \(process\.env\.RUTBA_LOCKER === '1'\) import\('\.\/print-locked-faults\.js'\);/);
  assert.equal(printFault(new Error('March could not be laid out for printing. (ERR_FAILED)')), t('{name} could not be laid out for printing. ({why})', { name: 'March', why: 'ERR_FAILED' }));
  assert.equal(printFault(new Error('The printer is out of paper.')), 'The printer is out of paper.', 'a sentence from elsewhere as it came');
  // Every sentence printFault knows is one the service says.
  const service = read('apps/desktop/main/print.js');
  for (const said of ['There is nothing to print.', 'There is no picture to print.', 'This build holds no pictures for the printer.', 'The pages to print are given as page numbers.', 'is in the Locker, and could not be printed without writing it out.', 'is in the Locker, so a PDF of it is not written outside it. To have a copy somewhere else, use Unlock or Send in the Locker.', 'could not be laid out for printing.']) {
    assert.ok(service.includes(said), said);
  }
  assert.match(read('apps/desktop/renderer/print.js'), /setSummary\(\{ error: printFault\(err\) \}\)/);
});

/* ── where Print is, and what it says ───────────────────────────────────── */

/** The Home tab's group a ribbon's Print button is in, and whether it is the group's last button. */
function printPlace(source, marker) {
  const at = source.indexOf(marker);
  assert.ok(at > 0, marker);
  const open = source.lastIndexOf('<Group label={', at);
  const label = /<Group label=\{t\('([^']+)'\)\}/.exec(source.slice(open))[1];
  const close = source.indexOf('</Group>', at);
  const after = source.slice(source.indexOf('/>', at) + 2, close);
  return { label, last: !/<Button\b/.test(after) };
}

test('Print is in one place in every app: the last button of the Home tab\'s file group', () => {
  const places = {
    calendar: printPlace(read('apps/desktop/renderer/apps/calendar.js'), "icon=\"print\" label={t('common.print')} title={t('calendar.print-view-shown')}"),
    contacts: printPlace(read('apps/desktop/renderer/apps/contacts.js'), "icon=\"print\" label={t('common.print')} title={t('contacts.print-chosen-contact')}"),
    image: printPlace(read('apps/desktop/renderer/apps/image.js'), 'data-role="print"'),
    pdf: printPlace(read('apps/desktop/renderer/apps/pdf/index.js'), 'data-role="print"'),
    pictures: printPlace(read('apps/desktop/renderer/apps/pictures.js'), 'data-role="ribbon-print"'),
  };
  for (const [app, place] of Object.entries(places)) {
    assert.ok(['common.files', 'common.file'].includes(place.label), `${app}: ${place.label}`);
    assert.ok(place.last, `${app}: Print is the group's last button`);
  }
  const mail = read('apps/desktop/renderer/apps/mail.js');
  assert.match(mail, /<Button tall icon="print" label=\{t\('common\.print'\)\} disabled=\{!answerable \|\| Boolean\(compose\)\} data-role="ribbon-print"/);
  assert.match(read('apps/desktop/renderer/apps/pdf/index.js'), /<Button tall icon="print"/, 'as large as everywhere else');
});

test('Image\'s Print is busy while the picture is drawn and one job however often pressed; Pictures says why it is grey', () => {
  const image = read('apps/desktop/renderer/apps/image.js');
  assert.match(image, /if \(!hasResult \|\| readyingNow\.current\) return;/);
  assert.match(image, /busy=\{readying\} onClick=\{startPrint\} data-role="print"/);
  assert.match(image, /ppi: pixelsPerInch\(original\)/);
  const pictures = read('apps/desktop/renderer/apps/pictures.js');
  assert.match(pictures, /title=\{printWhy \|\| t\('pictures\.print-picture-every'\)\} disabled=\{!canPrint\}/);
  assert.ok(pictures.includes("t('pictures.video-sound-not')"));
  assert.equal(t('pictures.video-sound-not'), 'A video or a sound is not printed. Choose a picture.');
});
