// B65 (2.29.0): the Print button is ready at once on a busy computer.
//
// The dialog greys Print until it has the list of printers, and the list waited for Windows to
// name the default printer: one reg.exe, a few hundredths of a second on a quiet computer and
// several seconds on a busy one. Now the list comes at once. The default comes with it only when
// Windows names it in a moment, or named it for an earlier dialog; otherwise the dialog asks again
// and moves to the default when it is named, and a Print pressed before then waits for it, so a
// job never goes to whichever printer sorted first.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createPrintService, DEFAULT_WAIT_MS } from '../apps/desktop/main/print.js';
import { createPrinterFacts } from '../apps/desktop/main/printer-facts.js';

const REG = '\r\nHKEY_CURRENT_USER\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows\r\n    Device    REG_SZ    Office Laser,winspool,Ne01:\r\n\r\n';

/** A reg.exe that answers only when told to, as a busy computer's does. */
function slowReg() {
  const asked = [];
  const reg = () => new Promise((resolve) => asked.push(resolve));
  return { asked, reg, answer: (text = REG) => asked.splice(0).forEach((resolve) => resolve(text)) };
}

const windowWith = (names) => ({ webContents: { getPrintersAsync: async () => names.map((name) => ({ name, displayName: name, description: '', options: {} })) } });
const LISTED = ['Label printer', 'Fax', 'Office Laser'];
const service = (facts) => createPrintService({ docs: {}, electron: { BrowserWindow: class {} }, facts });

test('the default printer is not waited for longer than a moment, and then is known at once', async () => {
  const slow = slowReg();
  const facts = createPrinterFacts({ platform: 'win32', reg: slow.reg, spooler: async () => null });

  const started = Date.now();
  assert.equal(await facts.defaultSoon(40), undefined, 'not known yet, which is not "none"');
  assert.ok(Date.now() - started < 1000, 'the answer did not wait for reg.exe');
  assert.equal(slow.asked.length, 1, 'one reg.exe, still running');

  slow.answer();
  assert.equal(await facts.defaultName(), 'Office Laser');
  assert.equal(slow.asked.length, 0);

  // A later dialog has the name at once, and Windows is asked again behind it for the one after.
  assert.equal(await facts.defaultSoon(40), 'Office Laser');
  assert.equal(slow.asked.length, 1);
  // A read that fails keeps the name the last one gave.
  slow.answer(null);
  assert.equal(await facts.defaultName(), 'Office Laser');
});

test('the spooler naming the default makes the next quick read know it', async () => {
  const slow = slowReg();
  const facts = createPrinterFacts({
    platform: 'win32',
    reg: slow.reg,
    spooler: async () => JSON.stringify([{ n: 'Fax', d: false, w: false, s: 0, x: 3, e: 0 }, { n: 'Office Laser', d: true, w: false, s: 0, x: 3, e: 0 }]),
  });
  await facts.states();
  assert.equal(await facts.defaultSoon(40), 'Office Laser');
});

test('another system is not asked, and names no default', async () => {
  const facts = createPrinterFacts({ platform: 'linux', reg: async () => { throw new Error('not asked'); }, spooler: async () => { throw new Error('not asked'); } });
  assert.equal(await facts.defaultSoon(40), null);
});

test('the list of printers comes at once while Windows is slow to name the default', async () => {
  const slow = slowReg();
  const print = service(createPrinterFacts({ platform: 'win32', reg: slow.reg, spooler: async () => null }));

  const started = Date.now();
  const list = await print.printers(undefined, windowWith(LISTED));
  assert.ok(Date.now() - started < DEFAULT_WAIT_MS + 750, `listed in ${Date.now() - started} ms`);
  assert.deepEqual(list.map((p) => p.name), LISTED);
  assert.ok(list.every((p) => !p.default), 'no default marked: the dialog asks again');

  // Asked to settle, the list waits for Windows and names the default first.
  const settling = print.printers({ settle: true }, windowWith(LISTED));
  // Windows answers once the list has asked it: the read still running from the quick list is the one it waits on.
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(slow.asked.length, 1, 'no second reg.exe while one is running');
  slow.answer();
  const settled = await settling;
  assert.deepEqual(settled.map((p) => [p.name, p.default]), [['Office Laser', true], ['Label printer', false], ['Fax', false]]);

  // The next dialog has it at once.
  const next = await print.printers(undefined, windowWith(LISTED));
  assert.equal(next[0].name, 'Office Laser');
  assert.equal(next[0].default, true);
  slow.answer();
});

test('the dialog does not grey Print for the default, and a Print pressed early waits for it', () => {
  const src = fs.readFileSync(new URL('../apps/desktop/renderer/print.js', import.meta.url), 'utf8');
  const print = /<Button primary label=\{busy \? t\('print\.printing'\) : t\('common\.print'\)\}[^>]*disabled=\{([^}]*)\}/.exec(src);
  assert.ok(print, 'the Print button is found');
  assert.equal(print[1].trim(), 'busy || stopped || !ready', 'greyed only while printing, stopped, or with no list');
  assert.match(src, /shell\.print\.printers\(\{ settle: true \}\)/, 'asks again for the default when the quick list named none');
  assert.match(src, /const target = await printerToSend\(\);\s*const how = \{ printer: target,/, 'Print sends to the settled printer');
});
