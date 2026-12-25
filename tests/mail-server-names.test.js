// Which Authentication-Results headers a safe sender is vouched by: the ones
// the account's own mail server writes, learnt from the mail fetched from it.
// Anyone can put such a header in a message they send, so once a server's name
// is known only its topmost one counts. Until then nothing changes. A name
// needs 20 messages, 90% of the newest, 10 From domains and 3 days.
//
// Against the test IMAP server (packages/mailbox/test/imap-server.js), run in
// this process. The header without a name is the form Microsoft documents for
// its own servers; the one header per check is as iCloud mail shows it.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createMailService } from '../apps/desktop/main/mail.js';
import { createServerNames, learnNames, stampOf, trustedHeaders } from '../apps/desktop/main/mail-server.js';
import { senderVouched } from '../apps/desktop/main/mail-insight.js';
import { imapServer } from '../packages/mailbox/test/imap-server.js';
import { MailStore } from '@rutba/mailbox/store';

const headers = (...values) => ({ headers: values.map((value) => ({ key: 'authentication-results', value })), from: [{ address: 'sam@bank.example' }] });
const pass = (id, domain = 'bank.example') => `${id}; dmarc=pass header.from=${domain}`;
const MICROSOFT = 'spf=pass (sender IP is 10.2.3.4) smtp.mailfrom=bank.example; contoso.example; dkim=none (message not signed) header.d=none; contoso.example; dmarc=pass action=none header.from=bank.example; compauth=pass reason=100';
const ICLOUD = ['bimi.icloud.com; bimi=none', 'arc.icloud.com; arc=none', 'dmarc.icloud.com; dmarc=pass header.from=bank.example', 'dkim-verifier.icloud.com; dkim=pass header.d=bank.example', 'spf.icloud.com; spf=pass smtp.mailfrom=bank.example'];

/** `n` sample entries of one stamp, over 12 From domains and 5 days. */
const sample = (values, n = 30, { domains = 12, days = 5 } = {}) => Array.from({ length: n }, (_, i) => ({ stamp: stampOf(headers(...values)), domain: `d${i % domains}.example`, day: `2026-12-0${1 + (i % days)}` }));

test('a name is learnt only from enough mail, domains and days', () => {
  const mx = [pass('mx.example.com')];
  assert.deepEqual(learnNames([], sample(mx)), ['mx.example.com']);
  assert.deepEqual(learnNames([], sample(mx, 19)), [], 'too few messages');
  assert.deepEqual(learnNames([], sample(mx, 30, { domains: 9 })), [], 'too few domains');
  assert.deepEqual(learnNames([], sample(mx, 30, { days: 2 })), [], 'too few days');
  assert.deepEqual(learnNames([], [...sample(mx, 26), ...sample([], 4)]), [], 'under nine in ten');
  assert.deepEqual(learnNames([], [...sample(mx, 27), ...sample([], 3)]), ['mx.example.com']);
});

test('a server that writes no name, no header at all, or one header per check', () => {
  assert.deepEqual(learnNames([], sample([MICROSOFT])), ['']);
  assert.deepEqual(learnNames([], sample([])), ['none']);
  assert.deepEqual(learnNames([], [...sample(['mx1.example.com; spf=none'], 15), ...sample(['mx2.example.com; spf=none'], 15)]), ['*.example.com']);
  assert.deepEqual(learnNames([], [...sample(['mx1.co.uk; spf=none'], 15), ...sample(['mx2.co.uk; spf=none'], 15)]), [], 'never a whole suffix');
  const [stack] = learnNames([], sample(ICLOUD));
  assert.equal(stack, '+arc.icloud.com,bimi.icloud.com,dkim-verifier.icloud.com,dmarc.icloud.com,spf.icloud.com');
  assert.deepEqual(trustedHeaders(headers(...ICLOUD), [stack]).length, 5);
});

test('only the topmost header of a learnt name is read, and a second copy spoils it', () => {
  const vouched = (names, ...values) => senderVouched(headers(...values), names).ok;
  const names = ['mx.example.com'];
  assert.equal(vouched(names, pass('mx.example.com'), pass('mx.other.example')), true);
  assert.equal(vouched(names, pass('mx.forged.example'), pass('mx.example.com')), false);
  assert.equal(vouched(names, pass('mx.example.com'), pass('mx.example.com')), false, 'a second copy');
  assert.equal(vouched(names, MICROSOFT), false);
  assert.equal(vouched([], pass('mx.example.com')), false, 'nothing learnt yet');
  assert.equal(vouched([''], MICROSOFT), true);
  assert.equal(vouched([''], MICROSOFT, MICROSOFT), false);
  assert.equal(vouched([''], pass('mx.forged.example')), false);
  assert.equal(vouched(['none'], pass('mx.example.com')), false, 'its server writes none');
  assert.equal(vouched(['*.example.com'], pass('mx2.example.com')), true);
  assert.equal(vouched(['*.example.com'], pass('mx2.example.com'), pass('mx1.example.com')), false);
  const stack = learnNames([], sample(ICLOUD));
  assert.equal(vouched(stack, ...ICLOUD), true);
  assert.equal(vouched(stack, ...ICLOUD, 'dmarc.icloud.com; dmarc=pass header.from=bank.example'), false, 'a second copy');
  assert.equal(vouched(stack, ...ICLOUD, pass('extra.icloud.com')), false, 'a name the server does not use');
  assert.equal(vouched(stack, ...ICLOUD.map((v) => v.replace('dmarc=pass', 'dmarc=fail'))), false, 'any DMARC failure');
  assert.equal(vouched(names, 'mx.example.com; spf=pass smtp.mailfrom=bank.example; dmarc=pass header.from=bank.example; dmarc=fail header.from=x.example'), false);
  assert.equal(senderVouched({ ...headers(pass('mx.example.com')), imported: true }, []).ok, false);
  assert.equal(senderVouched({ ...headers(pass('mx.example.com')), source: 'pst' }, names).ok, false);
});

test('a new name has to pass the same test on the mail since the old one', () => {
  const old = sample([pass('mx.example.com')], 40);
  const now = (n) => sample([pass('in.example.net')], n);
  assert.deepEqual(learnNames(['mx.example.com'], [...now(19), ...old]), ['mx.example.com']);
  assert.deepEqual(learnNames(['mx.example.com'], [...now(20), ...old]), ['mx.example.com', 'in.example.net']);
  // Mail that arrived under another name, among the server's own, teaches nothing.
  assert.deepEqual(learnNames(['mx.example.com'], [...old.slice(0, 1), ...now(30), ...old]), ['mx.example.com']);
  assert.deepEqual(learnNames(['none'], [...now(20), ...sample([], 40)]), ['in.example.net']);
  // A second receiving server comes into use, and neither is enough alone: the domain they share.
  const mx = [pass('mx.example.com')];
  const two = Array.from({ length: 20 }, () => [...sample(mx, 1), ...sample([pass('mx2.example.com')], 1)]).flat();
  assert.deepEqual(learnNames(['mx.example.com'], two.map((e, i) => ({ ...e, domain: `d${i % 12}`, day: `${i % 5}` }))), ['mx.example.com', '*.example.com']);
});

const message = (n, id, { from = `news@d${n % 12}.example`, day = 1 + (n % 5), also = [] } = {}) => [
  ...[...(id === null ? [] : [pass(id, from.split('@')[1])]), ...also].map((v) => `Authentication-Results: ${v}`),
  `From: ${from}`, 'To: sam@checks.example', `Subject: Message ${n}`, `Date: ${new Date(Date.UTC(2026, 11, day, 9, n % 60)).toUTCString()}`,
  `Message-ID: <names-${n}@checks.example>`, '', 'Hello.', '',
].join('\r\n');

function fakeStores(settings = new Map()) {
  return {
    settings: { get: (k, f) => (settings.has(k) ? structuredClone(settings.get(k)) : f), set: (k, v) => settings.set(k, structuredClone(v)), delete: (k) => settings.delete(k), all: () => ({}) },
    secrets: { available: () => true, get: () => 'check', set: () => {}, delete: () => {}, keys: () => [] },
  };
}

test('a safe sender on a new account, a learnt one, and after the server changes its name', async (t) => {
  const server = await imapServer({});
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-names-'));
  const stores = fakeStores();
  const mail = createMailService({ stores, holdBlob: () => ({ url: '' }), broadcast: () => {}, userData, smtp: { send: async () => ({}) } });
  t.after(async () => { await mail.close?.(); await server.close(); });
  const { id: accountId } = mail.addAccount({ account: server.account(), password: 'check' });
  stores.settings.set('mail.junk', { safe: ['help@bank.example'] });
  let n = 0;
  const bank = (id, extra = {}) => { server.deliver('INBOX', message(++n, id, { from: 'help@bank.example', ...extra })); return `names-${n}@checks.example`; };
  const others = (count, id) => { for (let i = 0; i < count; i++) server.deliver('INBOX', message(++n, id)); };
  const safety = (messageId) => {
    const row = mail.messages({ accountId, folder: 'INBOX', limit: 1000 }).rows.find((r) => r.messageId === messageId);
    return mail.insight({ accountId, folder: 'INBOX', id: row.id }).safety;
  };
  const names = () => stores.settings.get('mail.servers')?.[accountId]?.names;

  // A new account: nobody is vouched for until the name its server signs with is learnt.
  const early = bank('mx.example.com');
  await mail.sync({ accountId });
  assert.deepEqual(names(), []);
  assert.deepEqual([safety(early).off, safety(early).held], [false, 'learning']);

  others(30, 'mx.example.com');
  const honest = bank('mx.example.com');
  const forged = bank('mx.forged.example');
  const twice = bank('mx.example.com', { also: [pass('mx.example.com')] });
  await mail.sync({ accountId });
  assert.deepEqual(names(), ['mx.example.com']);
  assert.equal(safety(honest).off, true);
  assert.equal(safety(early).off, true);
  assert.deepEqual([safety(forged).off, safety(forged).held], [false, 'none']);
  assert.equal(safety(twice).off, false);

  // The same host, a new name: held until the name has passed the same test.
  const first = bank('in.example.net');
  await mail.sync({ accountId });
  assert.equal(safety(first).off, false);
  others(30, 'in.example.net');
  const renamed = bank('in.example.net');
  await mail.sync({ accountId });
  assert.deepEqual(names(), ['mx.example.com', 'in.example.net']);
  assert.equal(safety(renamed).off, true);
  assert.equal(safety(first).off, true);
  assert.equal(safety(honest).off, true);
  assert.equal(safety(forged).off, false);

  // Mail brought in from a file vouches for nobody, whatever its header says.
  const file = path.join(userData, 'old.mbox');
  fs.writeFileSync(file, `From help@bank.example Thu Dec 03 09:00:00 2026\r\n${message(900, 'mx.example.com', { from: 'help@bank.example' })}\r\n`);
  mail.import({ path: file, accountId });
  const folder = mail.folders({ accountId }).find((f) => f.path === 'old').path;
  const [row] = mail.messages({ accountId, folder, limit: 10 }).rows;
  assert.equal(mail.insight({ accountId, folder, id: row.id }).safety.off, false);

  // Nor a .eml added to a folder, before the server has it and after.
  const added = 'names-901@checks.example';
  await mail.importEml({ accountId, folder: 'INBOX', files: [{ name: 'one.eml', bytes: Buffer.from(message(901, 'mx.example.com', { from: 'help@bank.example' })) }] });
  assert.equal(safety(added).off, false);
  await mail.sync({ accountId });
  assert.equal(safety(added).off, false);
});

test('another incoming host starts again, on the mail that comes from it', async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-names-'));
  const store = new MailStore(root);
  const settings = fakeStores().settings;
  let host = 'imap.example.com';
  let clock = Date.UTC(2026, 11, 10);
  const server = createServerNames({ settings, store, account: () => ({ imap: { host } }), now: () => clock });
  let uid = 0;
  const fetched = (count, id, extra = {}) => store.putMany('a', 'INBOX', Array.from({ length: count }, () => {
    uid++;
    return { ...headers(pass(id)), messageId: `${uid}@x`, uid, from: [{ address: `n@d${uid % 12}.example` }], date: new Date(Date.UTC(2026, 11, 1 + (uid % 5), 9, uid % 60)).toISOString(), ...extra };
  }));
  // Imported mail is not counted, even where it has a place at the server.
  fetched(30, 'mx.file.example', { imported: true });
  await server.learn('a');
  assert.deepEqual(server.namesFor('a'), []);
  fetched(30, 'mx.example.com');
  await server.learn('a');
  assert.deepEqual(server.namesFor('a'), ['mx.example.com']);

  host = 'mail.example.net';
  assert.deepEqual(server.namesFor('a'), [], 'the new host has taught nothing yet');
  await server.learn('a');
  assert.deepEqual(server.namesFor('a'), [], 'mail kept from the old host is not counted');
  clock = Date.UTC(2026, 11, 12);
  for (let i = 0; i < 30; i++) fetched(1, 'mx.example.net', { date: new Date(Date.UTC(2026, 11, 11 + (i % 4), 9, i)).toISOString() });
  await server.learn('a');
  assert.deepEqual(server.namesFor('a'), ['mx.example.net']);
});
