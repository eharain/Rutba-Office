// A message stored before the address reader was rewritten keeps what that
// reader made of its headers. Read again, it goes by what the headers kept with
// it say: the record and its list row are corrected then, wherever it is read
// from. A message without its headers stays as it is.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { MailStore } from '@rutba/mailbox/store';
import { replyRecipients } from '@rutba/mailbox/reply';

// deliverTest, the stand-in for an IMAP fetch, runs only in a check run.
process.env.RUTBA_OFFICE_VERIFY_APPS = '1';
const { createMailService } = await import('../apps/desktop/main/mail.js');

/** The header, what it says, and what the older reader made of it. */
const FROM = '"Bank <help@bank.example>" <x@evil.example>';
const SAYS = 'x@evil.example';
const OLD = { name: '"Bank', address: 'help@bank.example', display: '"Bank <help@bank.example>' };

const RAW = [
  `From: ${FROM}`,
  'To: "Team <team@bank.example>" <me@example.com>',
  'Cc: "Ops <ops@bank.example>" <y@evil.example>',
  'Reply-To: "Desk <desk@bank.example>" <z@evil.example>',
  'Subject: Your account',
  'Date: Tue, 01 Dec 2026 10:00:00 +0000',
  'Message-ID: <stored-1@evil.example>',
  '',
  'Please answer.',
].join('\r\n');

const at = (address) => [{ name: null, address, display: address }];

/** The record as the older reader left it. */
const asOld = (record) => ({
  ...record,
  from: [OLD],
  to: at('team@bank.example'),
  cc: at('ops@bank.example'),
  replyTo: at('desk@bank.example'),
});

async function setUp({ keptHeaders = true } = {}) {
  const settings = new Map();
  const stores = {
    settings: { get: (k, f) => (settings.has(k) ? settings.get(k) : f), set: (k, v) => settings.set(k, v), delete: (k) => settings.delete(k), all: () => ({}) },
    secrets: { available: () => true, get: () => null, set: () => {}, delete: () => {}, keys: () => [] },
  };
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-stored-'));
  const mail = createMailService({ stores, holdBlob: () => ({ url: '' }), broadcast: () => {}, userData, smtp: { send: async () => ({ messageId: 'x' }) } });
  const accountId = mail.addAccount({ account: { email: 'me@example.com', name: 'Me', imap: { host: 'h', port: 993 }, smtp: { host: 'h', port: 465 } }, password: 'secret' }).id;
  await mail.deliverTest({ accountId, raw: RAW });
  const root = path.join(userData, 'mail');
  const store = new MailStore(root);
  const { id } = store.list(accountId, 'Inbox').rows[0];
  const record = asOld(store.get(accountId, 'Inbox', id));
  if (!keptHeaders) delete record.headers;
  store.put(accountId, 'Inbox', record, { force: true });
  const where = { accountId, folder: 'Inbox', id };
  const row = () => mail.messages({ accountId, folder: 'Inbox', limit: 10 }).rows[0];
  const onDisk = () => {
    const file = fs.readdirSync(root, { recursive: true }).find((f) => String(f).endsWith(`${id}.json`));
    return JSON.parse(fs.readFileSync(path.join(root, String(file)), 'utf8'));
  };
  assert.equal(row().from.address, OLD.address, 'the list starts with the older answer');
  return { mail, accountId, id, where, row, onDisk };
}

const addresses = (list) => (list || []).map((a) => a.address);

test('opening a stored message reads its addresses again and corrects the record and its row', async () => {
  const { mail, where, row, onDisk, id } = await setUp();
  const message = mail.message(where);
  assert.deepEqual(
    [addresses(message.from), addresses(message.to), addresses(message.cc), addresses(message.replyTo)],
    [[SAYS], ['me@example.com'], ['y@evil.example'], ['z@evil.example']],
  );
  assert.equal(message.id, id, 'the id stays');
  assert.equal(row().from.address, SAYS);
  assert.deepEqual(addresses(row().to), ['me@example.com']);
  assert.deepEqual(addresses(onDisk().from), [SAYS]);
});

test('Reply and Reply all from the list go by the right address', async () => {
  // The window opens the row and answers what it was given; nothing was read before.
  const { mail, where } = await setUp();
  const { to, cc } = replyRecipients(mail.message(where), { all: true, me: 'me@example.com' });
  assert.match(to.join(), /z@evil\.example/);
  assert.match(cc.join(), /y@evil\.example/);
  assert.doesNotMatch([...to, ...cc].join(), /<[^>]*@bank\.example>$/);
  const second = await setUp();
  const draft = second.mail.replyTo({ ...second.where, me: 'me@example.com', text: 'Yes.' });
  assert.match(String(draft.to), /z@evil\.example/);
});

test('a rules run and Block Sender read the message before going by its row', async () => {
  const rules = [{ id: 'r', name: 'Bank', conditions: [{ field: 'fromAddress', op: 'is', value: OLD.address }], actions: [{ type: 'star' }] }];
  const one = await setUp();
  assert.equal(one.mail.testRules({ accountId: one.accountId, folder: 'Inbox', rules }).matched, 0);
  assert.equal(one.row().from.address, SAYS);
  const two = await setUp();
  assert.equal(two.mail.runRules({ accountId: two.accountId, folder: 'Inbox', rules }).starred, 0);
  const three = await setUp();
  assert.deepEqual((await three.mail.senders({ messages: [three.where] })).map((s) => s.address), [SAYS]);
});

test('a stored message without its headers stays as it is', async () => {
  const { mail, where, row, onDisk } = await setUp({ keptHeaders: false });
  assert.deepEqual(addresses(mail.message(where).from), [OLD.address]);
  assert.equal(row().from.address, OLD.address);
  assert.deepEqual(addresses(onDisk().from), [OLD.address]);
});

/** A store of its own holding messages as the older reader left them. */
function oldStore(subjects) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-stored-'));
  const store = new MailStore(root);
  store.upsertFolder('a', { path: 'Work', name: 'Work' });
  for (const subject of subjects) {
    store.put('a', 'Work', { subject, messageId: `${subject}@evil.example`, from: [OLD], to: [], headers: [{ name: 'From', key: 'from', value: FROM }] });
  }
  return { root, store };
}

test('a folder renamed keeps the corrected rows', () => {
  const { store } = oldStore(['one', 'two']);
  store.renameFolder('a', 'Work', 'Done');
  assert.deepEqual(store.list('a', 'Done').rows.map((r) => [r.folder, r.from.address]), [['Done', SAYS], ['Done', SAYS]]);
});

test('rows made again from the files of a spoiled list are read the new way', () => {
  const { root, store } = oldStore(['one', 'two', 'three']);
  const file = path.join(root, String(fs.readdirSync(root, { recursive: true }).find((f) => String(f).endsWith('index.jsonl'))));
  const lines = fs.readFileSync(file, 'utf8').split('\n');
  fs.writeFileSync(file, ['{spoiled', '{spoiled', ...lines.slice(2)].join('\n'));
  const rows = store.list('a', 'Work').rows;
  assert.equal(rows.length, 3);
  assert.equal(rows.filter((r) => r.from.address === SAYS).length, 2);
});
