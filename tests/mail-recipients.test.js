// B87: a comma inside a recipient's name no longer splits one recipient into
// two. "First, Company <name@example.com>" typed without quotes is one
// recipient; a bare word or an address with no domain is refused by the
// tools for assistants and by Send, never given the account's own domain.
import test from 'node:test';
import assert from 'node:assert/strict';
import { parseAddresses } from '@rutba/mailbox/mime';
import { readRecipients, recipientLine, recipientAddresses, badRecipients, wholeAddress, writeMailbox } from '@rutba/mailbox/recipients';
import { createReachTools } from '../apps/desktop/main/mcp/reach-tools.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');

test('a comma before the address belongs to the name when no address comes before it', () => {
  const one = parseAddresses('First, Company <name@example.com>');
  assert.equal(one.length, 1);
  assert.equal(one[0].name, 'First, Company');
  assert.equal(one[0].address, 'name@example.com');
  // Several words, then other recipients after it.
  assert.deepEqual(parseAddresses('Smith, John, Jr <j@x.example>, a@b.example').map((r) => [r.name, r.address]), [['Smith, John, Jr', 'j@x.example'], [null, 'a@b.example']]);
  // An address before the comma: two recipients, as before.
  assert.deepEqual(parseAddresses('a@b.example, Company <c@d.example>').map((r) => r.address), ['a@b.example', 'c@d.example']);
  // Quoted, as before.
  assert.equal(parseAddresses('"Last, First" <d@e.example>')[0].name, 'Last, First');
  // A semicolon always separates.
  assert.deepEqual(parseAddresses('First; Company <c@d.example>').map((r) => r.address), ['First', 'c@d.example']);
  // A bare word followed by a bare address stays a bare word of its own.
  assert.deepEqual(parseAddresses('bob, carol@x.example').map((r) => r.address), ['bob', 'carol@x.example']);
  // A bare <address> after a word does not take the word: nothing names it.
  assert.deepEqual(parseAddresses('bob, <c@d.example>').map((r) => r.address), ['bob', 'c@d.example']);
  // The older shapes still read as they did.
  assert.deepEqual(parseAddresses('a@b.c, "Last, First" <d@e.f>, g@h.i (A Person)').map((x) => x.address), ['a@b.c', 'd@e.f', 'g@h.i']);
});

test('a whole address has something before the @ and a domain after it', () => {
  for (const ok of ['a@b.example', 'name@example.com', 'x@localhost', 'u@[192.0.2.1]', 'first.last+tag@sub.example.co.uk']) assert.equal(wholeAddress(ok), true, ok);
  for (const bad of ['', 'First', 'name@', '@example.com', 'two words@example.com', 'a@.example', 'a@example.', 'a@ex..ample']) assert.equal(wholeAddress(bad), false, bad);
});

test('the line is written back with each name quoted where it needs to be', () => {
  assert.equal(recipientLine('First, Company <name@example.com>'), '"First, Company" <name@example.com>');
  assert.equal(recipientLine('Company <c@d.example>, a@b.example'), 'Company <c@d.example>, a@b.example');
  assert.equal(recipientLine('"Zoë Ray" <z@x.example>'), '"Zoë Ray" <z@x.example>');
  assert.equal(recipientLine('"Ray (work)" <z@x.example>'), '"Ray (work)" <z@x.example>');
  assert.equal(recipientLine(''), '');
  assert.equal(recipientLine(undefined), undefined);
  // Read again, the written line is the same recipients.
  const again = readRecipients(recipientLine('First, Company <name@example.com>, Smith, J <j@x.example>'));
  assert.deepEqual(again.map((r) => [r.name, r.address]), [['First, Company', 'name@example.com'], ['Smith, J', 'j@x.example']]);
  assert.deepEqual(recipientAddresses('First, Company <name@example.com>', 'b@c.example'), ['name@example.com', 'b@c.example']);
});

test('recipients that are not whole addresses are named as written', () => {
  assert.deepEqual(badRecipients('First, Company <name@example.com>'), []);
  assert.deepEqual(badRecipients('bob, carol@x.example', 'Dan <dan@>'), ['bob', 'Dan <dan@>']);
  assert.deepEqual(badRecipients('', undefined), []);
});

/** The tools for assistants, with a mail that only notes what it keeps. */
function tools() {
  const drafts = [];
  const settings = { get: (k, f) => (k === 'mail.accounts' ? [{ id: 'a1', email: 'me@home.example', name: 'Me', ai: 'prepare' }] : f), set() {} };
  // Mail reads the recipients for the tools (service.readRecipients), by these same rules.
  const mail = { accounts: () => settings.get('mail.accounts', []), archives: () => [], readRecipients: ({ lines }) => ({ bad: badRecipients(...lines), lines: lines.map((l) => recipientLine(l)) }), saveDraft: async (args) => { drafts.push(args); return { id: 'd1' }; } };
  const reach = createReachTools({ settings, mail, confirm: { ask: async () => ({}) }, files: { readable: (p) => p } });
  return { reach, drafts };
}

test('create_draft keeps a name with a comma as one recipient, quoted', async () => {
  const { reach, drafts } = tools();
  const r = await reach.call('create_draft', { account: 'me@home.example', to: 'First, Company <name@example.com>', subject: 'Hello', text: 'Hi' });
  assert.match(textOf(r.result), /Kept a draft/);
  assert.equal(drafts.length, 1);
  assert.equal(drafts[0].draft.to, '"First, Company" <name@example.com>');
  assert.deepEqual(readRecipients(drafts[0].draft.to).map((x) => x.address), ['name@example.com']);
});

test('create_draft refuses a bare word or an address with no domain, with a plain reason, and makes nothing', async () => {
  const { reach, drafts } = tools();
  const r = await reach.call('create_draft', { account: 'me@home.example', to: 'bob, carol@x.example', subject: 'Hello' });
  assert.equal(r.result.isError, true);
  assert.match(textOf(r.result), /^bob is not a whole address, so nothing was made\. Write each recipient as name@example\.com/);
  const cc = await reach.call('create_draft', { account: 'me@home.example', to: 'a@b.example', cc: 'dan@' });
  assert.match(textOf(cc.result), /dan@ is not a whole address/);
  assert.equal(drafts.length, 0);
});

/* ── Send, through the mail service itself ─────────────────────────────── */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createMailService } from '../apps/desktop/main/mail.js';
import { imapServer } from '../packages/mailbox/test/imap-server.js';

function fakeStores() {
  const settings = new Map();
  const secrets = new Map();
  return {
    settings: { get: (k, f) => (settings.has(k) ? structuredClone(settings.get(k)) : f), set: (k, v) => settings.set(k, structuredClone(v)), delete: (k) => settings.delete(k), all: () => Object.fromEntries(settings) },
    secrets: { available: () => true, get: (k) => secrets.get(k) ?? null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k), keys: () => [...secrets.keys()] },
  };
}

test('Send: a name with a comma goes as one recipient, and a bare word is never sent', async () => {
  const server = await imapServer({});
  const sent = [];
  const service = createMailService({
    stores: fakeStores(),
    holdBlob: () => ({ url: '' }),
    broadcast: () => {},
    userData: fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-recipients-')),
    smtp: { async send({ draft }) { sent.push(draft); return { messageId: '<ok@smtp>' }; } },
  });
  try {
    const { id: accountId } = service.addAccount({ account: server.account(), password: 'check' });
    await service.send({ accountId, draft: { to: 'First, Company <amina@work.example>', subject: 'Hello', text: 'Hi.' } });
    assert.equal(sent.length, 1);
    assert.deepEqual(sent[0].envelope.to, ['amina@work.example']);
    assert.match(String(sent[0].raw), /^To: "First, Company" <amina@work\.example>/m);
    await assert.rejects(service.send({ accountId, draft: { to: 'bob, amina@work.example', subject: 'Hello', text: 'Hi.' } }), (err) => err.code === 'bad-recipient' && /bob is not a whole address/.test(err.message));
    assert.equal(sent.length, 1, 'nothing more went');
    // A draft keeps the same one recipient, quoted.
    const { id } = await service.saveDraft({ accountId, draft: { to: 'First, Company <amina@work.example>', subject: 'Kept', text: 'Later.' } });
    const kept = service.message({ accountId, folder: 'Drafts', id }) || service.messages({ accountId, folder: 'Drafts', limit: 10 }).rows.find((r) => r.id === id);
    assert.deepEqual((kept.to || []).map((r) => [r.name, r.address]), [['First, Company', 'amina@work.example']]);
  } finally {
    await server.close();
  }
});

/* Names, comments and groups, read as RFC 5322 writes them (B166). */

const read = (text) => parseAddresses(text).map((r) => r.address);

test('brackets inside a quoted name or a comment are words, not an address', () => {
  assert.deepEqual(read('"Bank <help@bank.example>" <x@other.example>'), ['x@other.example']);
  assert.equal(parseAddresses('"Bank <help@bank.example>" <x@other.example>')[0].name, 'Bank <help@bank.example>');
  assert.deepEqual(read('Victim (x(y) <evil@evil.example>) <v@ok.example>'), ['v@ok.example']);
  assert.deepEqual(read('"a\\"; <evil@evil.example>" <v@ok.example>'), ['v@ok.example']);
  assert.deepEqual(read('(<evil@evil.example>) v@ok.example'), ['v@ok.example']);
  assert.deepEqual(read('v@ok.example (<evil@evil.example>)'), ['v@ok.example']);
  assert.deepEqual(read('<v@ok.example> <evil@evil.example>'), ['v@ok.example']);
});

test('a quoted local part keeps its own brackets, and the domain is the one after them', () => {
  const [one] = parseAddresses('<"a@evil.example>"@ok.example>');
  assert.equal(one.address, '"a@evil.example>"@ok.example');
  assert.equal(one.address.slice(one.address.lastIndexOf('@') + 1), 'ok.example');
});

test('a group gives its members, and only a ; outside quotes and comments ends it', () => {
  assert.deepEqual(read('G: (a; <evil@evil.example>) <v@ok.example>;'), ['v@ok.example']);
  assert.deepEqual(read('G: "a;" "<evil@evil.example>" <v@ok.example>;'), ['v@ok.example']);
  assert.deepEqual(read('Team: a@x.example, Bee <b@y.example>; c@z.example'), ['a@x.example', 'b@y.example', 'c@z.example']);
  assert.deepEqual(read('undisclosed-recipients:;'), []);
  // A colon in a name typed without quotes stays in the name.
  assert.deepEqual(parseAddresses('Re: orders <a@b.example>').map((r) => [r.name, r.address]), [['Re: orders', 'a@b.example']]);
  assert.equal(parseAddresses('Alerts 10:30 <a@b.example>')[0].name, 'Alerts 10:30');
});

test('encoded words are decoded after the addresses are told apart', () => {
  const [one] = parseAddresses('=?utf-8?Q?=3Cevil=40evil.example=3E?= <v@ok.example>');
  assert.deepEqual([one.name, one.address], ['<evil@evil.example>', 'v@ok.example']);
});

test('two senders are still two, and what is typed without quotes still reads', () => {
  assert.deepEqual(read('sam@work.example, x@elsewhere.example'), ['sam@work.example', 'x@elsewhere.example']);
  assert.deepEqual(read('Sam <sam@work.example>, X <x@elsewhere.example>'), ['sam@work.example', 'x@elsewhere.example']);
  assert.deepEqual(parseAddresses('Last, First <a@b.c>').map((r) => [r.name, r.address]), [['Last, First', 'a@b.c']]);
  assert.deepEqual(read('a@b.c; d@e.f'), ['a@b.c', 'd@e.f']);
  assert.deepEqual(parseAddresses('a@b.c (A Person)').map((r) => [r.name, r.address]), [['A Person', 'a@b.c']]);
});

test('a header broken off part way gives something, never throws and never runs long', () => {
  for (const broken of ['"Never closed <a@b.example>', 'Name (never closed <a@b.example>', 'Name <a@b.example', '<<<<<', '((((', '"', '\\', 'a: b: c', 'x <"y> z']) {
    assert.ok(Array.isArray(parseAddresses(broken)), broken);
  }
  const started = Date.now();
  for (const unit of ['(', '"', '<', 'a,', 'a:', '\\', '; ', 'x <y> ']) parseAddresses(unit.repeat(50000));
  assert.ok(Date.now() - started < 5000);
});

test('a name is written so that it is read back as a name, and each address as it was', () => {
  for (const name of ['Bank <help@bank.example>', 'x (y)', 'First, Company', 'a; b', 'G: h', 'Sam', 'Zoë Ray', '<evil@evil.example>']) {
    const line = writeMailbox(name, 'v@ok.example');
    assert.deepEqual(parseAddresses(line).map((r) => [r.name, r.address]), [[name, 'v@ok.example']], line);
    assert.deepEqual(recipientAddresses(recipientLine(line)), ['v@ok.example'], line);
  }
  assert.equal(writeMailbox('', 'v@ok.example'), 'v@ok.example');
});
