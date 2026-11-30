// B61: drafts saved by 2.27 and earlier reach the server without being
// opened one by one. 2.27 kept every draft on this computer only, in a folder
// of Mail's own called Drafts, under an id with no domain; 2.28 sent a draft
// to the server only when it was saved again. Now, after a fetch of the whole
// account, each goes to the folder the server calls Drafts, in the
// background, with no window and nothing asked. Safe to run twice; a draft
// that fails is left as it was and tried again later; once none is left the
// account is marked done.
//
// Against the test IMAP server (packages/mailbox/test/imap-server.js), run in
// this process.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createMailService } from '../apps/desktop/main/mail.js';
import { MailStore } from '../packages/mailbox/src/store.js';
import { parseMessage } from '../packages/mailbox/src/mime.js';
import { imapServer } from '../packages/mailbox/test/imap-server.js';

function fakeStores(settings = new Map(), secrets = new Map()) {
  return {
    settings: {
      get: (k, fallback) => (settings.has(k) ? structuredClone(settings.get(k)) : fallback),
      set: (k, v) => settings.set(k, structuredClone(v)),
      delete: (k) => settings.delete(k),
      all: () => Object.fromEntries(settings),
    },
    secrets: {
      available: () => true,
      get: (k) => secrets.get(k) ?? null,
      set: (k, v) => secrets.set(k, v),
      delete: (k) => secrets.delete(k),
      keys: () => [...secrets.keys()],
    },
  };
}

const GMAIL = [['INBOX', null], ['[Gmail]/All Mail', '\\All'], ['[Gmail]/Sent Mail', '\\Sent'], ['[Gmail]/Drafts', '\\Drafts'], ['[Gmail]/Bin', '\\Trash'], ['[Gmail]/Spam', '\\Junk']];
const UUID_A = '11111111-2222-4333-8444-555555555555';
const UUID_B = '66666666-7777-4888-9999-000000000000';

/** A draft as 2.27 left it: in Mail's own Drafts folder, its Message-ID "draft-<uuid>" with no domain. */
function oldDraft(store, accountId, uuid, lines) {
  const m = parseMessage([...lines, ''].join('\r\n'));
  m.messageId = `draft-${uuid}`;
  m.unread = false;
  const id = store.put(accountId, 'Drafts', m, { force: true });
  store.upsertFolder(accountId, { path: 'Drafts', name: 'Drafts', role: 'drafts' });
  return id;
}

async function setUp({ folders = GMAIL, capabilities = { gmail: true } } = {}) {
  const server = await imapServer({ capabilities, folders });
  server.deliver('INBOX', ['From: Amina <amina@work.example>', 'To: sam@checks.example', 'Subject: Plan', 'Message-ID: <plan@work.example>', '', 'Shall we meet?', ''].join('\r\n'));
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-olddrafts-'));
  const stores = fakeStores();
  const heard = [];
  const make = () => createMailService({
    stores,
    holdBlob: () => ({ url: '' }),
    broadcast: (event, payload) => heard.push({ event, payload }),
    userData,
    smtp: { async send() { return { messageId: '<ignored@smtp>' }; } },
  });
  const service = make();
  const { id: accountId } = service.addAccount({ account: server.account(), password: 'check' });
  // The folders as the server lists them, before the older drafts are put back as 2.27 left them.
  await service.sync({ accountId, folder: 'INBOX' });
  const store = new MailStore(path.join(userData, 'mail'));
  const ids = {
    a: oldDraft(store, accountId, UUID_A, ['From: sam@checks.example', 'To: Amina <amina@work.example>', 'Bcc: hidden@work.example', 'Subject: From last month', '', 'Old words.']),
    b: oldDraft(store, accountId, UUID_B, [
      'From: sam@checks.example', 'To: amina@work.example', 'Subject: Re: Plan', 'In-Reply-To: <plan@work.example>', 'References: <plan@work.example>',
      'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="b1"', '',
      '--b1', 'Content-Type: text/plain; charset=utf-8', '', 'Yes, Friday.', '',
      '--b1', 'Content-Type: text/plain; name="times.txt"', 'Content-Disposition: attachment; filename="times.txt"', 'Content-Transfer-Encoding: base64', '',
      Buffer.from('10:00\n').toString('base64'), '', '--b1--',
    ]),
  };
  const rows = (folder, svc = service) => svc.messages({ accountId, folder, limit: 100 }).rows;
  const at = (folder) => server.messages(folder);
  const carry = async (svc = service) => {
    const r = await svc.carryOldDrafts({ accountId });
    await svc.flushChanges({ accountId });
    return r;
  };
  return { server, service, make, stores, accountId, ids, rows, at, carry, heard, close: () => server.close() };
}

test('older drafts go to the server\'s Drafts, whole, and leave Mail\'s own folder', async () => {
  const s = await setUp();
  try {
    assert.equal(s.rows('Drafts').length, 2, 'as 2.27 left them');
    const r = await s.carry();
    assert.deepEqual(r, { carried: 2, failed: 0, left: 0 });
    const there = s.at('[Gmail]/Drafts');
    assert.deepEqual(there.map((m) => m.messageId).sort(), [`<draft-${UUID_A}>`, `<draft-${UUID_B}>`].sort());
    for (const m of there) assert.ok(m.flags.includes('\\Draft'));
    const a = there.find((m) => m.messageId === `<draft-${UUID_A}>`).raw;
    assert.match(a, /^Bcc: hidden@work\.example/im);
    assert.match(a, /Old words\./);
    const b = there.find((m) => m.messageId === `<draft-${UUID_B}>`).raw;
    assert.match(b, /^In-Reply-To: <plan@work\.example>/im);
    assert.match(b, /^References: <plan@work\.example>/im);
    assert.match(b, /filename="?times\.txt"?/);
    // Here: in [Gmail]/Drafts, with the number the server gave each, and none left in Mail's own folder.
    assert.equal(s.rows('Drafts').length, 0);
    const here = s.rows('[Gmail]/Drafts');
    assert.equal(here.length, 2);
    for (const row of here) assert.ok(row.uid != null, 'given its UID');
    assert.ok(!s.server.folders().includes('Drafts'), 'no Drafts label made on Gmail');
    assert.deepEqual(s.heard.filter((h) => h.event === 'mail:syncProblem'), []);
  } finally {
    await s.close();
  }
});

test('run twice, nothing goes twice; a run that finds none left marks the account done', async () => {
  const s = await setUp();
  try {
    await s.carry();
    const appends = () => s.server.heard.filter((l) => / APPEND /.test(l)).length;
    const before = appends();
    assert.deepEqual(await s.carry(), { carried: 0, failed: 0, left: 0 });
    assert.equal(appends(), before);
    assert.deepEqual(s.stores.settings.get('mail.draftsCarried', {}), { [s.accountId]: true });
    assert.deepEqual(await s.carry(), { skipped: 'done' });
    // Opened again: still done.
    assert.deepEqual(await s.carry(s.make()), { skipped: 'done' });
    assert.equal(s.at('[Gmail]/Drafts').length, 2);
  } finally {
    await s.close();
  }
});

test('with the server away each waits on the line once, and goes when it is back', async () => {
  const s = await setUp();
  try {
    await s.server.stop();
    const first = await s.carry();
    assert.equal(first.carried, 2);
    // Asked again before the server is back: they are on the line already.
    const again = await s.carry();
    assert.equal(again.carried, 0);
    assert.equal(again.left, 2);
    assert.equal(s.stores.settings.get('mail.draftsCarried', {})[s.accountId], undefined, 'not done while they wait');
    await s.server.start();
    await s.service.flushChanges({ accountId: s.accountId });
    assert.equal(s.at('[Gmail]/Drafts').length, 2, 'one copy each');
    // There now: the next run finds none left, and the account is done.
    assert.deepEqual(await s.carry(), { carried: 0, failed: 0, left: 0 });
    assert.equal(s.stores.settings.get('mail.draftsCarried', {})[s.accountId], true);
  } finally {
    await s.close();
  }
});

test('a draft the server will not take is left here as it was, and tried again at the next start', async () => {
  const s = await setUp();
  try {
    s.server.refuse(/ APPEND /);
    await s.carry();
    assert.equal(s.at('[Gmail]/Drafts').length, 0);
    // Nothing typed is lost: both still here, words and all.
    const here = [...s.rows('Drafts'), ...s.rows('[Gmail]/Drafts')];
    assert.equal(here.length, 2);
    assert.ok(here.some((r) => /Old words\./.test(s.service.message({ accountId: s.accountId, folder: r.folder, id: r.id }).text)));
    // Not asked again in this run, so the person is not told again at every fetch.
    const told = s.heard.filter((h) => h.event === 'mail:syncProblem').length;
    assert.deepEqual(await s.carry(), { carried: 0, failed: 0, left: 2 });
    assert.equal(s.heard.filter((h) => h.event === 'mail:syncProblem').length, told);
    assert.equal(s.stores.settings.get('mail.draftsCarried', {})[s.accountId], undefined);
    // The next start, with the server taking drafts again.
    s.server.allow();
    const later = s.make();
    assert.deepEqual(await s.carry(later), { carried: 2, failed: 0, left: 0 });
    assert.equal(s.at('[Gmail]/Drafts').length, 2);
  } finally {
    await s.close();
  }
});

test('a draft open in Compose is left alone, and goes once it is closed', async () => {
  const s = await setUp();
  try {
    const heard = {};
    const win = { id: 1, once: (e, fn) => { heard[e] = fn; } };
    s.service.composing({ draft: { accountId: s.accountId, folder: 'Drafts', id: s.ids.a, draftId: UUID_A } }, win);
    assert.deepEqual(await s.carry(), { carried: 1, failed: 0, left: 1 });
    assert.equal(s.rows('Drafts').length, 1, 'the open one stays where Compose has it');
    heard.closed();
    assert.deepEqual(await s.carry(), { carried: 1, failed: 0, left: 0 });
    assert.equal(s.at('[Gmail]/Drafts').length, 2);
  } finally {
    await s.close();
  }
});

test('a fetch of the whole account takes them by itself; drafts from 2.28 on, and an imported mailbox, are not touched', async () => {
  const s = await setUp({ folders: null, capabilities: {} });
  try {
    // A draft 2.28 made, whose server would not take it: left to 2.28's own way.
    const { id: newer } = await s.service.saveDraft({ accountId: s.accountId, draft: { to: 'a@work.example', subject: 'New', text: 'New words.' } });
    s.server.refuse(/ APPEND /);
    await s.service.flushChanges({ accountId: s.accountId });
    s.server.allow();
    // 2.27's two, in Mail's own Drafts, which on this server is the server's Drafts too.
    const appendsBefore = s.server.heard.filter((l) => / APPEND /.test(l)).length;
    await s.service.sync({ accountId: s.accountId });
    const both = () => ['A', 'B'].every((k) => s.at('Drafts').some((m) => m.messageId === `<draft-${k === 'A' ? UUID_A : UUID_B}>`));
    for (let i = 0; i < 100 && !both(); i++) {
      await new Promise((r) => setTimeout(r, 40));
      await s.service.flushChanges({ accountId: s.accountId });
    }
    assert.ok(both(), s.at('Drafts').map((m) => m.messageId).join(' '));
    assert.equal(s.at('Drafts').length, 2, 'the draft 2.28 made is left to its own way');
    assert.equal(s.server.heard.filter((l) => / APPEND /.test(l)).length - appendsBefore, 2);
    assert.ok(s.service.message({ accountId: s.accountId, folder: 'Drafts', id: newer }), 'and still here');
    // An imported mailbox has no server: nothing to take anywhere.
    const { id: local } = s.service.addAccount({ account: { email: 'old@archive.example', name: 'Old mail', local: true }, password: '' });
    assert.deepEqual(await s.service.carryOldDrafts({ accountId: local }), { skipped: 'no-server-drafts' });
    void newer;
  } finally {
    await s.close();
  }
});
