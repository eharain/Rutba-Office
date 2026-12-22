// S28: a tool for assistants changes a draft that is in Drafts, whoever made
// it. Only the fields given change; the changed draft takes the old one's
// place on the server as Save draft does (B19), with no second copy; a reply
// draft keeps In-Reply-To and References; attachments already on it stay. A
// draft open in Compose is left alone, and a message that is not a draft is
// refused.
//
// Against the test IMAP server (packages/mailbox/test/imap-server.js), run in
// this process.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createMailService } from '../apps/desktop/main/mail.js';
import { createReachTools } from '../apps/desktop/main/mcp/reach-tools.js';
import { imapServer } from '../packages/mailbox/test/imap-server.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');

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

/** A reply started on a phone: a Bcc, the chain it answers, and a file attached. */
const phoneReply = [
  'From: Sam <sam@checks.example>', 'To: Amina Yusuf <amina@work.example>', 'Cc: kofi@work.example', 'Bcc: hidden@work.example',
  'Subject: Re: Plan for Friday', `Date: ${new Date(Date.UTC(2026, 9, 2, 8, 0)).toUTCString()}`, 'Message-ID: <phone-1@other.example>',
  'In-Reply-To: <plan@work.example>', 'References: <root@work.example> <plan@work.example>',
  'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="b1"', '',
  '--b1', 'Content-Type: text/plain; charset=utf-8', '', 'Typed on the phone.', '',
  '--b1', 'Content-Type: text/plain; name="agenda.txt"', 'Content-Disposition: attachment; filename="agenda.txt"', 'Content-Transfer-Encoding: base64', '',
  Buffer.from('1. Budget\n2. Dates\n').toString('base64'), '',
  '--b1--', '',
].join('\r\n');

async function setUp({ broadcast = () => {} } = {}) {
  const server = await imapServer({});
  server.deliver('INBOX', ['From: Amina Yusuf <amina@work.example>', 'To: Sam <sam@checks.example>', 'Subject: Plan for Friday', `Date: ${new Date(Date.UTC(2026, 9, 1, 9, 0)).toUTCString()}`, 'Message-ID: <plan@work.example>', '', 'Shall we meet?', ''].join('\r\n'));
  server.deliver('Drafts', phoneReply, { flags: ['\\Draft', '\\Seen'] });
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-editdraft-'));
  const service = createMailService({
    stores: fakeStores(),
    holdBlob: () => ({ url: '' }),
    broadcast,
    userData,
    smtp: { async send() { return { messageId: '<ignored@smtp>' }; } },
  });
  const { id: accountId } = service.addAccount({ account: server.account(), password: 'check' });
  await service.sync({ accountId });
  await service.sync({ accountId, folder: 'Drafts' });
  const rows = (folder) => service.messages({ accountId, folder, limit: 100 }).rows;
  const at = (folder) => server.messages(folder);
  const edit = async (id, patch, folder = 'Drafts') => {
    const out = await service.editDraft({ accountId, folder, id, patch });
    await service.flushChanges({ accountId });
    return out;
  };
  return { server, service, accountId, rows, at, edit, close: () => server.close() };
}

/** A window as Electron gives one to a service method: an id, and 'closed' once. */
function fakeWindow(id) {
  const heard = {};
  return { id, once: (event, fn) => { heard[event] = fn; }, close: () => heard.closed?.() };
}

test('only the subject changes: one copy at the server, with its recipients, Bcc, words, chain and attachment', async () => {
  const s = await setUp();
  try {
    const [old] = s.rows('Drafts');
    const saved = await s.edit(old.id, { subject: 'Re: Plan for Friday (moved)' });
    assert.equal(saved.folder, 'Drafts');
    const there = s.at('Drafts');
    assert.equal(there.length, 1, there.map((m) => m.messageId).join(','));
    const raw = there[0].raw;
    assert.match(raw, /^Subject: Re: Plan for Friday \(moved\)/im);
    assert.match(raw, /^To: Amina Yusuf <amina@work\.example>/im);
    assert.match(raw, /^Cc: kofi@work\.example/im);
    assert.match(raw, /^Bcc: hidden@work\.example/im);
    assert.match(raw, /^In-Reply-To: <plan@work\.example>/im);
    assert.match(raw, /^References: <root@work\.example> <plan@work\.example>/im);
    assert.match(raw, /Typed on the phone\./);
    assert.match(raw, /filename="?agenda\.txt"?/);
    assert.ok(there[0].flags.includes('\\Draft'));
    // Here too: one draft, and it is the new one.
    const here = s.rows('Drafts');
    assert.equal(here.length, 1);
    assert.equal(here[0].id, saved.id);
    const opened = s.service.message({ accountId: s.accountId, folder: 'Drafts', id: saved.id });
    assert.equal(opened.attachments.filter((a) => !a.inline).length, 1);
    await s.service.sync({ accountId: s.accountId, folder: 'Drafts' });
    assert.equal(s.rows('Drafts').length, 1, 'fetched again, still one');
  } finally {
    await s.close();
  }
});

test('new words and recipients replace the old; a draft Mail made keeps the id it is known by', async () => {
  const s = await setUp();
  try {
    const { id } = await s.service.saveDraft({ accountId: s.accountId, draft: { to: 'a@work.example', subject: 'Notes', text: 'Old words.', html: '<p>Old <b>words</b>.</p>' } });
    await s.service.flushChanges({ accountId: s.accountId });
    const known = s.service.message({ accountId: s.accountId, folder: 'Drafts', id }).messageId;
    const saved = await s.edit(id, { text: 'New words.', to: 'b@work.example', cc: '' });
    const opened = s.service.message({ accountId: s.accountId, folder: 'Drafts', id: saved.id });
    assert.equal(opened.messageId, known, 'the same draft');
    assert.match(opened.text, /New words\./);
    assert.doesNotMatch(opened.html || '', /Old/);
    assert.deepEqual(opened.to.map((a) => a.address), ['b@work.example']);
    assert.equal(opened.subject, 'Notes');
    const ours = s.at('Drafts').filter((m) => m.messageId === `<${known}>` || m.messageId === known);
    assert.equal(ours.length, 1);
  } finally {
    await s.close();
  }
});

test('a draft open in Compose is not changed, and can be once its window lets it go', async () => {
  const s = await setUp();
  try {
    const [old] = s.rows('Drafts');
    const win = fakeWindow(3);
    s.service.composing({ draft: { accountId: s.accountId, folder: 'Drafts', id: old.id } }, win);
    await assert.rejects(s.edit(old.id, { subject: 'Changed' }), (e) => e.code === 'open');
    assert.equal(s.at('Drafts').length, 1);
    assert.match(s.at('Drafts')[0].raw, /^Subject: Re: Plan for Friday\r?$/im, 'untouched');
    // Closed without saving: the window goes, and the draft is free.
    win.close();
    await s.edit(old.id, { subject: 'Changed' });
    assert.match(s.at('Drafts')[0].raw, /^Subject: Changed/im);
    // Another form open, then nothing open: told by the window itself.
    const [now] = s.rows('Drafts');
    const other = fakeWindow(4);
    s.service.composing({ draft: { accountId: s.accountId, folder: 'Drafts', id: now.id } }, other);
    s.service.composing({ draft: null }, other);
    await s.edit(now.id, { subject: 'Changed again' });
  } finally {
    await s.close();
  }
});

test('two forms still holding one draft made elsewhere: the second save replaces the first, never a second copy', async () => {
  const s = await setUp();
  try {
    const [old] = s.rows('Drafts');
    // The reading pane and a window of its own, both opened on the draft as it was.
    const replaces = { accountId: s.accountId, folder: 'Drafts', id: old.id };
    await s.service.saveDraft({ accountId: s.accountId, draft: { to: 'amina@work.example', subject: 'From the pane', text: 'One.' }, replaces });
    const last = await s.service.saveDraft({ accountId: s.accountId, draft: { to: 'amina@work.example', subject: 'From the window', text: 'Two.' }, replaces });
    assert.deepEqual(s.rows('Drafts').map((m) => [m.id, m.subject]), [[last.id, 'From the window']]);
    await s.service.flushChanges({ accountId: s.accountId });
    assert.equal(s.at('Drafts').length, 1, s.at('Drafts').map((m) => m.messageId).join(','));
  } finally {
    await s.close();
  }
});

test('a draft saved or deleted is told to the windows, so the list in another one follows', async () => {
  const heard = [];
  const s = await setUp({ broadcast: (name, data) => { if (name === 'mail:new') heard.push(data.folder); } });
  try {
    heard.length = 0;
    const { id, folder } = await s.service.saveDraft({ accountId: s.accountId, draft: { to: 'amina@work.example', subject: 'Notes', text: 'Words.' } });
    assert.deepEqual(heard, ['Drafts']);
    heard.length = 0;
    s.service.delete({ accountId: s.accountId, folder, ids: [id] });
    assert.deepEqual(heard, ['Drafts']);
    // Any other folder is left to the window that asked.
    heard.length = 0;
    const [inbox] = s.rows('INBOX');
    s.service.delete({ accountId: s.accountId, folder: 'INBOX', ids: [inbox.id] });
    assert.deepEqual(heard, []);
  } finally {
    await s.close();
  }
});

test('a message that is not a draft, or not there, is refused', async () => {
  const s = await setUp();
  try {
    const [inbox] = s.rows('INBOX');
    await assert.rejects(s.edit(inbox.id, { subject: 'x' }, 'INBOX'), (e) => e.code === 'not-draft');
    await assert.rejects(s.edit('nope', { subject: 'x' }), (e) => e.code === 'not-found');
    assert.equal(s.at('INBOX').length, 1);
  } finally {
    await s.close();
  }
});

test('edit_draft through the tools: checked as create_draft is, and plain about why it did nothing', async () => {
  const s = await setUp();
  try {
    const step = { value: 'prepare' };
    const settings = { get: (k, f) => f, set() {} };
    const mail = {
      accounts: () => s.service.accounts().map((a) => ({ ...a, ai: step.value })),
      archives: () => [],
      readRecipients: (a) => s.service.readRecipients(a),
      editDraft: async (a) => { const out = await s.service.editDraft(a); await s.service.flushChanges({ accountId: s.accountId }); return out; },
    };
    const reach = createReachTools({ settings, mail, confirm: { ask: async () => ({}) }, files: { readable: (p) => p } });
    const account = s.service.accounts()[0].email;
    const [old] = s.rows('Drafts');
    const call = async (args) => reach.call('edit_draft', { account, folder: 'Drafts', ...args });

    assert.match(textOf((await call({ id: old.id })).result), /Nothing to change was given/);
    assert.match(textOf((await call({ id: old.id, to: 'bob' })).result), /bob is not a whole address/);
    const [inbox] = s.rows('INBOX');
    assert.match(textOf((await reach.call('edit_draft', { account, folder: 'INBOX', id: inbox.id, subject: 'x' })).result), /not a draft in Drafts/);
    const win = fakeWindow(9);
    s.service.composing({ draft: { accountId: s.accountId, folder: 'Drafts', id: old.id } }, win);
    assert.match(textOf((await call({ id: old.id, subject: 'x' })).result), /open in Compose/);
    win.close();
    step.value = 'read';
    assert.match(textOf((await call({ id: old.id, subject: 'x' })).result), /Read and prepare/);
    step.value = 'prepare';
    assert.match(s.at('Drafts')[0].raw, /^Subject: Re: Plan for Friday\r?$/im, 'nothing changed by any of those');

    const r = await call({ id: old.id, to: 'Smith, Jo <jo@work.example>' });
    assert.equal(r.result.isError, undefined, textOf(r.result));
    assert.match(textOf(r.result), /Changed the to of the draft.*Nothing was sent/);
    assert.deepEqual(r.log, { kind: 'mail', name: account, step: 'prepare' });
    assert.equal(s.at('Drafts').length, 1);
    assert.match(s.at('Drafts')[0].raw, /^To: "Smith, Jo" <jo@work\.example>/im);
    assert.match(s.at('Drafts')[0].raw, /^In-Reply-To: <plan@work\.example>/im);
  } finally {
    await s.close();
  }
});

test('create_draft, create_reply and edit_draft each say which is which', () => {
  const reach = createReachTools({ settings: { get: (k, f) => f, set() {} }, mail: { accounts: () => [], archives: () => [] }, confirm: { ask: async () => ({}) }, files: { readable: (p) => p } });
  const d = Object.fromEntries(reach.list().map((t) => [t.name, t.description]));
  assert.match(d.create_draft, /new message/);
  assert.match(d.create_draft, /create_reply/);
  assert.match(d.create_draft, /edit_draft/);
  assert.match(d.create_reply, /reply/);
  assert.match(d.edit_draft, /already in .*Drafts/);
  assert.match(d.edit_draft, /create_draft/);
  assert.match(d.edit_draft, /create_reply/);
});
