// B62: on a Gmail account where 2.27 made an "Archive" label, Mail offers once
// to move the mail under it to All Mail. The offer says how many messages; it
// moves nothing without the person's yes and can be declined for good.
// Declined, the label is left alone; it is deleted only where the person
// agreed and nothing is left under it.
//
// Against the test IMAP server (packages/mailbox/test/imap-server.js), run in
// this process, with Gmail's folders; and the window's own rules, plain.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createMailService } from '../apps/desktop/main/mail.js';
import { imapServer } from '../packages/mailbox/test/imap-server.js';
import { addOffer, answerOf, labelName } from '../apps/desktop/renderer/apps/mail/label-offer.js';
import { syncProblemWords } from '../apps/desktop/renderer/apps/mail/parts.js';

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

const GMAIL = [['INBOX', null], ['[Gmail]/All Mail', '\\All'], ['[Gmail]/Sent Mail', '\\Sent'], ['[Gmail]/Drafts', '\\Drafts'], ['[Gmail]/Bin', '\\Trash'], ['[Gmail]/Spam', '\\Junk'], ['Archive', null]];
const CAPS = { gmail: true, specialUse: true, move: true, uidplus: true };

const mail = (n) => [`From: Amina <amina@work.example>`, 'To: sam@checks.example', `Subject: Old ${n}`, `Message-ID: <old-${n}@work.example>`, '', `Archived ${n}.`, ''].join('\r\n');

async function setUp({ folders = GMAIL, capabilities = CAPS, archived = 3 } = {}) {
  const server = await imapServer({ capabilities, folders });
  server.deliver('INBOX', mail('inbox'));
  for (let i = 1; i <= archived; i++) server.deliver('Archive', mail(i));
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-archivelabel-'));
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
  // The folders as the server lists them, and the label's mail as 2.27 left it here.
  await service.sync({ accountId, folder: 'INBOX' });
  await service.sync({ accountId, folder: 'Archive' });
  const at = (folder) => server.messages(folder);
  const answer = async (a, svc = service) => {
    const r = await svc.archiveLabelAnswer({ accountId, ...a });
    await svc.flushChanges({ accountId });
    return r;
  };
  return { server, service, make, stores, accountId, heard, at, answer, close: () => server.close() };
}

test('the offer names the label, where its mail goes and how many, and moves nothing', async () => {
  const s = await setUp();
  try {
    const offer = await s.service.archiveLabelOffer({ accountId: s.accountId });
    assert.deepEqual(offer, { accountId: s.accountId, address: s.server.account().email, label: 'Archive', allMail: '[Gmail]/All Mail', count: 3 });
    assert.equal(s.at('Archive').length, 3, 'nothing moved by the offer');
    assert.equal(s.at('[Gmail]/All Mail').length, 0);
    assert.ok(!s.server.heard.some((l) => / MOVE /.test(l)));
    // A fetch of the whole account tells the main window, once in a run.
    await s.service.sync({ accountId: s.accountId });
    const told = async () => {
      for (let i = 0; i < 100 && !s.heard.some((h) => h.event === 'mail:archiveLabelOffer'); i++) await new Promise((r) => setTimeout(r, 20));
      return s.heard.filter((h) => h.event === 'mail:archiveLabelOffer');
    };
    assert.equal((await told()).length, 1);
    assert.equal((await told())[0].payload.count, 3);
    await s.service.sync({ accountId: s.accountId });
    await new Promise((r) => setTimeout(r, 100));
    assert.equal((await told()).length, 1, 'not told again in this run');
  } finally {
    await s.close();
  }
});

test('yes, with the label deleted: the mail is in All Mail, the empty label is gone, and it is not offered again', async () => {
  const s = await setUp();
  try {
    await s.service.archiveLabelOffer({ accountId: s.accountId });
    const r = await s.answer({ answer: 'move', deleteLabel: true });
    assert.deepEqual(r, { answer: 'move', count: 3, deleteLabel: true });
    assert.deepEqual(s.at('[Gmail]/All Mail').map((m) => m.messageId).sort(), ['<old-1@work.example>', '<old-2@work.example>', '<old-3@work.example>']);
    assert.ok(!s.server.folders().includes('Archive'), 'the empty label deleted');
    assert.ok(!s.service.folders({ accountId: s.accountId }).some((f) => f.path === 'Archive'), 'and gone here');
    assert.deepEqual(s.heard.filter((h) => h.event === 'mail:syncProblem'), []);
    assert.equal(s.stores.settings.get('mail.archiveLabel', {})[s.accountId], 'moved');
    assert.equal(await s.service.archiveLabelOffer({ accountId: s.accountId }), null);
    assert.equal(await s.make().archiveLabelOffer({ accountId: s.accountId }), null, 'nor at the next start');
  } finally {
    await s.close();
  }
});

test('only what was counted moves; mail that came under the label since stays, and so does the label', async () => {
  const s = await setUp({ archived: 2 });
  try {
    assert.equal((await s.service.archiveLabelOffer({ accountId: s.accountId })).count, 2);
    s.server.deliver('Archive', mail('later'));
    await s.answer({ answer: 'move', deleteLabel: true });
    assert.equal(s.at('[Gmail]/All Mail').length, 2);
    assert.deepEqual(s.at('Archive').map((m) => m.messageId), ['<old-later@work.example>']);
    assert.ok(s.server.folders().includes('Archive'), 'not empty, so not deleted');
  } finally {
    await s.close();
  }
});

test('yes without deleting the label: its mail moves and the empty label stays', async () => {
  const s = await setUp();
  try {
    await s.service.archiveLabelOffer({ accountId: s.accountId });
    await s.answer({ answer: 'move', deleteLabel: false });
    assert.equal(s.at('[Gmail]/All Mail').length, 3);
    assert.equal(s.at('Archive').length, 0);
    assert.ok(s.server.folders().includes('Archive'));
    assert.equal(s.service.messages({ accountId: s.accountId, folder: 'Archive', limit: 100 }).rows.length, 0, 'what moved left the label here too');
  } finally {
    await s.close();
  }
});

test('never: the label and its mail are left alone, and it is never asked again; not now asks again at the next start', async () => {
  const s = await setUp();
  try {
    await s.service.archiveLabelOffer({ accountId: s.accountId });
    assert.deepEqual(await s.answer({ answer: 'later' }), { answer: 'later' });
    assert.equal(await s.service.archiveLabelOffer({ accountId: s.accountId }), null, 'not in this run');
    const next = s.make();
    assert.equal((await next.archiveLabelOffer({ accountId: s.accountId })).count, 3, 'asked again at the next start');
    assert.deepEqual(await s.answer({ answer: 'never' }, next), { answer: 'never' });
    assert.equal(s.at('Archive').length, 3);
    assert.equal(s.at('[Gmail]/All Mail').length, 0);
    assert.ok(!s.server.heard.some((l) => / MOVE /.test(l) || / DELETE /.test(l)));
    assert.equal(await s.make().archiveLabelOffer({ accountId: s.accountId }), null);
    assert.equal(s.stores.settings.get('mail.archiveLabel', {})[s.accountId], 'never');
  } finally {
    await s.close();
  }
});

test('a server that will not move them: said, and nothing lost', async () => {
  const s = await setUp();
  try {
    await s.service.archiveLabelOffer({ accountId: s.accountId });
    s.server.refuse(/ MOVE /);
    await s.answer({ answer: 'move', deleteLabel: true });
    assert.equal(s.at('Archive').length, 3);
    assert.ok(s.server.folders().includes('Archive'));
    const problem = s.heard.find((h) => h.event === 'mail:syncProblem');
    assert.equal(problem?.payload.kind, 'emptyLabel');
    assert.equal(s.service.messages({ accountId: s.accountId, folder: 'Archive', limit: 100 }).rows.length, 3, 'still here');
    const words = syncProblemWords(problem.payload);
    assert.match(words, /Archive/);
    assert.match(words, /All Mail/);
    // Not kept as moved: the offer comes again at the next start (R11).
    assert.equal(s.stores.settings.get('mail.archiveLabel', {})[s.accountId], undefined);
    assert.equal((await s.make().archiveLabelOffer({ accountId: s.accountId })).count, 3);
  } finally {
    await s.close();
  }
});

test('a label renumbered at the server since it was counted: nothing moves, and the person is asked again, not told it moved (R11)', async () => {
  const s = await setUp();
  try {
    assert.equal((await s.service.archiveLabelOffer({ accountId: s.accountId })).count, 3);
    s.server.renumber('Archive');
    const r = await s.service.archiveLabelAnswer({ accountId: s.accountId, answer: 'move', deleteLabel: true });
    assert.deepEqual(r, { answer: 'move', count: 3, deleteLabel: true });
    // While the move waits on the line, it is not offered.
    assert.equal(await s.service.archiveLabelOffer({ accountId: s.accountId }), null);
    await s.service.flushChanges({ accountId: s.accountId });
    assert.equal(s.at('Archive').length, 3, 'nothing moved');
    assert.equal(s.at('[Gmail]/All Mail').length, 0);
    assert.ok(s.server.folders().includes('Archive'), 'and the label stays');
    assert.ok(!s.server.heard.some((l) => / MOVE /.test(l)));
    assert.equal(s.heard.find((h) => h.event === 'mail:syncProblem')?.payload.kind, 'emptyLabel');
    assert.equal(s.stores.settings.get('mail.archiveLabel', {})[s.accountId], undefined, 'not kept as moved');
    const next = s.make();
    assert.equal((await next.archiveLabelOffer({ accountId: s.accountId })).count, 3, 'offered again at the next start');
    // Counted again, under the label's new numbers, the yes goes through, and only then is it kept as moved.
    await s.answer({ answer: 'move', deleteLabel: true }, next);
    assert.equal(s.at('[Gmail]/All Mail').length, 3);
    assert.equal(s.stores.settings.get('mail.archiveLabel', {})[s.accountId], 'moved');
    assert.equal(await s.make().archiveLabelOffer({ accountId: s.accountId }), null);
  } finally {
    await s.close();
  }
});

test('nothing is offered off Gmail, for an empty label, or with no offer counted', async () => {
  const plain = await setUp({ capabilities: { specialUse: true, move: true, uidplus: true } });
  try {
    assert.equal(await plain.service.archiveLabelOffer({ accountId: plain.accountId }), null, 'an Archive folder is a folder there');
    assert.throws(() => plain.service.archiveLabelAnswer({ accountId: plain.accountId, answer: 'move' }), /counted/);
  } finally {
    await plain.close();
  }
  const empty = await setUp({ archived: 0 });
  try {
    assert.equal(await empty.service.archiveLabelOffer({ accountId: empty.accountId }), null);
  } finally {
    await empty.close();
  }
});

test('the window holds one offer an account, none answered, none with nothing to move', () => {
  const offer = { accountId: 'a1', address: 'sam@checks.example', label: 'Archive', allMail: '[Gmail]/All Mail', count: 3 };
  let q = addOffer([], offer);
  assert.equal(q.length, 1);
  assert.equal(addOffer(q, { ...offer, count: 4 }), q, 'one an account');
  assert.equal(addOffer([], offer, new Set(['a1'])).length, 0, 'answered in this window');
  assert.equal(addOffer([], { ...offer, count: 0 }).length, 0);
  assert.equal(addOffer([], null).length, 0);
  q = addOffer(q, { ...offer, accountId: 'a2' });
  assert.deepEqual(q.map((o) => o.accountId), ['a1', 'a2']);
  assert.deepEqual(answerOf(offer, 'move', true), { accountId: 'a1', answer: 'move', deleteLabel: true });
  assert.deepEqual(answerOf(offer, 'never', true), { accountId: 'a1', answer: 'never', deleteLabel: false }, 'the label is deleted only on a move');
  assert.deepEqual(answerOf(offer, undefined), { accountId: 'a1', answer: 'later', deleteLabel: false }, 'closed is not now');
  assert.equal(labelName('[Gmail]/All Mail'), 'All Mail');
  assert.equal(labelName('Archive'), 'Archive');
});
