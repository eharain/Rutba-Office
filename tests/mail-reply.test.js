// S23: the tools for assistants make a reply as a draft. It carries
// In-Reply-To and References from the message replied to, gets "Re:" once,
// quotes the message exactly as Compose's Reply does (one routine, in
// @rutba/mailbox/reply), goes to the sender or, asked, to everyone as Reply
// all does, puts the caller's words above the quote, and is never sent.
import test from 'node:test';
import assert from 'node:assert/strict';
import { replySubject, quoteMessage, replyRecipients, replyChain, replyDraft, plainOf, longDate } from '@rutba/mailbox/reply';
import { badRecipients, recipientLine } from '@rutba/mailbox/recipients';
import { stripTags } from '../apps/desktop/renderer/apps/mail/parts.js';
import { createReachTools } from '../apps/desktop/main/mcp/reach-tools.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');

const original = {
  id: 'm7',
  messageId: 'abc@mail.example',
  inReplyTo: 'first@mail.example',
  references: ['root@mail.example', 'first@mail.example'],
  subject: 'Quarterly figures',
  date: '2026-11-20T09:30:00.000Z',
  from: [{ name: 'Ana Lee', address: 'ana@work.example' }],
  to: [{ address: 'me@home.example' }, { name: 'Bo', address: 'bo@work.example' }],
  cc: [{ address: 'cy@work.example' }, { address: 'ME@home.example' }],
  text: 'Here they are.\nSee row 3.',
};

test('"Re:" is added once, whatever its case', () => {
  assert.equal(replySubject('Hello'), 'Re: Hello');
  assert.equal(replySubject('Re: Hello'), 'Re: Hello');
  assert.equal(replySubject('RE: Hello'), 'RE: Hello');
  assert.equal(replySubject(''), 'Re: ');
});

test('the chain: In-Reply-To is the message, References carries what it carried and then the message', () => {
  assert.deepEqual(replyChain(original), { inReplyTo: 'abc@mail.example', references: ['root@mail.example', 'first@mail.example', 'abc@mail.example'] });
  // No References: its In-Reply-To stands in for them.
  assert.deepEqual(replyChain({ messageId: '<b@x>', inReplyTo: '<a@x>' }), { inReplyTo: 'b@x', references: ['a@x', 'b@x'] });
  // The first message of a conversation.
  assert.deepEqual(replyChain({ messageId: 'a@x' }), { inReplyTo: 'a@x', references: ['a@x'] });
  assert.deepEqual(replyChain({}), { inReplyTo: null, references: [] });
});

test('reply goes to the sender, or its Reply-To; Reply all copies everyone else but me', () => {
  assert.deepEqual(replyRecipients(original), { to: ['ana@work.example'], cc: [] });
  assert.deepEqual(replyRecipients(original, { all: true, me: 'me@home.example' }), { to: ['ana@work.example'], cc: ['bo@work.example', 'cy@work.example'] });
  assert.deepEqual(replyRecipients({ ...original, replyTo: [{ address: 'list@work.example' }] }).to, ['list@work.example']);
});

test('the quote names the date and the sender, then each line after "> "', () => {
  const when = () => 'a day';
  assert.equal(quoteMessage(original, { when }), '\n\nOn a day, Ana Lee wrote:\n> Here they are.\n> See row 3.');
  // A message with only HTML is quoted by its words.
  assert.equal(quoteMessage({ from: [{ address: 'x@y.example' }], html: '<p>One</p><p>Two &amp; three</p>' }, { when }), '\n\nOn a day, x@y.example wrote:\n> One\n> Two & three');
  assert.equal(longDate('not a date'), '');
});

test('Compose\'s plain text of a message and the tools\' are one routine', () => {
  assert.equal(stripTags, plainOf);
});

test('the draft: the caller\'s words above the quote, Re: once, the chain kept', () => {
  const d = replyDraft(original, { all: true, me: 'me@home.example', text: 'Thanks, Ana.', quote: { when: () => 'then' } });
  assert.equal(d.to, 'ana@work.example');
  assert.equal(d.cc, 'bo@work.example, cy@work.example');
  assert.equal(d.subject, 'Re: Quarterly figures');
  assert.equal(d.text, 'Thanks, Ana.\n\nOn then, Ana Lee wrote:\n> Here they are.\n> See row 3.');
  assert.equal(d.inReplyTo, 'abc@mail.example');
  assert.deepEqual(d.references, ['root@mail.example', 'first@mail.example', 'abc@mail.example']);
});

/** The tools for assistants, with a mail that holds one message and notes what it keeps. */
function tools({ ai = 'prepare' } = {}) {
  const drafts = [];
  const sent = [];
  const settings = { get: (k, f) => (k === 'mail.accounts' ? [{ id: 'a1', email: 'me@home.example', name: 'Me', ai }] : f), set() {} };
  const mail = {
    accounts: () => settings.get('mail.accounts', []),
    archives: () => [],
    message: async ({ accountId, folder, id }) => (accountId === 'a1' && folder === 'Inbox' && id === 'm7' ? original : null),
    // As Mail's service makes a reply (service.replyTo) and reads recipients (service.readRecipients).
    replyTo: async ({ accountId, folder, id, all, me, text }) => { const m = await mail.message({ accountId, folder, id }); return m ? replyDraft(m, { all, me, text }) : null; },
    readRecipients: ({ lines }) => ({ bad: badRecipients(...lines), lines: lines.map((l) => recipientLine(l)) }),
    saveDraft: async (args) => { drafts.push(args); return { id: 'd1', folder: 'Drafts' }; },
    send: async (args) => { sent.push(args); },
  };
  const reach = createReachTools({ settings, mail, confirm: { ask: async () => ({}) }, files: { readable: (p) => p } });
  return { reach, drafts, sent };
}

test('create_reply keeps a reply as a draft, in its chain, quoted as Compose quotes it, and sends nothing', async () => {
  const { reach, drafts, sent } = tools();
  const r = await reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'm7', text: 'Thanks, Ana.' });
  assert.equal(r.result.isError, undefined, textOf(r.result));
  assert.match(textOf(r.result), /Kept a reply to ana@work\.example, as a draft .*Re: Quarterly figures.*Nothing was sent/);
  assert.equal(drafts.length, 1);
  assert.equal(sent.length, 0);
  const { accountId, draft } = drafts[0];
  assert.equal(accountId, 'a1');
  assert.equal(draft.to, 'ana@work.example');
  assert.equal(draft.cc, undefined);
  assert.equal(draft.subject, 'Re: Quarterly figures');
  assert.equal(draft.inReplyTo, 'abc@mail.example');
  assert.deepEqual(draft.references, ['root@mail.example', 'first@mail.example', 'abc@mail.example']);
  assert.equal(draft.text, `Thanks, Ana.${quoteMessage(original)}`);
  assert.deepEqual(r.log, { kind: 'mail', name: 'me@home.example', step: 'prepare' });
});

test('create_reply with all copies everyone but the account itself, and adds the cc asked for', async () => {
  const { reach, drafts } = tools();
  await reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'm7', all: true, cc: 'Dee, Ops <dee@work.example>' });
  assert.equal(drafts[0].draft.cc, 'bo@work.example, cy@work.example, "Dee, Ops" <dee@work.example>');
});

test('create_reply is under the same checks as create_draft', async () => {
  const readOnly = tools({ ai: 'read' });
  assert.match(textOf((await readOnly.reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'm7' })).result), /Read and prepare/);
  assert.equal(readOnly.drafts.length, 0);
  const off = tools({ ai: 'off' });
  assert.equal((await off.reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'm7' })).result.isError, true);
  const { reach, drafts } = tools();
  assert.match(textOf((await reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'nope' })).result), /no message called nope/);
  assert.match(textOf((await reach.call('create_reply', { account: 'me@home.example', folder: 'Inbox', id: 'm7', cc: 'bob' })).result), /bob is not a whole address/);
  assert.equal(drafts.length, 0);
});

test('create_reply is listed for assistants, told apart from create_draft', async () => {
  const { reach } = tools();
  const list = reach.list();
  const reply = list.find((t) => t.name === 'create_reply');
  assert.ok(reply);
  assert.match(reply.description, /never sent/);
  assert.match(list.find((t) => t.name === 'create_draft').description, /create_reply/);
});
