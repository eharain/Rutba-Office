// The one rule for words a person is asked to approve (mcp/unseen.js): what
// would not be seen is refused, and what Urdu, Persian, Arabic and emoji
// write with is kept. And the place every question is put (mcp/confirm.js)
// holds to it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { unseenIn, refuseUnseen } from '../apps/desktop/main/mcp/unseen.js';
import { createConfirmations } from '../apps/desktop/main/mcp/confirm.js';
import { createReachTools } from '../apps/desktop/main/mcp/reach-tools.js';

const at = (code) => String.fromCodePoint(code);
const tags = (word) => [...word].map((c) => at(0xe0000 + c.charCodeAt(0))).join('');
const flag = (word) => `${at(0x1f3f4)}${tags(word)}${at(0xe007f)}`;

test('every character that does not show is refused, one by itself', () => {
  const each = [0x200b, 0x2060, 0x2061, 0x2062, 0x2063, 0x2064, 0xfeff, 0x00ad, 0x034f, 0x180e, 0xe0100, 0xe01ef, 0xe0001, 0xe0041, 0xe007f, 0x3164, 0x115f, 0xfff9, 0x2028, 0x202e, 0x2066, 0x0000, 0x001b, 0x000d, 0x0085];
  for (const code of each) assert.equal(unseenIn(`see${at(code)}you`), `U+${code.toString(16).toUpperCase().padStart(4, '0')}`, code.toString(16));
});

test('tag characters are kept only in the flags of England, Scotland and Wales', () => {
  for (const word of ['gbeng', 'gbsct', 'gbwls']) assert.equal(unseenIn(`Play ${flag(word)} today`), null, word);
  for (const word of ['usca', 'gbzzz', 'gbengx']) assert.ok(unseenIn(flag(word)), word);
  assert.ok(unseenIn(`a${tags('hello')}`));
  assert.ok(unseenIn(`${at(0x1f3f4)}${tags('gbsct')}`), 'a flag with no end');
});

test('two or more joiners, direction marks or variation selectors together are refused', () => {
  const runs = [
    [0x200c, 0x200c], [0x200d, 0x200c], [0x200e, 0x200f], [0x200d, 0x200d], [0xfe0f, 0xfe0f], [0xfe00, 0xfe01], [0x061c, 0x200f],
    [0xfe0f, 0x200d], // the joiner after a picture's selector, with no pictures either side
  ];
  for (const run of runs) assert.ok(unseenIn(`a${run.map(at).join('')}b`), run.map((c) => c.toString(16)).join(' '));
  assert.ok(unseenIn(`${at(0x1f468)}${at(0xfe0f)}${at(0x200d)}${at(0xfe0f)}${at(0x200d)}${at(0x1f469)}`), 'repeated between pictures');
});

test('Urdu, Persian, Arabic and emoji are kept as written', () => {
  const kept = [
    'آپ کا خط مل گیا ہے، شکریہ۔ کل ملیں گے؟',
    `می${at(0x200c)}خواهم فردا بیایم`,
    `مرحبا Ben${at(0x200f)}!`,
    `${at(0x200e)}(1) pehla`,
    `क्${at(0x200d)}ष`,
    '👨‍👩‍👧‍👦 👩🏽‍💻 ❤️ ❤️‍🔥 🏳️‍🌈 🏳️‍⚧️ 👁️‍🗨️ ⛹️‍♂️ 1️⃣ 🇵🇰',
    `${flag('gbeng')}${flag('gbsct')}${flag('gbwls')}`,
    'Line one\r\nLine two\n\tindented',
  ];
  for (const words of kept) assert.equal(unseenIn(words), null, words);
});

test('lists and records are looked through, their names too', () => {
  assert.equal(unseenIn([null, undefined, 3, true, 'fine', { a: ['fine'] }]), null);
  assert.equal(unseenIn(['fine', { a: [`no${at(0x200b)}`] }]), 'U+200B');
  assert.equal(unseenIn({ [`Na${at(0x00ad)}me`]: 'Milk' }), 'U+00AD');
  assert.throws(() => refuseUnseen(`a${at(0x200b)}b`), (err) => err.refusal === true && /do not show.*U\+200B/s.test(err.message));
});

test('a question is put only with the words it was given, all of them seen', async () => {
  const confirm = createConfirmations({ waitMs: 10 });
  const run = { act: async () => 'done' };
  assert.throws(() => confirm.ask({ kind: 'mail', fields: {} }, run), /names the words/);
  assert.throws(() => confirm.ask({ kind: 'mail', fields: {}, given: [`a${at(0x200b)}`] }, run), /do not show/);
  assert.equal(confirm.pending().length, 0);
  await confirm.ask({ kind: 'mail', fields: { to: 'a@b.example' }, given: ['fine'] }, run);
  const [asked] = confirm.pending();
  assert.equal('given' in asked, false, 'the windows are sent the question, not the list');
  confirm.clear();
});

// A draft the tools make or change is read by the person before they send
// it: what an AI app gives for one is held to the same rule. The message a
// reply answers is another person's, and is quoted as it came.
function draftWorld() {
  const store = { accounts: [{ id: 'a1', email: 'me@home.example', name: 'Me', ai: 'prepare' }] };
  const settings = { get: (k, f) => (k === 'mail.accounts' ? store.accounts : f), set: () => {}, all: () => ({}) };
  const kept = [];
  const edits = [];
  const asked = [];
  const hidden = `Their${at(0x200b)} words`;
  const mail = {
    accounts: () => store.accounts,
    archives: () => [],
    readRecipients: ({ lines }) => ({ bad: [], lines }),
    saveDraft: async (args) => { kept.push(args); return { id: 'd1' }; },
    replyTo: async (args) => { asked.push(args); return { to: `Them${at(0x200b)} <them@there.example>`, cc: '', subject: `Re: Sale${at(0x202e)}`, text: `${args.text}\n\n> ${hidden}`, inReplyTo: '<m1@there.example>', references: [] }; },
    editDraft: async (args) => { edits.push(args); return { id: 'd2', folder: 'Drafts' }; },
  };
  const tools = createReachTools({ settings, mail, confirm: {}, files: { readable: (given) => given }, readers: {} });
  return { tools, kept, edits, asked, hidden };
}
const said = (r) => r.result.content.map((c) => c.text).join('\n');
const HIDDEN = [['a zero width space', at(0x200b)], ['a mark that turns words round', at(0x202e)], ['a tag character', tags('x')]];

test('a draft is not kept with characters that do not show, in any of what the AI app gives', async () => {
  const fine = { account: 'me@home.example', to: 'them@there.example', cc: 'cc@there.example', bcc: 'bcc@there.example', subject: 'Sale', text: 'Words', attachments: ['C:\\work\\list.txt'] };
  for (const [what, ch] of HIDDEN) {
    for (const field of ['to', 'cc', 'bcc', 'subject', 'text', 'attachments']) {
      const w = draftWorld();
      const args = { ...fine, [field]: field === 'attachments' ? [`C:\\work\\li${ch}st.txt`] : `${fine[field].slice(0, 2)}${ch}${fine[field].slice(2)}` };
      const r = await w.tools.call('create_draft', args);
      assert.equal(r.result.isError, true, `${field} with ${what}`);
      assert.match(said(r), /characters that do not show/, `${field} with ${what}`);
      assert.equal(w.kept.length, 0, `${field} with ${what}: nothing was kept`);
    }
  }
  const w = draftWorld();
  assert.equal((await w.tools.call('create_draft', { ...fine, subject: 'فروخت', text: `سلام${at(0x200c)}علیکم 👨‍👩‍👧` })).result.isError, undefined, 'Urdu and emoji are kept as written');
  assert.equal(w.kept.length, 1);
});

test('a reply is not kept with characters that do not show in the AI app\'s own words, and the message it answers is quoted as it came', async () => {
  const fine = { account: 'me@home.example', folder: 'INBOX', id: 'm1', text: 'My answer', cc: 'cc@there.example', bcc: 'bcc@there.example', attachments: ['C:\\work\\list.txt'] };
  for (const [what, ch] of HIDDEN) {
    for (const field of ['text', 'cc', 'bcc', 'attachments']) {
      const w = draftWorld();
      const args = { ...fine, [field]: field === 'attachments' ? [`C:\\work\\li${ch}st.txt`] : `${fine[field].slice(0, 2)}${ch}${fine[field].slice(2)}` };
      const r = await w.tools.call('create_reply', args);
      assert.equal(r.result.isError, true, `${field} with ${what}`);
      assert.match(said(r), /characters that do not show/, `${field} with ${what}`);
      assert.equal(w.kept.length, 0, `${field} with ${what}: nothing was kept`);
      assert.equal(w.asked.length, 0, `${field} with ${what}: the message was not read for it`);
    }
  }
  // The sender's name, the subject and the words quoted hold such characters: they are the other person's, and the reply is kept.
  const w = draftWorld();
  const r = await w.tools.call('create_reply', fine);
  assert.equal(r.result.isError, undefined, said(r));
  assert.equal(w.kept.length, 1);
  assert.ok(w.kept[0].draft.text.includes(w.hidden), 'the quoted words are as they came');
});

test('a draft is not changed to hold characters that do not show', async () => {
  for (const [what, ch] of HIDDEN) {
    for (const field of ['to', 'cc', 'bcc', 'subject', 'text']) {
      const w = draftWorld();
      const r = await w.tools.call('edit_draft', { account: 'me@home.example', folder: 'Drafts', id: 'd1', [field]: `them${ch}@there.example` });
      assert.equal(r.result.isError, true, `${field} with ${what}`);
      assert.match(said(r), /characters that do not show/, `${field} with ${what}`);
      assert.equal(w.edits.length, 0, `${field} with ${what}: nothing was changed`);
    }
  }
  const w = draftWorld();
  assert.equal((await w.tools.call('edit_draft', { account: 'me@home.example', folder: 'Drafts', id: 'd1', subject: 'Sale, again', text: 'New words' })).result.isError, undefined);
  assert.equal(w.edits.length, 1);
});
