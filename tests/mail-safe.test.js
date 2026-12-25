// What "safe" means in Mail: a message marked safe, a safe sender, and the
// guard that keeps a forged From address from opening with Safety off.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

// deliverTest, the stand-in for an IMAP fetch, runs only in a check run.
process.env.RUTBA_OFFICE_VERIFY_APPS = '1';
const { createMailService } = await import('../apps/desktop/main/mail.js');
import { parseMessage } from '@rutba/mailbox/mime';
import { MAX_SAFE_MESSAGES, safeKey, isMarkedSafe, markSafeMessage, forgetSafeMessage, senderVouched, safeEntryFor, safetyFor } from '../apps/desktop/main/mail-safe.js';

const message = (address, results = [], { id = '<one@work.example>' } = {}) => ({
  messageId: id,
  from: [{ address, name: '' }],
  subject: 'Figures',
  date: '2026-12-01T09:00:00.000Z',
  headers: results.map((value) => ({ key: 'authentication-results', name: 'Authentication-Results', value })),
});
/** What the account's server is known to call itself. */
const LEARNT = ['mx.example.com'];
const PASSED = 'mx.example.com; spf=pass smtp.mailfrom=sam@work.example; dkim=pass header.d=work.example; dmarc=pass header.from=work.example';

test('a message marked safe is remembered by account, Message-ID and sender, and forgotten again', () => {
  const one = message('sam@work.example');
  const marks = markSafeMessage({}, 'a1', one);
  assert.equal(isMarkedSafe(marks, 'a1', one), true);
  assert.equal(isMarkedSafe(marks, 'a2', one), false, 'another account keeps its own');
  assert.equal(isMarkedSafe(marks, 'a1', message('sam@work.example', [], { id: '<two@work.example>' })), false);
  assert.equal(isMarkedSafe(marks, 'a1', message('forger@elsewhere.example')), false, 'the same Message-ID from someone else is not the one marked');
  // Kept as settings keep it: written and read back.
  assert.equal(isMarkedSafe(JSON.parse(JSON.stringify(marks)), 'a1', one), true);
  assert.deepEqual(forgetSafeMessage(marks, 'a1', one), {});
  assert.equal(forgetSafeMessage(marks, 'a1', message('sam@work.example', [], { id: '<two@work.example>' })), marks);
});

test('a message with no Message-ID is known by its sender, date and subject', () => {
  const bare = { ...message('sam@work.example'), messageId: null };
  assert.equal(safeKey('a1', bare), safeKey('a1', { ...bare }));
  assert.notEqual(safeKey('a1', bare), safeKey('a1', { ...bare, subject: 'Others' }));
});

test('the messages remembered are bounded, the longest kept going first', () => {
  let marks = {};
  const nth = (i) => message('sam@work.example', [], { id: `<${i}@work.example>` });
  for (let i = 0; i < MAX_SAFE_MESSAGES; i++) marks[safeKey('a1', nth(i))] = 'sam@work.example';
  marks = markSafeMessage(marks, 'a1', nth(0));
  marks = markSafeMessage(marks, 'a1', nth(MAX_SAFE_MESSAGES));
  assert.equal(Object.keys(marks).length, MAX_SAFE_MESSAGES);
  assert.equal(isMarkedSafe(marks, 'a1', nth(0)), true, 'marked again, so kept');
  assert.equal(isMarkedSafe(marks, 'a1', nth(1)), false);
  assert.equal(isMarkedSafe(marks, 'a1', nth(MAX_SAFE_MESSAGES)), true);
});

test('the server\'s checks vouch for a sender only when they passed for the From\'s own domain', () => {
  const vouched = (results, address = 'sam@work.example', names = LEARNT) => senderVouched(message(address, results), names);
  assert.deepEqual(vouched([PASSED]), { ok: true, why: null });
  assert.deepEqual(vouched(['mx.example.com; dkim=pass header.i=@work.example header.s=a']), { ok: true, why: null });
  assert.deepEqual(vouched(['mx.example.com; spf=pass (example.com: sender allowed) smtp.mailfrom=bounce@mail.work.example']), { ok: true, why: null });
  assert.deepEqual(vouched(['mx.example.com; dkim=pass header.d=work.example'], 'sam@news.work.example'), { ok: true, why: null });
  assert.deepEqual(vouched(['mx.example.com; dmarc=pass header.from=work.example']), { ok: true, why: null });
  // A pass that names no domain does not say which From was checked.
  assert.deepEqual(vouched(['mx.example.com; dmarc=pass']), { ok: false, why: 'other' });
  // No report at all.
  assert.deepEqual(vouched([]), { ok: false, why: 'none' });
  // A check that did not pass.
  assert.deepEqual(vouched(['mx.example.com; spf=fail smtp.mailfrom=sam@work.example; dkim=none']), { ok: false, why: 'failed' });
  assert.deepEqual(vouched(['mx.example.com; spf=none; dkim=none']), { ok: false, why: 'failed' });
  // Which name the account's server signs with is not known yet: a pass may be the sender's own words, a failure still counts.
  assert.deepEqual(vouched([PASSED], undefined, []), { ok: false, why: 'learning' }, 'a check is there, and no name to know the server by yet (B227)');
  assert.deepEqual(vouched([], undefined, []), { ok: false, why: 'none' }, 'no check at all is not learning');
  assert.deepEqual(vouched(['mx.example.com; spf=fail smtp.mailfrom=sam@work.example; dkim=none'], undefined, []), { ok: false, why: 'failed' });
});

test('a forged From address is not vouched for', () => {
  const forged = (results) => senderVouched(message('sam@work.example', results), LEARNT).ok;
  // Another domain's own checks pass, under a From it has no right to.
  assert.equal(forged(['mx.example.com; spf=pass smtp.mailfrom=x@elsewhere.example; dkim=pass header.d=elsewhere.example; dmarc=none']), false);
  // Words in a comment or a quoted address are not a result.
  assert.equal(forged(['mx.example.com; spf=pass (dkim=pass header.d=work.example) smtp.mailfrom="x; dkim=pass header.d=work.example"@elsewhere.example']), false);
  // A header the sender wrote lies under the delivering server's: it adds nothing.
  assert.equal(forged(['mx.example.com; spf=pass smtp.mailfrom=x@elsewhere.example', PASSED]), false);
  // Nor does it undo a failure above it.
  assert.equal(forged(['mx.example.com; spf=fail smtp.mailfrom=sam@work.example', PASSED]), false);
  // A domain that only ends alike.
  assert.equal(forged(['mx.example.com; dkim=pass header.d=notwork.example']), false);
  assert.equal(forged(['mx.example.com; dkim=pass header.d=example']), false);
  // Two senders in one From.
  assert.equal(senderVouched({ ...message('sam@work.example', [PASSED]), from: [{ address: 'sam@work.example' }, { address: 'x@elsewhere.example' }] }, LEARNT).ok, false);
});

test('how a message opens: its own mark, then a safe sender that the server vouches for', () => {
  const safe = ['sam@work.example', '@partner.example'];
  const names = LEARNT;
  assert.deepEqual(safetyFor(message('sam@work.example', [PASSED]), { names }), { off: false, why: null, held: null, sender: 'sam@work.example', entry: null });
  assert.deepEqual(safetyFor(message('sam@work.example', [PASSED]), { safe, names }), { off: true, why: 'sender', held: null, sender: 'sam@work.example', entry: 'sam@work.example' });
  assert.equal(safetyFor(message('sam@work.example', [PASSED]), { safe }).held, 'learning', 'the name of the server is not learnt yet');
  assert.deepEqual(safetyFor(message('sam@work.example'), { safe, names }), { off: false, why: null, held: 'none', sender: 'sam@work.example', entry: 'sam@work.example' });
  assert.equal(safetyFor(message('sam@work.example', ['mx.example.com; spf=softfail']), { safe, names }).held, 'failed');
  assert.equal(safetyFor(message('sam@work.example', ['mx.example.com; spf=pass smtp.mailfrom=x@elsewhere.example']), { safe, names }).held, 'other');
  // Marked: off whatever the server said.
  assert.equal(safetyFor(message('sam@work.example'), { marked: true }).off, true);
  // Blocked outweighs a safe entry for the domain.
  const blocked = safetyFor(message('lee@partner.example', ['mx.example.com; dmarc=pass header.from=partner.example']), { safe, names, blocked: ['lee@partner.example'] });
  assert.deepEqual([blocked.off, blocked.entry], [false, null]);
  assert.equal(safeEntryFor(safe, 'lee@partner.example'), '@partner.example');
  assert.equal(safeEntryFor([...safe, 'lee@partner.example'], 'lee@partner.example'), 'lee@partner.example');
});

test('an address written inside the From name is not the sender the server is asked about', () => {
  const raw = [
    'Authentication-Results: mx.example.com; dmarc=pass header.from=other.example',
    'From: "Bank <help@bank.example>" <x@other.example>', 'To: You <you@example.com>', 'Subject: Figures', '', 'Hello.',
  ].join('\r\n');
  const read = parseMessage(Buffer.from(raw));
  const opened = safetyFor(read, { safe: ['help@bank.example'], names: LEARNT });
  assert.deepEqual([opened.off, opened.sender, opened.entry], [false, 'x@other.example', null]);
});

/* ── through the service ─────────────────────────────────────────────────── */

/** A mail service over settings and a folder of its own; `restart` starts another over the same two. */
function setUp() {
  const settings = new Map();
  const stores = {
    // Kept as the settings file keeps them: written out and read back.
    settings: { get: (k, f) => (settings.has(k) ? JSON.parse(settings.get(k)) : f), set: (k, v) => settings.set(k, JSON.stringify(v)), delete: (k) => settings.delete(k), all: () => ({}) },
    secrets: { available: () => true, get: () => null, set: () => {}, delete: () => {}, keys: () => [] },
  };
  const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-safe-'));
  const restart = () => createMailService({ stores, holdBlob: () => ({ url: '' }), broadcast: () => {}, userData, smtp: { send: async () => ({ messageId: 'x' }) } });
  const mail = restart();
  const accountId = mail.addAccount({ account: { email: 'me@example.com', name: 'Me', imap: { host: 'h', port: 993 }, smtp: { host: 'h', port: 465 } }, password: 'secret' }).id;
  let n = 0;
  /** A message arriving: its row, wherever it was filed. */
  const arrive = async (from, subject, { results = null, spam = false, server = 'mx.example.com' } = {}) => {
    n++;
    const raw = [...(results ? [`Authentication-Results: ${results}`] : []), ...(spam ? ['X-Spam-Flag: YES'] : []), `From: <${from}>`, 'To: <me@example.com>', `Subject: ${subject}`, `Date: ${new Date(Date.UTC(2026, 11, 1) + n * 60000).toUTCString()}`, `Message-ID: <s${n}@test>`, 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', 'Hello.', ''].join('\r\n');
    await mail.deliverTest({ accountId, raw, server });
    for (const folder of ['Inbox', 'Junk']) {
      const row = mail.messages({ accountId, folder, limit: 200 }).rows.find((r) => r.subject === subject);
      if (row) return { accountId, folder, id: row.id };
    }
    throw new Error(`${subject} did not arrive`);
  };
  const opens = (where, service = mail) => service.insight(where).safety;
  return { mail, accountId, arrive, opens, restart };
}
const vouching = (address) => `mx.example.com; spf=pass smtp.mailfrom=${address}; dkim=pass header.d=${address.split('@')[1]}; dmarc=pass header.from=${address.split('@')[1]}`;
const SAM = 'sam@work.example';
const ids = (where) => ({ accountId: where.accountId, folder: where.folder, ids: [where.id] });

test('Turn Safety off keeps the message safe and its sender safe, through a restart', async () => {
  const { mail, arrive, opens, restart } = setUp();
  const one = await arrive(SAM, 'One', { results: vouching(SAM) });
  assert.deepEqual([opens(one).off, opens(one).why], [false, null]);
  const said = await mail.markSafe(ids(one));
  assert.deepEqual([said.added, said.held], [[SAM], null]);
  assert.deepEqual(mail.junk().safe, [SAM], 'the Safe Senders list every account shares, until an account has options of its own');
  const two = await arrive(SAM, 'Two', { results: vouching(SAM) });
  assert.deepEqual([opens(two).off, opens(two).why], [true, 'sender']);
  const later = restart();
  assert.deepEqual([opens(one, later).off, opens(one, later).why, opens(two, later).off], [true, 'message', true]);
});

test('a forged message from a safe sender keeps Safety on and says why; it can still be marked safe on its own', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  mail.listSender({ accountId, address: SAM, list: 'safe' });
  const forged = await arrive(SAM, 'Forged', { results: 'mx.example.com; spf=pass smtp.mailfrom=x@elsewhere.example; dkim=pass header.d=elsewhere.example' });
  const failed = await arrive(SAM, 'Failed', { results: 'mx.example.com; spf=fail smtp.mailfrom=sam@work.example; dkim=none' });
  const silent = await arrive(SAM, 'No report');
  assert.deepEqual([forged, failed, silent].map((w) => [opens(w).off, opens(w).held]), [[false, 'other'], [false, 'failed'], [false, 'none']]);
  await mail.markSafe(ids(silent));
  assert.deepEqual([opens(silent).off, opens(silent).why, opens(forged).off], [true, 'message', false]);
});

test('a sender the server does not vouch for is not added to Safe Senders', async () => {
  const { mail, arrive, opens } = setUp();
  const one = await arrive('stranger@elsewhere.example', 'Who is this');
  const said = await mail.markSafe(ids(one));
  assert.deepEqual([said.added, said.held, mail.junk().safe], [[], 'none', []]);
  assert.equal(opens(one).off, true);
  const two = await arrive('stranger@elsewhere.example', 'And again');
  assert.equal(opens(two).off, false);
});

test('one\'s own address is never added to Safe Senders', async () => {
  const { mail, arrive } = setUp();
  const own = await arrive('me@example.com', 'To myself', { results: vouching('me@example.com') });
  const said = await mail.markSafe(ids(own));
  assert.deepEqual([said.added, said.held, mail.junk().safe], [[], null, []]);
});

test('Not junk keeps the message and its sender safe, and later messages stay out of Junk', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  mail.setJunk({ accountId, patch: { level: 'safeOnly' } });
  const one = await arrive(SAM, 'Caught', { results: vouching(SAM), spam: true });
  assert.equal(one.folder, 'Junk');
  await mail.notJunk(ids(one));
  assert.deepEqual(mail.junk({ accountId }).safe, [SAM], 'the account\'s own list, which it has');
  const two = await arrive(SAM, 'Next one', { results: vouching(SAM), spam: true });
  assert.equal(two.folder, 'Inbox');
  assert.deepEqual([opens(two).off, opens(two).why], [true, 'sender']);
  const back = mail.messages({ accountId, folder: 'Inbox', limit: 20 }).rows.find((r) => r.subject === 'Caught');
  assert.deepEqual(opens({ accountId, folder: 'Inbox', id: back.id }).why, 'message');
});

test('Not junk takes a sender off the Blocked list; Turn Safety off does not', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  mail.listSender({ accountId, address: SAM, list: 'blocked' });
  const one = await arrive(SAM, 'Blocked', { results: vouching(SAM) });
  assert.equal(one.folder, 'Junk');
  const said = await mail.markSafe(ids(one));
  assert.deepEqual([said.added, mail.junk({ accountId }).blocked, opens(one).off], [[], [SAM], true]);
  await mail.notJunk(ids(one));
  assert.deepEqual([mail.junk({ accountId }).blocked, mail.junk({ accountId }).safe], [[], [SAM]]);
});

test('Never block this group moves its mail back without calling anyone safe', async () => {
  const { mail, accountId, arrive } = setUp();
  mail.listSender({ accountId, address: SAM, list: 'blocked' });
  const one = await arrive(SAM, 'A post', { results: vouching(SAM) });
  await mail.notJunk({ ...ids(one), mark: false, sender: false });
  assert.deepEqual([mail.junk({ accountId }).blocked, mail.junk({ accountId }).safe], [[SAM], []]);
});

test('Safety turned on again forgets the message, and the sender can be taken off the Safe list', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  const one = await arrive(SAM, 'One', { results: vouching(SAM) });
  await mail.markSafe(ids(one));
  const said = await mail.unmarkSafe(ids(one));
  assert.equal(said.entry, SAM);
  assert.deepEqual([opens(one).off, opens(one).why], [true, 'sender'], 'still a safe sender until that is taken back too');
  mail.unlistSender({ accountId, entry: said.entry });
  assert.deepEqual([mail.junk().safe, opens(one).off], [[], false]);
});

test('Block Sender takes the sender off the safe list, and a message moved to Junk is forgotten', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  const one = await arrive(SAM, 'One', { results: vouching(SAM) });
  await mail.markSafe(ids(one));
  mail.listSender({ accountId, address: SAM, list: 'blocked' });
  assert.deepEqual(mail.junk({ accountId }).safe, []);
  mail.move({ ...ids(one), to: 'Junk' });
  const filed = mail.messages({ accountId, folder: 'Junk', limit: 20 }).rows.find((r) => r.subject === 'One');
  assert.equal(opens({ accountId, folder: 'Junk', id: filed.id }).off, false);
});

test('Never Block Sender marks the message safe and leaves the list to the window, which has already written it', async () => {
  const { mail, accountId, arrive, opens } = setUp();
  const one = await arrive('news@letters.example', 'Weekly');
  mail.listSender({ accountId, address: 'news@letters.example', list: 'safe' });
  await mail.markSafe({ ...ids(one), sender: false });
  assert.deepEqual([opens(one).off, mail.junk({ accountId }).safe], [true, ['news@letters.example']]);
});

test('while the server\'s name is not learnt, no sender is trusted by its checks: only the one message is marked', async () => {
  const { mail, arrive, opens, accountId } = setUp();
  const one = await arrive(SAM, 'One', { results: vouching(SAM), server: null });
  assert.equal((await mail.markSafe(ids(one))).held, 'learning');
  assert.equal(opens(one).off, true, 'the message itself');
  assert.deepEqual(mail.junk().safe, [], 'the sender is not added');
  mail.listSender({ accountId, address: SAM, list: 'safe' });
  const two = await arrive(SAM, 'Two', { results: vouching(SAM), server: null });
  assert.deepEqual([opens(two).off, opens(two).held], [false, 'learning']);
  const three = await arrive(SAM, 'Three', { results: vouching(SAM) });
  assert.equal(opens(three).off, true, 'once it is learnt');
});

test('a server whose name is not learnt yet has words of its own in both places Mail gives a reason (B227)', () => {
  const source = fs.readFileSync(new URL('../apps/desktop/renderer/apps/mail.js', import.meta.url), 'utf8');
  assert.match(source, /held === 'learning' \? t\('mail\.only-message-marked-safe-mail-still'/);
  assert.match(source, /heldSender\.why === 'learning' \? t\('mail\.sender-safe-sender-mail-still'/);
});
