// Files opened from the Locker in memory, reached by Word, Sheets and Slides
// where they really run: the document service on its own thread
// (doc-worker.js, started by doc-host.js), with the table of files opened in
// memory and the Locker on the main process. The table reaches the thread
// through a mirror and requests (memory-mirror.js), and a lock reaches the
// thread's documents the other way. Everything here goes through the real
// thread: a test of the service built in this process would not see a
// thread that has no table (2.26.0, the integrator's second review).
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { tempDir } from './temp-dirs.js';
import { buildDocx } from '@rutba/ooxml/build';
import { readZip } from '@rutba/ooxml/zip';
import { createLocker } from '../apps/desktop/main/extras/locker/locker.js';
import { createMemoryOpener } from '../apps/desktop/main/extras/locker/memory.js';
import { createMemoryFiles, setMemoryFiles, unsavedOf } from '../apps/desktop/main/memory-files.js';
import { createDocumentHost } from '../apps/desktop/main/doc-host.js';

const CHEAP = { N: 1024, r: 8, p: 1 };

/** The words of a Word file's body. */
const wordsOf = (bytes) => {
  const part = readZip(Buffer.from(bytes)).entries.find((e) => e.name.replace(/^\//, '') === 'word/document.xml');
  return part ? Buffer.from(part.data).toString('utf8').replace(/<[^>]+>/g, '') : '';
};

function everyFile(dir) {
  let list = [];
  try {
    list = fs.readdirSync(dir, { withFileTypes: true });
  } catch {
    return [];
  }
  const out = [];
  for (const e of list) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) out.push(...everyFile(p));
    else out.push(p);
  }
  return out;
}

/** Files under these folders with these words in them, as bytes or as a Word file's text. */
const plainWith = (dirs, word) => dirs.flatMap(everyFile).filter((f) => {
  let b;
  try {
    b = fs.readFileSync(f);
  } catch {
    return false; // gone while looking: another test's file
  }
  if (b.includes(Buffer.from(word))) return true;
  if (b.subarray(0, 2).toString('latin1') !== 'PK') return false;
  try {
    return wordsOf(b).includes(word);
  } catch {
    return false;
  }
});

/** What Office made in the temp folder since `before` (print jobs, embedded objects, scratch files); other tests share the folder. */
const newInTemp = (seen) => fs.readdirSync(os.tmpdir()).filter((n) => !seen.has(n) && /^rutba-(print|object|office)-/.test(n)).map((n) => path.join(os.tmpdir(), n));

const settle = async (fn, ms = 5000) => {
  const until = Date.now() + ms;
  for (;;) {
    if (await fn()) return true;
    if (Date.now() > until) return false;
    await new Promise((r) => setTimeout(r, 25));
  }
};

/**
 * How long a lock in these tests may wait on the thread for one file: far longer than any of them takes, so
 * that a lock which ends at all ended on an answer, however busy the computer is, and one that sits out its
 * time is still waiting when `ended` gives up on it. The tests used to time the lock against four seconds,
 * which other work on the processors could use up (B141, B171).
 */
const LOCK_WAIT_MS = 5 * 60 * 1000;
const GIVE_UP_MS = 2 * 60 * 1000;

/** The lock's own answer, or a failure that says it was still waiting. */
const ended = (lock, what) => {
  let timer = null;
  return Promise.race([
    lock,
    new Promise((resolve, reject) => {
      timer = setTimeout(() => reject(new Error(`the lock was still waiting for ${what}`)), GIVE_UP_MS);
    }),
  ]).finally(() => clearTimeout(timer));
};

const insert = (text) => [{ op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } }, { op: 'insertText', text }];

let L;
before(async () => {
  const profile = tempDir('rl-thread-');
  const folder = tempDir('rl-thread-folder-');
  const locker = createLocker({ dir: profile, cost: CHEAP, large: 512 * 1024 });
  await locker.setup('pw');
  const { id } = await locker.addFolder(folder, { afterLock: 'delete', hidden: true, keepVersions: 5 });
  const table = createMemoryFiles({ root: path.join(profile, 'mem') });
  setMemoryFiles(table);
  const recoveryDir = path.join(profile, 'recovery');
  const memory = createMemoryOpener({ locker, table, recoveryDir, unsavedOf, unsavedWaitMs: LOCK_WAIT_MS });
  // The document service's own recovery folder, where a document not from the Locker keeps its copies in the clear.
  const docRecovery = tempDir('rl-thread-recovery-');
  const tempBefore = new Set(fs.readdirSync(os.tmpdir()));
  const host = createDocumentHost({ holdBlob: (b, ty, n, o) => ({ id: o?.id || 'b', url: `rutba://blob/${o?.id || 'b'}` }), releaseBlob: () => {}, blobUrl: (i) => `rutba://blob/${i}` }).start();
  host.provide({ measureMath: async () => new Map(), setting: () => {}, teach: () => {} });
  host.init({ recoveryDir: docRecovery, locale: 'en-GB', settings: {} });
  const { doc, direct } = await host.ready();
  L = { profile, folder, locker, id, table, memory, recoveryDir, docRecovery, tempBefore, host, doc, direct };
});
after(async () => {
  await L?.host.stop();
});

/** A locked Word file with these words, opened in memory, and open in the service on its thread. */
async function openLocked(name, words) {
  fs.writeFileSync(path.join(L.folder, name), buildDocx({ paragraphs: [words] }));
  await L.locker.lockWaiting(L.id);
  const { path: p } = await L.memory.open(L.id, name);
  const s = await L.doc.open({ path: p });
  return { p, s };
}

const lockedWords = async (rel) => wordsOf((await L.locker.readBytes(L.id, rel)).bytes);
const refused = (err) => err?.code === 'LOCKER_ONLY';

test('the service runs on its own thread, and opens a locked document from the table, not from the disk', async () => {
  assert.equal(L.host.threaded, true);
  const word = `OPENED${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Opened.docx', word);
  assert.equal(s.path, p);
  assert.match(JSON.stringify(await L.doc.model({ id: s.id })), new RegExp(word));
  await L.doc.close({ id: s.id });
  // A check's open, which waits for its answer: the thread waits on the main process for the bytes in turn.
  const again = L.direct.open({ path: p });
  assert.match(JSON.stringify(L.direct.model({ id: again.id })), new RegExp(word));
  L.direct.close({ id: again.id });
  await L.table.drop(p);
});

test('a save from the thread is sealed into the locked file, and nothing goes out of the Locker', async () => {
  const word = `SAVED${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Tender.docx', 'Tender one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.save({ id: s.id, path: p });
  assert.match(await lockedWords('Tender.docx'), new RegExp(word), 'the next version of the locked file');
  // Printing knows it is from the Locker, so its job stays in memory.
  assert.equal((await L.doc.printSource({ id: s.id })).locked, true);
  // Save As, Export as PDF's check, an embedded object, letters from a merge, a comparison: all refused.
  const outside = path.join(tempDir('rl-thread-out-'), 'Tender.docx');
  await assert.rejects(L.doc.save({ id: s.id, path: outside }), refused);
  await assert.rejects(Promise.resolve().then(() => L.doc.staysInLocker({ id: s.id, to: outside.replace(/docx$/, 'pdf') })), refused);
  await assert.rejects(L.doc.objectFile({ id: s.id, part: 'word/embeddings/oleObject1.xlsx' }), refused);
  await assert.rejects(L.doc.mailMerge({ id: s.id, action: 'finish' }), refused);
  await assert.rejects(L.doc.mailMerge({ id: s.id, action: 'messages' }), refused);
  const other = path.join(tempDir('rl-thread-other-'), 'Other.docx');
  fs.writeFileSync(other, buildDocx({ paragraphs: ['Other.'] }));
  await assert.rejects(L.doc.compare({ original: p, revised: other }), refused);
  assert.equal(fs.existsSync(outside), false);
  await L.doc.close({ id: s.id });
  await L.table.drop(p);
  assert.deepEqual(plainWith([L.profile, L.folder, L.docRecovery, ...newInTemp(L.tempBefore)], word), []);
});

test('autosave and a PDF or Image window\'s copy are sealed by the Locker, never written in the clear', async () => {
  const word = `AUTOSAVED${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Draft.docx', 'Draft one.');
  const entry = () => L.table.entry(p);
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.autosave();
  assert.ok(await settle(() => entry()?.info.unsaved === true), 'sealed as its locked recovery copy');
  assert.ok(fs.existsSync(path.join(L.recoveryDir, entry().info.slot)));
  // A PDF window's work, handed over by its key: sealed, and given up again when the window gives it up.
  const pdfWord = `PDFWORK${crypto.randomUUID().slice(0, 6)}`;
  const kept = await L.doc.keepCopy({ key: 'pdfwin1', kind: 'pdf', name: 'Draft.docx', path: p, bytes: Buffer.from(`%PDF-1.7 ${pdfWord}`) });
  assert.equal(kept.locker, true);
  assert.equal(kept.file, null, 'no file of its own');
  await L.doc.dropCopy({ key: 'pdfwin1' });
  assert.ok(await settle(() => entry()?.info.unsaved === false), 'given up: not unsaved');
  assert.deepEqual(everyFile(L.docRecovery), [], 'nothing in the service\'s own recovery folder');
  await L.doc.close({ id: s.id });
  await L.table.drop(p);
  assert.deepEqual(plainWith([L.profile, L.folder, L.docRecovery, ...newInTemp(L.tempBefore)], word), []);
  assert.deepEqual(plainWith([L.profile, L.folder, L.docRecovery, ...newInTemp(L.tempBefore)], pdfWord), []);
});

test('a lock asks the thread for a document\'s unsaved work, and letting the file go closes it on the thread', async () => {
  const word = `UNSAVED${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Letter.docx', 'Letter one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  const got = await unsavedOf(p);
  assert.match(wordsOf(got.bytes), new RegExp(word), 'asked across the thread');
  assert.ok(Number.isFinite(got.version) && got.key, 'with the version it is of');
  const slot = L.table.entry(p).info.slot;
  await L.memory.sealOpen();
  assert.ok(fs.existsSync(path.join(L.recoveryDir, slot)), 'sealed before the lock');
  await L.table.drop(p);
  assert.ok(await settle(async () => !(await L.doc.sessions()).some((x) => x.id === s.id)), 'the session on the thread is closed');
  await L.memory.dismiss(slot);
});

test('a lock while a save is crossing the thread loses nothing: the save is in the locked file, or its work is offered again', async () => {
  const word = `INFLIGHT${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Race.docx', 'Race one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  const saving = L.doc.save({ id: s.id, path: p }).then(() => 'saved', (err) => err?.code || 'failed');
  await L.memory.sealOpen();
  await L.locker.lock();
  await L.memory.closeAll();
  await saving;
  await L.locker.unlock({ password: 'pw' });
  const inFile = (await lockedWords('Race.docx')).includes(word);
  const offered = (await L.memory.offers()).filter((o) => o.rel === 'Race.docx');
  let inOffer = false;
  for (const o of offered) {
    if (!o.unsaved) continue;
    const back = await L.memory.reopen(o.key);
    inOffer ||= wordsOf(await L.table.read(back.path)).includes(word);
    await L.table.drop(back.path);
    await L.memory.dismiss(o.key);
  }
  for (const o of offered) await L.memory.dismiss(o.key);
  assert.ok(inFile || inOffer, JSON.stringify({ inFile, offered }));
  assert.ok(await settle(async () => !(await L.doc.sessions()).some((x) => x.id === s.id)));
});

test('a document in an older format saves from the thread as a new file in the current format, beside it', async () => {
  fs.writeFileSync(path.join(L.folder, 'Notice.htm'), '<html><body><p>Old notice.</p></body></html>');
  await L.locker.lockWaiting(L.id);
  const { path: p } = await L.memory.open(L.id, 'Notice.htm');
  const s = await L.doc.open({ path: p });
  await L.doc.apply({ id: s.id, ops: insert('NEWNOTICE ') });
  const saved = await L.doc.save({ id: s.id, path: p });
  assert.equal(path.basename(saved.path), 'Notice.docx');
  assert.match(await lockedWords('Notice.docx'), /NEWNOTICE/);
  await L.doc.close({ id: s.id });
  await L.table.drop(saved.path);
});

test('a thread started again is sent the table before its first call, and a file whose session was lost still seals and closes', async () => {
  const word = `RESTART${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Restart.docx', 'Restart one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.autosave();
  assert.ok(await settle(() => L.table.entry(p)?.info.unsaved === true), 'its work sealed before the thread stops');
  const was = L.host.threadId;
  await L.host.crashForCheck();
  assert.ok(await settle(() => L.host.threadId !== null && L.host.threadId !== was, 15000), 'started again');
  // The new thread knows the file: the first call names it, and the mirror is there before it.
  // An open that cannot wait for the Locker refuses, rather than open the saved file as unsaved.
  await assert.rejects(L.doc.open({ path: p }), /unsaved work kept in the Locker/);
  const again = await L.doc.openAsync({ path: p });
  const model = JSON.stringify(await L.doc.model({ id: again.id }));
  assert.match(model, new RegExp(word), 'opened again with the work sealed before the thread stopped');
  assert.equal(again.dirty, true, 'and still unsaved');
  await L.doc.close({ id: again.id });
  // A lock with the session gone: it does not wait for an answer that cannot come, and keeps the sealed copy.
  const slot = L.table.entry(p).info.slot;
  await ended(L.memory.sealOpen(), 'an answer from a session that is gone');
  await L.table.drop(p);
  const offer = (await L.memory.offers()).find((o) => o.key === slot);
  assert.equal(offer?.unsaved, true, 'the copy sealed before the thread stopped is offered');
  const back = await L.memory.reopen(slot);
  assert.match(wordsOf(await L.table.read(back.path)), new RegExp(word));
  await L.table.drop(back.path);
  await L.memory.dismiss(slot);
});

test('after a thread restart, a file in an older format opens with the work sealed before it stopped, still unsaved', async () => {
  const word = `OLDFORMAT${crypto.randomUUID().slice(0, 6)}`;
  fs.writeFileSync(path.join(L.folder, 'Bulletin.htm'), '<html><body><p>Old bulletin.</p></body></html>');
  await L.locker.lockWaiting(L.id);
  const { path: p } = await L.memory.open(L.id, 'Bulletin.htm');
  const s = await L.doc.openAsync({ path: p });
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.autosave();
  assert.ok(await settle(() => L.table.entry(p)?.info.unsaved === true), 'its work sealed (as a .docx) before the thread stops');
  const was = L.host.threadId;
  await L.host.crashForCheck();
  assert.ok(await settle(() => L.host.threadId !== null && L.host.threadId !== was, 15000), 'started again');
  const again = await L.doc.openAsync({ path: p });
  assert.match(JSON.stringify(await L.doc.model({ id: again.id })), new RegExp(word), 'the sealed copy opens by what is in it');
  assert.equal(again.dirty, true, 'and still unsaved');
  assert.equal(again.setAside, undefined);
  await L.doc.close({ id: again.id });
  const slot = L.table.entry(p).info.slot;
  await L.memory.sealOpen();
  await L.table.drop(p);
  await L.memory.dismiss(slot);
});

test('work sealed before a thread restart whose copy will not open is set aside: the file opens as saved, and the next unlock offers that work', async () => {
  const word = `ASIDE${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Aside.docx', 'Aside one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.autosave();
  assert.ok(await settle(() => L.table.entry(p)?.info.unsaved === true));
  const sealedSlot = L.table.entry(p).info.slot;
  const was = L.host.threadId;
  await L.host.crashForCheck();
  assert.ok(await settle(() => L.host.threadId !== null && L.host.threadId !== was, 15000), 'started again');
  // The sealed copy will not open, once.
  const real = L.locker.openRecovery;
  L.locker.openRecovery = async () => {
    L.locker.openRecovery = real;
    throw new Error('will not open');
  };
  let again;
  try {
    again = await L.doc.openAsync({ path: p });
  } finally {
    L.locker.openRecovery = real;
  }
  assert.equal(again.setAside, 'offered', 'the window is told it is offered later');
  assert.equal(again.dirty, false, 'nothing on screen is unsaved');
  assert.doesNotMatch(JSON.stringify(await L.doc.model({ id: again.id })), new RegExp(word), 'opened as saved');
  assert.notEqual(L.table.entry(p).info.slot, sealedSlot, 'the file has a copy of its own now');
  assert.equal(L.table.entry(p).info.unsaved, false);
  // Typing and an autosave now seal into its own copy, never over the earlier work; a save does not forget it.
  await L.doc.apply({ id: again.id, ops: insert('AFTERWARDS ') });
  await L.doc.autosave();
  assert.ok(await settle(() => L.table.entry(p)?.info.unsaved === true));
  await L.doc.save({ id: again.id, path: p });
  assert.ok(fs.existsSync(path.join(L.recoveryDir, sealedSlot)), 'the earlier work is still there');
  await L.doc.close({ id: again.id });
  await L.memory.sealOpen();
  await L.table.drop(p);
  const earlier = (await L.memory.offers()).find((o) => o.key === sealedSlot);
  assert.equal(earlier?.unsaved, true, 'and is offered');
  const back = await L.memory.reopen(sealedSlot);
  assert.match(wordsOf(await L.table.read(back.path)), new RegExp(word));
  await L.table.drop(back.path);
  for (const o of await L.memory.offers()) if (o.rel === 'Aside.docx') await L.memory.dismiss(o.key);
  await L.memory.dismiss(sealedSlot);
});

test('a copy a PDF window sent just before a lock is sealed, though it was still on its way to the thread', async () => {
  fs.writeFileSync(path.join(L.folder, 'Chart.pdf'), '%PDF-1.4 saved');
  await L.locker.lockWaiting(L.id);
  const { path: p } = await L.memory.open(L.id, 'Chart.pdf');
  const slot = L.table.entry(p).info.slot;
  // The thread is held by a large document's open, and the copy is sent behind it: still on its way when
  // the lock reaches the file, the only one in the table.
  const big = path.join(tempDir('rl-thread-big-'), 'Big.docx');
  fs.writeFileSync(big, buildDocx({ paragraphs: Array.from({ length: 5000 }, (_, i) => `Paragraph ${i} of a long document, to keep the thread busy.`) }));
  const busy = L.doc.open({ path: big });
  const order = [];
  const sent = L.doc.keepCopy({ key: 'chart1', kind: 'pdf', name: 'Chart.pdf', path: p, bytes: Buffer.from('%PDF-1.4 WINDOWWORK') }).then(() => order.push('the copy arrived'));
  assert.deepEqual(L.table.entries().map((e) => e.name), ['Chart.pdf']);
  // Nothing has been awaited since the copy was sent, so it cannot have arrived when the lock begins.
  order.push('the lock began');
  await ended(L.memory.sealOpen(), 'the copy, though it had arrived');
  order.push('the lock ended');
  await sent;
  await L.doc.close({ id: (await busy).id });
  assert.deepEqual(order, ['the lock began', 'the copy arrived', 'the lock ended'], 'the lock waited for the copy, and for nothing after it');
  await L.table.drop(p);
  const offer = (await L.memory.offers()).find((o) => o.key === slot);
  assert.equal(offer?.unsaved, true, 'offered as unsaved work');
  const back = await L.memory.reopen(slot);
  assert.match((await L.table.read(back.path)).toString(), /WINDOWWORK/);
  await L.table.drop(back.path);
  await L.memory.dismiss(slot);
});

test('a lock does not wait past its time for a thread that is slow to answer, and keeps the copy sealed before', async () => {
  const word = `SLOW${crypto.randomUUID().slice(0, 6)}`;
  const { p, s } = await openLocked('Slow.docx', 'Slow one.');
  await L.doc.apply({ id: s.id, ops: insert(`${word} `) });
  await L.doc.autosave();
  assert.ok(await settle(() => L.table.entry(p)?.info.unsaved === true));
  // The thread's answer is held back until the lock has ended: a lock that waits for it never ends.
  let answer = null;
  const held = new Promise((resolve) => {
    answer = resolve;
  });
  let asked = 0;
  const slow = async (...how) => {
    asked += 1;
    await held;
    return unsavedOf(...how);
  };
  // Whether a save is on its way is answered at once, so that the unsaved work itself is what the lock asks for and does not get.
  const hasty = createMemoryOpener({ locker: L.locker, table: L.table, recoveryDir: L.recoveryDir, unsavedOf: slow, busyOf: async () => false, unsavedWaitMs: 1 });
  await L.doc.apply({ id: s.id, ops: insert('LATER ') });
  const slot = L.table.entry(p).info.slot;
  try {
    await ended(hasty.sealOpen(), 'the unsaved words, past its time');
  } finally {
    answer();
  }
  assert.equal(asked, 1, 'the thread was asked, once');
  await L.table.drop(p);
  const back = await L.memory.reopen(slot);
  const words = wordsOf(await L.table.read(back.path));
  assert.match(words, new RegExp(word), 'the copy sealed before is the one kept');
  await L.table.drop(back.path);
  await L.memory.dismiss(slot);
});

test('the Locker does not let a file go while its save is still on the thread', async () => {
  const { p, s } = await openLocked('Busy.docx', 'Busy one.');
  // Read by a window: shown, and no window shows it now.
  await L.table.read(p);
  await L.doc.apply({ id: s.id, ops: insert('BUSYWORD ') });
  const saving = L.doc.save({ id: s.id, path: p });
  const gone = await L.memory.reap({ shown: () => false });
  await saving;
  assert.deepEqual(gone, [], 'kept while the save was on its way');
  assert.match(await lockedWords('Busy.docx'), /BUSYWORD/);
  const later = await L.memory.reap({ shown: () => false });
  assert.equal(later.length, 1, 'let go once it has landed');
});
