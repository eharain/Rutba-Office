// A folder's list is kept once read, for as long as its file is unchanged. A
// file system's clock moves in steps, so two writes close together can leave
// the same time on files of the same length. What the list gives has to be
// what was written last all the same. Here the clock stands still, which makes
// every write fall in one step.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { MailStore } from '@rutba/mailbox/store';

const statSync = fs.statSync;

/** List files keep one time; `sameFile`: and one file number, as where a file system gives none. */
function clockStandsStill(t, { sameFile = false } = {}) {
  fs.statSync = (file, options, ...rest) => {
    const st = statSync(file, options, ...rest);
    if (!String(file).endsWith('index.jsonl')) return st;
    const big = typeof st.size === 'bigint';
    st.mtimeMs = big ? 1000n : 1000;
    if (big) st.mtimeNs = 1000000000n;
    if (sameFile) st.ino = big ? 0n : 0;
    return st;
  };
  t.after(() => {
    fs.statSync = statSync;
  });
}

function storeWith(t, subjects) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-list-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const store = new MailStore(root);
  store.upsertFolder('a', { path: 'Work', name: 'Work' });
  const ids = subjects.map((subject, i) => {
    store.put('a', 'Work', {
      subject,
      messageId: `${subject}@example.com`,
      date: `2026-12-0${i + 1}T10:00:00.000Z`,
      // As an older version read it, with the header it came from: opening it corrects the list.
      from: [{ name: '"Bank', address: 'help@bank.example', display: '"Bank <help@bank.example>' }],
      to: [],
      headers: [{ name: 'From', key: 'from', value: '"Bank <help@bank.example>" <x@evil.example>' }],
    });
    return store.list('a', 'Work').rows.find((r) => r.subject === subject).id;
  });
  return { root, store, ids };
}

const foldersOf = (store, folder) => store.list('a', folder).rows.map((r) => r.folder);

for (const sameFile of [false, true]) {
  const where = sameFile ? ', where files have no number of their own' : '';

  test(`a folder renamed to a name as long lists its messages under the new name${where}`, (t) => {
    clockStandsStill(t, { sameFile });
    const { store } = storeWith(t, ['one', 'two']);
    store.renameFolder('a', 'Work', 'Done');
    assert.deepEqual(foldersOf(store, 'Done'), ['Done', 'Done']);
    store.renameFolder('a', 'Done', 'Work');
    assert.deepEqual(foldersOf(store, 'Work'), ['Work', 'Work']);
  });

  test(`a change that leaves the list as long is shown${where}`, (t) => {
    clockStandsStill(t, { sameFile });
    const { store, ids } = storeWith(t, ['one', 'two']);
    const marked = () => store.list('a', 'Work').rows.filter((r) => r.mark).map((r) => [r.subject, r.mark]);
    store.setFlags('a', 'Work', ids[0], { mark: 'red' });
    assert.deepEqual(marked(), [['one', 'red']]);
    store.setFlags('a', 'Work', ids[0], { mark: 'tan' });
    assert.deepEqual(marked(), [['one', 'tan']]);
  });

  test(`a search goes by the list as written last${where}`, (t) => {
    clockStandsStill(t, { sameFile });
    const { store, ids } = storeWith(t, ['one', 'two']);
    store.setFlags('a', 'Work', ids[0], { unread: true });
    store.setFlags('a', 'Work', ids[1], { unread: false });
    const unread = () => store.search('a', 'is:unread').map((r) => r.subject);
    assert.deepEqual(unread(), ['one']);
    // One read, the other unread: the list is as long as it was at the last search.
    store.setFlags('a', 'Work', ids[0], { unread: false });
    store.setFlags('a', 'Work', ids[1], { unread: true });
    assert.deepEqual(unread(), ['two']);
  });
}

test('a second store on the same files, as the search thread has, sees a list written again', (t) => {
  clockStandsStill(t);
  const { root, store, ids } = storeWith(t, ['one', 'two']);
  const other = new MailStore(root);
  const marks = (s) => s.list('a', 'Work').rows.map((r) => r.mark || '').sort();
  store.setFlags('a', 'Work', ids[0], { mark: 'red' });
  assert.deepEqual(marks(other), ['', 'red']);
  store.setFlags('a', 'Work', ids[0], { mark: 'tan' });
  assert.deepEqual(marks(other), ['', 'tan']);
});
