// S24: a filtered list keeps the rows it showed while the reader stays on it.
// A message changed there stays in place, shown as it now is, and leaves only
// when the list is loaded again; new mail that matches is still added; a
// background refresh never takes a shown row away; a message the reader
// deletes, moves or archives leaves at once; the count stays honest.
import test from 'node:test';
import assert from 'node:assert/strict';
import { shownKey, loadIdentity, viewIdentity, isFiltered, createShown, keepShown, keepingTest } from '../apps/desktop/renderer/apps/mail/keep-shown.js';
import { arrange } from '../apps/desktop/renderer/apps/mail/parts.js';

const row = (id, extra = {}) => ({ accountId: 'a1', folder: 'INBOX', id: String(id), date: `2026-11-${String(10 + Number(id)).padStart(2, '0')}T09:00:00Z`, unread: true, ...extra });
const ids = (rows) => rows.map((r) => r.id);

test('the list is loaded again for another place, search or filter, or the same one chosen afresh', () => {
  const base = { accountId: 'a1', folder: 'INBOX', query: 'is:unread' };
  const one = loadIdentity(base);
  assert.equal(loadIdentity({ ...base, query: '  is:unread ' }), one, 'spaces round a search are the same search');
  assert.notEqual(loadIdentity({ ...base, folder: 'Archive' }), one);
  assert.notEqual(loadIdentity({ ...base, accountId: 'a2' }), one);
  assert.notEqual(loadIdentity({ ...base, query: 'is:starred' }), one);
  assert.notEqual(loadIdentity({ ...base, fresh: 1 }), one, 'the same filter chosen afresh');
  assert.notEqual(loadIdentity({ ...base, unified: true, role: 'inbox' }), one);
  assert.notEqual(loadIdentity({ ...base, allMail: true }), one);
  assert.notEqual(viewIdentity(one, 'unread'), viewIdentity(one, 'starred'));
  assert.equal(viewIdentity(one), viewIdentity(one, 'all'));
});

test('a list is filtered by a search or by a quick filter other than All', () => {
  assert.equal(isFiltered({}), false);
  assert.equal(isFiltered({ query: '  ', filter: 'all' }), false);
  assert.equal(isFiltered({ query: 'is:unread' }), true);
  assert.equal(isFiltered({ filter: 'starred' }), true);
});

test('the rows shown are kept for one view and let go when the view is another', () => {
  const shown = createShown();
  assert.equal(shown.reset('v1'), true);
  shown.see([row(1), row(2)]);
  assert.equal(shown.has(row(1, { unread: false })), true, 'the same message, changed');
  assert.equal(shown.has({ ...row(1), folder: 'Archive' }), false, 'the same id in another folder is another message');
  assert.equal(shown.reset('v1'), false, 'the same view keeps what it showed');
  assert.equal(shown.size, 2);
  shown.forget([row(2)]);
  assert.equal(shown.has(row(2)), false);
  shown.forget([shownKey(row(1))]);
  assert.equal(shown.size, 0);
  shown.see([row(3)]);
  assert.equal(shown.reset('v2'), true);
  assert.equal(shown.has(row(3)), false);
});

test('Unread: a message read stays in place, as it now is, until the list is loaded again', () => {
  const shown = createShown();
  shown.reset('unread');
  const prefs = { filter: 'unread' };
  const list = [row(1), row(2), row(3, { unread: false })];
  const first = arrange(list, prefs, shown);
  assert.deepEqual(ids(first), ['2', '1'], 'only the unread, newest first');
  shown.see(first);
  // Message 1 read: still listed, and shown read.
  const after = arrange(list.map((r) => (r.id === '1' ? { ...r, unread: false } : r)), prefs, shown);
  assert.deepEqual(ids(after), ['2', '1']);
  assert.equal(after.find((r) => r.id === '1').unread, false);
  // Message 3 was never shown here: read before, it does not appear.
  assert.equal(after.some((r) => r.id === '3'), false);
  // Loaded again: the rule applies afresh.
  shown.reset('unread, chosen afresh');
  assert.deepEqual(ids(arrange(list.map((r) => (r.id === '1' ? { ...r, unread: false } : r)), prefs, shown)), ['2']);
  // With nothing kept (the list not loaded for this view yet), the plain filter.
  assert.deepEqual(ids(arrange(list, prefs)), ['2', '1']);
});

test('the shown test keeps a row that passes or one shown', () => {
  const shown = createShown();
  shown.reset('v');
  shown.see([row(1)]);
  const t = keepingTest((r) => r.flagged, shown);
  assert.equal(t(row(1)), true);
  assert.equal(t(row(2)), false);
  assert.equal(t(row(2, { flagged: true })), true);
  const plain = (r) => r.flagged;
  assert.equal(keepingTest(plain, null), plain);
});

test('is:unread searched: a refresh adds new mail that matches and takes no shown row away', () => {
  const shown = createShown();
  shown.reset('v');
  const previous = { rows: [row(1), row(2, { unread: false })], total: 2, for: 'L' };
  shown.see(previous.rows);
  // The server's fresh answer: 2 was read here and no longer matches; 4 is new mail.
  const next = { rows: [row(1), row(4)], total: 2, for: 'L' };
  const merged = keepShown(previous, next, shown);
  assert.deepEqual(ids(merged.rows), ['1', '4', '2']);
  assert.equal(merged.rows.find((r) => r.id === '2').unread, false, 'kept as it now is');
  assert.equal(merged.total, 3, 'the count is the rows drawn');
  assert.equal(merged.kept, 1);
  // A row changed on the server and still matching comes as the server has it.
  const changed = keepShown(previous, { rows: [row(1, { flagged: true }), row(2)], total: 2 }, shown);
  assert.equal(changed.rows.find((r) => r.id === '1').flagged, true);
  assert.equal(changed.total, 2);
});

test('a row the reader removed is not kept, nor one never shown, nor any in a list with no search', () => {
  const shown = createShown();
  shown.reset('v');
  const previous = { rows: [row(1), row(2), row(3)], total: 3 };
  shown.see([row(1), row(2)]);
  // 1 deleted by the reader: act() takes it off the list and out of the shown rows.
  shown.forget([row(1)]);
  const fresh = { rows: [], total: 0 };
  assert.deepEqual(ids(keepShown({ ...previous, rows: previous.rows.filter((r) => r.id !== '1') }, fresh, shown).rows), ['2'], '3 was never shown');
  // A folder with no search: what the server no longer has is gone.
  assert.deepEqual(ids(keepShown(previous, fresh, shown, { filtered: false }).rows), []);
  // Nothing before: the answer as it came.
  assert.deepEqual(keepShown(null, { rows: [row(5)], total: 1 }, shown), { rows: [row(5)], total: 1 });
});

test('paging: a kept row that may only have fallen past the page does not count twice', () => {
  const shown = createShown();
  shown.reset('v');
  const previous = { rows: [row(1), row(2), row(3)], total: 900 };
  shown.see(previous.rows);
  // One page of 900 matches: 3 is not in it, but may be further on.
  const page = { rows: [row(1), row(2)], total: 900 };
  const merged = keepShown(previous, page, shown);
  assert.deepEqual(ids(merged.rows), ['1', '2', '3']);
  assert.equal(merged.total, 900);
  // A small total that the rows drawn pass: never fewer counted than drawn.
  const odd = keepShown(previous, { rows: [row(1), row(2)], total: 2 }, shown);
  assert.equal(odd.total, 3);
  const cut = keepShown({ rows: [row(1), row(2), row(3)] }, { rows: [row(1)], total: 2 }, shown);
  assert.equal(cut.total, 3, 'never less than the rows drawn');
});
