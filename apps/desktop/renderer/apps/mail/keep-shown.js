// A filtered list keeps the rows it showed while the reader stays on it (S24).
//
// Unread, Starred, Attachments, and a search such as is:unread, is:starred,
// has:attachment: before 2.29 a message read, unflagged or otherwise changed
// there dropped out of the list at once, under the reader's eye, and a
// background fetch did the same to anything that stopped matching. Now a row
// once shown stays, as it now is, until the list is loaded again: another
// folder or filter, the same filter chosen afresh, or Mail opened again. New
// mail that matches is still added. A message the reader deletes, moves or
// archives leaves at once (act() takes it out, and `forget` here).
//
// Plain functions, with no window, so the rule is tested on its own.

/** A row's key: the same message in the same folder of the same account. */
export const shownKey = (r) => `${r?.accountId ?? ''}\u0000${r?.folder ?? ''}\u0000${r?.id ?? ''}`;

/**
 * What the list was loaded for: where (every account and archive, the
 * combined folders of one role, or one folder), with which search, and how
 * many times the reader has chosen it afresh. A change in any of these is a
 * list loaded again, and the rows it showed are let go.
 */
export function loadIdentity({ allMail = false, unified = false, role = null, accountId = null, folder = null, query = '', fresh = 0 } = {}) {
  const where = allMail ? 'all' : unified ? `unified:${role ?? ''}` : `${accountId ?? ''}:${folder ?? ''}`;
  return JSON.stringify([where, String(query || '').trim(), fresh]);
}

/** The list as the reader sees it: what it was loaded for, and the quick filter over it. */
export const viewIdentity = (load, filter = 'all') => JSON.stringify([load, filter || 'all']);

/** Whether a list is a filtered one: a search, or a quick filter other than All. */
export const isFiltered = ({ query = '', filter = 'all' } = {}) => Boolean(String(query || '').trim()) || (filter || 'all') !== 'all';

/**
 * The rows shown in one view, kept until the view changes. `see(rows)` notes
 * rows drawn, `has(row)` asks, `forget(rows)` lets rows the reader removed go,
 * and `reset(id)` starts again when the view is another (or the same one
 * chosen afresh), saying whether it did.
 */
export function createShown() {
  let view = null;
  let keys = new Set();
  return {
    reset(id) {
      if (id === view) return false;
      view = id;
      keys = new Set();
      return true;
    },
    view: () => view,
    see(rows) {
      for (const r of rows || []) keys.add(shownKey(r));
    },
    has: (r) => keys.has(shownKey(r)),
    forget(rows) {
      for (const r of rows || []) keys.delete(typeof r === 'string' ? r : shownKey(r));
    },
    get size() {
      return keys.size;
    },
  };
}

/**
 * A fresh answer for the same list, merged with what the reader has been
 * shown: every row of `next` (new mail that matches among them, and each
 * changed row as it now is), then every row of `previous` that was shown and
 * is no longer in `next`, as the list last had it. With nothing shown, or a
 * list that is not filtered, it is `next` as it came.
 *
 * The count stays honest. When `next` is the whole answer (every match came
 * back), a kept row no longer matches, so the total counts it as well. When
 * `next` is one page of more (its total beyond its rows), a kept row may
 * only have fallen past the page and be counted already, so the total is the
 * answer's own, and never less than the rows drawn.
 */
export function keepShown(previous, next, shown, { filtered = true } = {}) {
  const fresh = { ...next, rows: next?.rows || [] };
  if (!filtered || !shown || !previous?.rows?.length) return fresh;
  const inNext = new Set(fresh.rows.map(shownKey));
  const kept = previous.rows.filter((r) => !inNext.has(shownKey(r)) && shown.has(r));
  if (!kept.length) return fresh;
  const total = fresh.total ?? fresh.rows.length;
  const whole = total <= fresh.rows.length;
  const rows = [...fresh.rows, ...kept];
  return { ...fresh, rows, total: whole ? total + kept.length : Math.max(total, rows.length), kept: kept.length };
}

/**
 * The quick filter's test with the shown rows kept: a row that passes, or one
 * already shown in this view, which stays as it now is.
 */
export const keepingTest = (test, shown) => (shown ? (r) => test(r) || shown.has(r) : test);
