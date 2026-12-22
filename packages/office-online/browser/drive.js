// The person's drive as the pages show it: one list for the start page, for
// Open, for Save As and for moving a file, each making its own rows.

import { t } from '@rutba/office-ui/messages';
import { h } from './dom.js';
import { askJson } from './line.js';

let known = null;
/** Who this is, their top folder, and what their drive can do. Asked once. */
export const about = () => {
  known ??= askJson('api/start').catch((err) => { known = null; throw err; });
  return known;
};

export const filesAt = (place, after = null) => askJson(`api/files?${new URLSearchParams({ ...place, ...(after ? { after } : {}) })}`);

/** What was typed as a name, made fit to be one. */
export const tidyName = (typed) => typed.trim().replace(/[\\/:*?"<>|\u0000-\u001f]/g, '-').replace(/[. ]+$/, '');

/**
 * A list of what is at a place: `{}` the top folder, `{ folder }`, `{ in }`
 * for recent, shared or trash, `{ q }` for what a search finds, and
 * `{ beside }` for the folder a file is in.
 *
 * `rowOf(node)` makes a row, or null to leave it out. `to(place)` is asked to
 * go where a name in the trail leads. `shown(said)` hears of each new list,
 * and of null when it could not be had. `view.settled()` answers once the list
 * asked for last is there, for whatever is done in the folder just gone to.
 */
export function driveList({ rowOf, to, shown = () => {}, none = () => t('common.no-files-here'), className = 'on-list', ...more }) {
  const trail = h('nav', { class: 'on-trail', 'aria-label': t('common.folders') });
  const list = h('div', { class: className, ...more });
  const view = { trail, list, place: {}, folder: null };
  const go = to || ((place) => view.go(place));
  const step = (name, place, last) => (last
    ? h('span', { 'aria-current': 'page' }, name)
    : h('button', { type: 'button', class: 'on-link', onClick: () => go(place) }, name));
  const steps = (path, top) => {
    const own = path[0]?.id === top.id;
    const all = path.map((p, i) => step(p.id === top.id ? t('common.my-files') : p.name, p.id === top.id ? {} : { folder: p.id }, i === path.length - 1));
    if (!own) all.unshift(step(t('common.shared-with-me'), { in: 'shared' }, false));
    return all.flatMap((el, i) => (i ? [h('span', { class: 'on-dim', 'aria-hidden': 'true' }, '\u203a'), el] : [el]));
  };
  let asked = 0;
  let going = Promise.resolve();
  view.go = (place, after = null) => (going = load(place, after));
  view.settled = async () => {
    for (let last = null; last !== going;) await (last = going);
  };
  const load = async (place, after) => {
    const mine = ++asked;
    let said;
    let top;
    try {
      [{ top }, said] = await Promise.all([about(), filesAt(place, after)]);
    } catch (err) {
      if (mine !== asked) return;
      Object.assign(view, { place, folder: null });
      trail.replaceChildren(step(t('common.my-files'), {}, false));
      list.replaceChildren(h('p', { class: 'on-none' }, err.message));
      shown(null);
      return;
    }
    if (mine !== asked) return;
    if (!after) {
      view.place = place.beside ? { folder: said.folder.id } : place;
      view.folder = said.folder || null;
      list.replaceChildren();
      trail.replaceChildren(...(said.path ? steps(said.path, top) : []));
      shown(said);
    }
    list.querySelector('.on-more')?.remove();
    list.append(...said.nodes.map(rowOf).filter(Boolean));
    if (said.next) list.append(h('button', { type: 'button', class: 'on-button on-more', onClick: () => view.go(view.place, said.next) }, t('common.more-files')));
    if (!list.children.length) list.append(h('p', { class: 'on-none' }, none(view.place)));
  };
  return view;
}

/** The box that searches the drive: empties back to where the list was. */
export function searchBox(view) {
  let late = null;
  let from = {};
  const box = h('input', {
    type: 'search',
    class: 'on-input',
    placeholder: t('common.search-my-files'),
    'aria-label': t('common.search-my-files'),
    onInput: () => {
      clearTimeout(late);
      late = setTimeout(() => {
        const q = box.value.trim();
        if (!view.place.q) from = view.place;
        view.go(q ? { q } : from);
      }, 200);
    },
  });
  /** Going somewhere else ends the search. */
  box.clear = () => { clearTimeout(late); box.value = ''; };
  return box;
}
