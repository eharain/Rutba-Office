// The few things the pages here are made of, without a framework: the start
// page and the dialogs are small, and the windows bring their own.
//
// Text is always set as text. Nothing here takes HTML.

import { t } from '@rutba/office-ui/messages';

export function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [key, value] of Object.entries(props || {})) {
    if (value === undefined || value === null || value === false) continue;
    if (key.startsWith('on')) el.addEventListener(key.slice(2).toLowerCase(), value);
    else if (key === 'class') el.className = value;
    else if (key in el && key !== 'list' && key !== 'role') el[key] = value;
    else el.setAttribute(key, value === true ? '' : value);
  }
  el.append(...kids.flat().filter((k) => k !== null && k !== undefined && k !== false));
  return el;
}

/** A name with a letter for each kind of file, as the start page and the open dialog list them. */
export const mark = (app) => h('span', { class: `on-mark ${app || 'other'}`, 'aria-hidden': 'true' }, { word: 'D', sheets: 'W', slides: 'P', image: 'I', video: 'V', pdf: 'F' }[app] || '');

export const when = (at) => {
  const d = new Date(at);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
};

export const size = (n) => (n >= 1073741824 ? `${Number((n / 1073741824).toFixed(1))} GB` : n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round((n || 0) / 1024))} KB`);

/**
 * A dialog over the page: `body(done)` makes what is in it, `done(answer)`
 * closes it. Escape answers `cancelled`. The focus goes back where it was.
 */
export function dialog({ title, cancelled = null, body, className = '' }) {
  return new Promise((resolve) => {
    const before = document.activeElement;
    const el = h('dialog', { class: `on-dialog ${className}`, 'aria-label': title });
    const done = (answer) => {
      if (!el.isConnected) return;
      el.close();
      el.remove();
      before?.focus?.();
      resolve(answer);
    };
    el.addEventListener('cancel', (e) => { e.preventDefault(); done(cancelled); });
    // The windows' own keys stay out of what is typed here.
    for (const kind of ['keydown', 'keyup', 'keypress', 'paste', 'copy', 'cut']) el.addEventListener(kind, (e) => e.stopPropagation());
    el.append(h('h2', {}, title), ...[body(done)].flat());
    document.body.append(el);
    el.showModal();
  });
}

/** A button that opens a short list of things to do: `[label, run]` each. The arrow keys go through it, Escape closes it. */
export function menu(label, items) {
  const open = (e) => {
    const list = h('div', { class: 'on-menu', role: 'menu', popover: 'auto', 'aria-label': label },
      items.map(([name, run]) => h('button', { type: 'button', role: 'menuitem', onClick: () => { list.hidePopover(); run(); } }, name)));
    list.addEventListener('toggle', (ev) => { if (ev.newState === 'closed') list.remove(); });
    list.addEventListener('keydown', (ev) => {
      const step = { ArrowDown: 1, ArrowUp: -1 }[ev.key];
      if (!step) return;
      ev.preventDefault();
      const all = [...list.children];
      all[(all.indexOf(document.activeElement) + step + all.length) % all.length].focus();
    });
    document.body.append(list);
    list.showPopover();
    const at = e.currentTarget.getBoundingClientRect();
    const box = list.getBoundingClientRect();
    list.style.left = `${Math.max(8, Math.min(at.right - box.width, window.innerWidth - box.width - 8))}px`;
    list.style.top = `${at.bottom + box.height > window.innerHeight ? Math.max(8, at.top - box.height) : at.bottom}px`;
    list.firstElementChild.focus();
  };
  return h('button', { type: 'button', class: 'on-x', 'aria-label': label, 'aria-haspopup': 'menu', title: label, onClick: open }, '\u22ef');
}

/** The lines across the top of the window: one of each kind at a time. */
export function bar(kind, message, actions = [], { closes = true } = {}) {
  let shelf = document.querySelector('.on-bars');
  if (!shelf) {
    shelf = h('div', { class: 'on-bars', role: 'status' });
    document.body.append(shelf);
  }
  unbar(kind);
  const row = h('div', { class: `on-bar ${kind}` }, h('span', {}, message),
    ...actions.map(({ label, run, href, download }) => (href
      ? h('a', { class: 'on-link', href, target: download ? undefined : '_blank', download: download === true ? '' : download || undefined }, label)
      : h('button', { type: 'button', class: 'on-button', onClick: () => run(() => row.remove()) }, label))),
    closes ? h('button', { type: 'button', class: 'on-x', 'aria-label': t('common.close'), onClick: () => row.remove() }, '\u00d7') : null);
  row.dataset.kind = kind;
  shelf.append(row);
  return row;
}

export const unbar = (kind) => document.querySelectorAll(`.on-bar[data-kind="${kind}"]`).forEach((e) => e.remove());
