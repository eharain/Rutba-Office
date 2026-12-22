// Choosing a file, naming one and asking a question, in the page: what the
// desktop leaves to the system's own windows.

import { t } from '@rutba/office-ui/messages';
import { APPS } from '../src/policy.js';
import { bar, dialog, h, mark, size, when } from './dom.js';
import { askJson } from './line.js';
import { holdLocal } from './local.js';

const OURS = new Set(Object.values(APPS).flatMap((a) => a.extensions));
const extOf = (name) => (/\.([^.\\/]+)$/.exec(String(name))?.[1] || '').toLowerCase();
export const nameOf = (p) => {
  const last = String(p || '').split(/[\\/]/).pop();
  return last;
};

/** The extensions the filters let through, or null when any file will do. */
const wanted = (filters) => {
  const all = (filters || []).flatMap((f) => f.extensions || []).map((e) => e.toLowerCase());
  return !all.length || all.includes('*') ? null : all;
};

/** The browser's own file window. Answers the files, none when it was closed. */
function pickLocal({ extensions, multiple }) {
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', multiple: Boolean(multiple), accept: (extensions || []).map((e) => `.${e}`).join(',') });
    input.hidden = true;
    const done = (files) => { input.remove(); resolve(files); };
    input.addEventListener('change', () => done([...input.files]));
    input.addEventListener('cancel', () => done([]));
    document.body.append(input);
    input.click();
  });
}

const button = (label, run, { primary = false, ...more } = {}) => h('button', { type: 'button', class: `on-button${primary ? ' primary' : ''}`, onClick: run, ...more }, label);

/** Paths, as the desktop's open dialog answers: none when it was closed. */
export async function openDialog({ title, filters, multiple = false, directory = false } = {}) {
  if (directory) return [];
  const extensions = wanted(filters);
  const documents = extensions ? extensions.filter((e) => OURS.has(e)) : [...OURS];
  // Only a click opens the browser's file window. When it came straight from one, a picture is picked at once.
  if (!documents.length && navigator.userActivation?.isActive) return (await pickLocal({ extensions, multiple })).map(holdLocal);

  return dialog({
    title: title || t('common.open'),
    cancelled: [],
    className: 'open',
    body: (done) => {
      const local = button(t('common.from-this-computer'), async () => {
        const files = await pickLocal({ extensions, multiple });
        if (files.length) done(files.map(holdLocal));
      }, { primary: !documents.length });
      const foot = (...more) => h('div', { class: 'on-foot' }, local, h('span', { class: 'on-gap' }), button(t('common.cancel'), () => done([])), ...more);
      if (!documents.length) return [foot()];

      const list = h('div', { class: 'on-list', role: 'listbox', 'aria-label': t('common.my-files'), 'aria-multiselectable': multiple ? 'true' : undefined });
      const picked = new Set();
      const go = button(t('common.open'), () => done([...picked]), { primary: true, disabled: true });
      let asked = 0;
      let next = null;
      const show = async (query, after = null) => {
        const mine = ++asked;
        let said;
        try {
          said = await askJson(`api/files?q=${encodeURIComponent(query)}${after ? `&after=${encodeURIComponent(after)}` : ''}`);
        } catch (err) {
          if (mine === asked) list.replaceChildren(h('p', { class: 'on-none' }, err.message));
          return;
        }
        if (mine !== asked) return;
        if (!after) { list.replaceChildren(); picked.clear(); go.disabled = true; }
        list.querySelector('.on-more')?.remove();
        for (const f of said.files.filter((x) => documents.includes(extOf(x.name)))) {
          const row = h('button', { type: 'button', class: 'on-row', role: 'option', 'aria-selected': 'false' }, mark(f.app), h('span', { class: 'on-name' }, f.name), h('span', { class: 'on-dim' }, when(f.modified)), h('span', { class: 'on-dim' }, size(f.size)));
          row.addEventListener('click', () => {
            const on = !picked.has(f.path);
            if (!multiple) {
              picked.clear();
              list.querySelectorAll('[aria-selected="true"]').forEach((e) => e.setAttribute('aria-selected', 'false'));
            }
            if (on || !multiple) picked.add(f.path); else picked.delete(f.path);
            row.setAttribute('aria-selected', String(picked.has(f.path)));
            go.disabled = !picked.size;
          });
          row.addEventListener('dblclick', () => done([f.path]));
          list.append(row);
        }
        next = said.next;
        if (next) list.append(button(t('common.more-files'), () => show(query, next), { class: 'on-button on-more' }));
        if (!list.children.length) list.append(h('p', { class: 'on-none' }, t('common.no-files-here')));
      };
      let late = null;
      const find = h('input', { type: 'search', class: 'on-input', placeholder: t('common.search-my-files'), 'aria-label': t('common.search-my-files'), onInput: () => { clearTimeout(late); late = setTimeout(() => show(find.value.trim()), 200); } });
      show('');
      return [find, list, foot(go)];
    },
  });
}

/** The file of just this name in My files, or null. */
export async function named(name) {
  let after = null;
  do {
    const said = await askJson(`api/files?q=${encodeURIComponent(name)}${after ? `&after=${encodeURIComponent(after)}` : ''}`);
    const found = said.files.find((f) => f.name.toLowerCase() === name.toLowerCase());
    if (found) return found;
    after = said.next;
  } while (after);
  return null;
}

/** A path to save at: a new name in My files, or the file there of that name once the person says to replace it. */
export function saveDialog({ title, filters, defaultPath } = {}) {
  const kinds = (filters || []).filter((f) => f.extensions?.length && !f.extensions.includes('*'));
  const first = nameOf(defaultPath) || t('common.untitled');
  const base = (name) => name.replace(/\.[^.]+$/, '');
  return dialog({
    title: title || t('common.save-as'),
    className: 'save',
    body: (done) => {
      const kind = h('select', { class: 'on-input', 'aria-label': t('common.file-type') }, ...kinds.map((f, i) => h('option', { value: String(i), selected: f.extensions.includes(extOf(first)) }, f.name)));
      const name = h('input', { class: 'on-input', value: kinds.length && kinds.some((f) => f.extensions.includes(extOf(first))) ? base(first) : first, 'aria-label': t('common.file-name'), spellcheck: false, maxLength: 200 });
      const said = h('p', { class: 'on-said', role: 'alert' });
      let replace = null;
      const save = button(t('common.save'), () => go(), { primary: true });
      const again = () => { replace = null; said.textContent = ''; save.textContent = t('common.save'); };
      name.addEventListener('input', again);
      kind.addEventListener('change', again);
      const go = async () => {
        if (replace) return done(replace);
        const typed = name.value.trim().replace(/[\\/:*?"<>|\u0000-\u001f]/g, '-').replace(/[. ]+$/, '');
        if (!typed) { said.textContent = t('common.give-file-name'); name.focus(); return undefined; }
        const exts = kinds[Number(kind.value)]?.extensions || [];
        const full = !exts.length || exts.includes(extOf(typed)) ? typed : `${typed}.${exts[0]}`;
        save.disabled = true;
        try {
          const there = await named(full);
          if (!there) return done(`/new/${full}`);
          if (there.readOnly) { said.textContent = t('common.name-read-only', { name: there.name }); return undefined; }
          replace = there.path;
          said.textContent = t('common.name-already-files', { name: there.name });
          save.textContent = t('common.replace');
        } catch (err) {
          said.textContent = err.message;
        } finally {
          save.disabled = false;
        }
        return undefined;
      };
      name.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); });
      queueMicrotask(() => { name.focus(); name.select(); });
      return [
        h('label', { class: 'on-field' }, h('span', {}, t('common.file-name')), name),
        kinds.length ? h('label', { class: 'on-field' }, h('span', {}, t('common.file-type')), kind) : null,
        h('p', { class: 'on-dim' }, t('common.saved-files')),
        said,
        h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), button(t('common.cancel'), () => done(null)), save),
      ].filter(Boolean);
    },
  });
}

/** A question with its buttons: `{ response, checked }`, as the desktop's message box answers. */
export function messageDialog({ message = '', detail = '', buttons, defaultId = 0, cancelId } = {}) {
  const labels = buttons?.length ? buttons : [t('common.ok')];
  const none = { response: cancelId ?? labels.length - 1, checked: false };
  return dialog({
    title: message,
    cancelled: none,
    className: 'ask',
    body: (done) => {
      const row = labels.map((label, i) => button(label, () => done({ response: i, checked: false }), { primary: i === defaultId }));
      queueMicrotask(() => row[defaultId]?.focus());
      return [detail ? h('p', { class: 'on-detail' }, detail) : null, h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), ...row)].filter(Boolean);
    },
  });
}

export const aboutDialog = (version) => dialog({
  title: 'Rutba Office', // words-ok: the suite's own name
  className: 'ask',
  body: (done) => [
    h('p', { class: 'on-detail' }, t('common.version-version-running', { version })),
    h('p', {}, h('a', { class: 'on-link', href: 'source', target: '_blank' }, t('common.source-code-licence'))),
    h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), button(t('common.close'), () => done(null), { primary: true })),
  ],
});

/** A new tab, or a line with a link to it when the browser did not let one be opened. */
export function openTab(href, name) {
  const tab = window.open(href, '_blank');
  if (tab) {
    tab.opener = null;
    return true;
  }
  bar('tab', t('common.browser-stopped-new'), [{ label: t('common.open'), href }]);
  return false;
}
