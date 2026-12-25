// Choosing a file, naming one and asking a question, in the page: what the
// desktop leaves to the system's own windows.

import { t } from '@rutba/office-ui/messages';
import { APPS } from '../src/policy.js';
import { bar, dialog, h, mark, size, when } from './dom.js';
import { about, driveList, searchBox, tidyName } from './drive.js';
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
  // A browser has no folder of the computer to write in, so it is a folder of My files.
  if (directory) {
    const to = await folderDialog({ title: title || t('mail.archive.choose-a-folder'), label: t('studio.bottom-bar.choose'), run: (folder) => folder });
    return to ? [`/new/${to.id}`] : [];
  }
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

      const picked = new Set();
      const go = button(t('common.open'), () => done([...picked]), { primary: true, disabled: true });
      const view = driveList({
        role: 'listbox',
        'aria-label': t('common.my-files'),
        'aria-multiselectable': multiple ? 'true' : undefined,
        shown: () => { picked.clear(); go.disabled = true; },
        rowOf: (f) => {
          if (f.kind === 'folder') return folderRow(f, () => { find.clear(); view.go({ folder: f.id }); });
          if (!documents.includes(extOf(f.name))) return null;
          const row = h('button', { type: 'button', class: 'on-row', role: 'option', 'aria-selected': 'false' }, mark(f.app), h('span', { class: 'on-name' }, f.name), h('span', { class: 'on-dim' }, when(f.modified)), h('span', { class: 'on-dim' }, size(f.size)));
          row.addEventListener('click', () => {
            const on = !picked.has(f.path);
            if (!multiple) {
              picked.clear();
              view.list.querySelectorAll('[aria-selected="true"]').forEach((e) => e.setAttribute('aria-selected', 'false'));
            }
            if (on || !multiple) picked.add(f.path); else picked.delete(f.path);
            row.setAttribute('aria-selected', String(picked.has(f.path)));
            go.disabled = !picked.size;
          });
          row.addEventListener('dblclick', () => done([f.path]));
          return row;
        },
      });
      const find = searchBox(view);
      view.go(startPlace());
      return [places(view, find, { recent: true }), view.trail, view.list, foot(go)];
    },
  });
}

/** Where Save As starts when the document has no place yet: the folder the start page made it from. */
let lastPlace = null;
const startPlace = () => {
  const folder = new URLSearchParams(window.location.search).get('folder');
  return lastPlace || (folder ? { folder } : {});
};

const folderRow = (f, run) => h('button', { type: 'button', class: 'on-row', 'data-folder': f.id, onClick: run }, mark('folder'), h('span', { class: 'on-name' }, f.name), h('span', { class: 'on-dim' }, t('common.folder')));

/** The ways into the drive that this drive has, and its search, over the list in a dialog. */
function places(view, find, { recent = false } = {}) {
  const at = (label, place) => button(label, () => { find?.clear(); view.go(place); });
  const row = h('div', { class: 'on-foot' }, at(t('common.my-files'), {}), recent ? at(t('common.recent'), { in: 'recent' }) : null);
  about().then(({ drive }) => {
    if (drive.shared) row.append(at(t('common.shared-with-me'), { in: 'shared' }));
    if (drive.find && find) row.append(h('span', { class: 'on-gap' }), find);
  }, () => {});
  return row;
}

/** One name asked for. `run(name)` does the work, and what it refuses is said beside the name. */
export function nameDialog({ title, value = '', action, run }) {
  return dialog({
    title,
    className: 'save',
    body: (done) => {
      const name = h('input', { class: 'on-input', value, 'aria-label': t('common.name'), spellcheck: false, maxLength: 200 });
      const said = h('p', { class: 'on-said', role: 'alert' });
      const save = button(action, () => go(), { primary: true });
      const go = async () => {
        const typed = tidyName(name.value);
        if (!typed) { said.textContent = t('common.give-name-first'); name.focus(); return; }
        if (save.disabled) return;
        save.disabled = true;
        try { done(await run(typed)); } catch (err) { said.textContent = err.message; } finally { save.disabled = false; }
      };
      name.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); });
      queueMicrotask(() => { name.focus(); name.select(); });
      return [name, said, h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), button(t('common.cancel'), () => done(null)), save)];
    },
  });
}

/** Makes a folder in the one given. Answers it, or null. */
export const newFolder = (folder) => nameDialog({ title: t('mail.new-folder'), action: t('common.make-the-folder'), run: (name) => askJson('api/folder', { json: { folder, name } }) });

/** A list of folders to put something in, with a way to make one there. `on(folder)` hears where it is now. */
function folderPane({ on, not = null, files = null }) {
  const view = driveList({
    shown: () => {
      const may = view.folder && view.folder.may !== 'view';
      make.disabled = !may;
      on(may ? view.folder : null);
    },
    none: () => t('common.no-folders'),
    rowOf: (f) => {
      if (f.id === not) return null;
      if (f.kind === 'folder') return folderRow(f, () => view.go({ folder: f.id }));
      return files ? files(f) : null;
    },
  });
  const make = button(t('mail.new-folder-2'), async () => {
    await view.settled();
    if (make.disabled) return;
    const made = await newFolder(view.folder.id);
    if (made) view.go({ folder: made.id });
  }, { disabled: true });
  make.hidden = true;
  about().then(({ drive }) => { make.hidden = !drive.makeFolder; }, () => {});
  return { view, make };
}

/** A folder to move something to. `run(folder)` does it; `not` is the folder being moved, which cannot go into itself. */
export function folderDialog({ title, label = t('common.move-here'), not, run }) {
  return dialog({
    title,
    className: 'open',
    body: (done) => {
      const said = h('p', { class: 'on-said', role: 'alert' });
      let to = null;
      const go = button(label, async () => {
        await view.settled();
        if (go.disabled) return;
        go.disabled = true;
        try { done(await run(to)); } catch (err) { said.textContent = err.message; go.disabled = false; }
      }, { primary: true, disabled: true });
      const { view, make } = folderPane({ not, on: (folder) => { to = folder; said.textContent = ''; go.disabled = !folder; } });
      view.go({});
      return [places(view), view.trail, view.list, said, h('div', { class: 'on-foot' }, make, h('span', { class: 'on-gap' }), button(t('common.cancel'), () => done(null)), go)];
    },
  });
}

/** A path to save at: a new name in a folder of the drive, or the file there of that name once the person says to replace it. */
export function saveDialog({ title, filters, defaultPath } = {}) {
  const kinds = (filters || []).filter((f) => f.extensions?.length && !f.extensions.includes('*'));
  const first = nameOf(defaultPath) || t('common.untitled');
  const base = (name) => name.replace(/\.[^.]+$/, '');
  const fits = (name, i) => !kinds.length || kinds[i].extensions.includes(extOf(name));
  return dialog({
    title: title || t('common.save-as'),
    className: 'open',
    body: (done) => {
      const kind = h('select', { class: 'on-input', 'aria-label': t('common.file-type') }, ...kinds.map((f, i) => h('option', { value: String(i), selected: f.extensions.includes(extOf(first)) }, f.name)));
      const name = h('input', { class: 'on-input', value: kinds.length && kinds.some((f) => f.extensions.includes(extOf(first))) ? base(first) : first, 'aria-label': t('common.file-name'), spellcheck: false, maxLength: 200 });
      const said = h('p', { class: 'on-said', role: 'alert' });
      let replace = null;
      let to = null;
      let asking = false;
      const save = button(t('common.save'), () => go(), { primary: true, disabled: true });
      const again = () => { replace = null; said.textContent = ''; save.textContent = t('common.save'); };
      const { view, make } = folderPane({
        on: (folder) => {
          again();
          to = folder;
          save.disabled = !folder;
          if (view.folder && !folder) said.textContent = t('common.folder-read-only');
        },
        // The files of this kind that are there: a click takes the name.
        files: (f) => (fits(f.name, Number(kind.value) || 0) ? h('button', { type: 'button', class: 'on-row', onClick: () => { name.value = kinds.length ? base(f.name) : f.name; again(); name.focus(); } }, mark(f.app), h('span', { class: 'on-name' }, f.name), h('span', { class: 'on-dim' }, when(f.modified))) : null),
      });
      name.addEventListener('input', again);
      kind.addEventListener('change', () => { again(); view.go(view.place); });
      const go = async () => {
        if (asking) return;
        asking = true;
        // Enter is often pressed before the folder is there: it waits for it.
        await view.settled();
        asking = false;
        if (!to) return;
        const at = to;
        const finish = (path) => { lastPlace = { folder: at.id }; done(path); };
        if (replace) { finish(replace); return; }
        const typed = tidyName(name.value);
        if (!typed) { said.textContent = t('common.give-file-name'); name.focus(); return; }
        const exts = kinds[Number(kind.value)]?.extensions || [];
        const full = !exts.length || exts.includes(extOf(typed)) ? typed : `${typed}.${exts[0]}`;
        asking = true;
        save.disabled = true;
        try {
          const { node } = await askJson(`api/named?${new URLSearchParams({ folder: at.id, name: full })}`);
          // What was typed or chosen while the server was asked is what counts now.
          if (to !== at) return;
          if (!node) finish(`/new/${at.id}/${full}`);
          else if (node.kind === 'folder') said.textContent = t('common.already-folder-called', { name: node.name });
          else if (node.may === 'view') said.textContent = t('common.name-read-only', { name: node.name });
          else {
            replace = node.path;
            said.textContent = t('common.already-file-called', { name: node.name });
            save.textContent = t('common.replace');
          }
        } catch (err) {
          said.textContent = err.message;
        } finally {
          asking = false;
          save.disabled = !to;
        }
      };
      name.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); });
      queueMicrotask(() => { name.focus(); name.select(); });
      view.go(/^\/(f|v|new)\//.test(defaultPath || '') ? { beside: defaultPath } : startPlace());
      return [
        h('label', { class: 'on-field' }, h('span', {}, t('common.file-name')), name),
        kinds.length ? h('label', { class: 'on-field' }, h('span', {}, t('common.file-type')), kind) : null,
        places(view),
        view.trail,
        view.list,
        said,
        h('div', { class: 'on-foot' }, make, h('span', { class: 'on-gap' }), button(t('common.cancel'), () => done(null)), save),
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
