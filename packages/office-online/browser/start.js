// The first page: the apps offered, the person's files, and any work that was
// not saved.

import { t } from '@rutba/office-ui/messages';
import { messageDialog } from './dialogs.js';
import { bar, dialog, h, mark, size, when } from './dom.js';
import { askJson, sendFile } from './line.js';

const root = document.getElementById('root');
const dark = window.matchMedia('(prefers-color-scheme: dark)');
const paint = () => { document.documentElement.dataset.theme = dark.matches ? 'dark' : 'light'; };
dark.addEventListener('change', paint);
paint();
const edit = (app, more = {}) => `edit?${new URLSearchParams({ app, ...more })}`;
const download = (path) => `api/download?file=${encodeURIComponent(path)}`;
const failed = (err) => bar('note', err.message);

const versions = async (f) => {
  const said = await askJson(`api/versions?file=${encodeURIComponent(f.path)}`);
  await dialog({
    title: t('common.versions-of-name', { name: f.name }),
    className: 'open',
    body: (done) => [
      h('div', { class: 'on-list' }, said.versions.map((v) => h('div', { class: 'on-row' },
        v.current ? h('span', { class: 'on-name' }, when(v.at)) : h('a', { class: 'on-name', href: edit(f.app, { file: v.path }), target: '_blank' }, when(v.at)),
        h('span', { class: 'on-dim' }, v.current ? t('common.now') : v.by?.name || v.by || ''),
        h('span', { class: 'on-dim' }, size(v.size)),
        h('a', { class: 'on-link', href: download(v.path), download: '' }, t('common.download'))))),
      h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), h('button', { type: 'button', class: 'on-button primary', onClick: () => done(null) }, t('common.close'))),
    ],
  });
};

function page(start) {
  const list = h('div', { class: 'on-files' });
  const more = h('div', { class: 'on-foot' });
  let asked = 0;
  const show = async (query, after = null) => {
    const mine = ++asked;
    try {
      const said = await askJson(`api/files?q=${encodeURIComponent(query)}${after ? `&after=${encodeURIComponent(after)}` : ''}`);
      if (mine !== asked) return;
      if (!after) list.replaceChildren();
      const may = new Set(start.apps.filter((a) => a.may).map((a) => a.id));
      list.append(...said.files.map((f) => h('div', { class: 'on-row', 'data-path': f.path }, mark(f.app),
        may.has(f.app) ? h('a', { class: 'on-name', href: edit(f.app, { file: f.path }), target: '_blank' }, f.name) : h('span', { class: 'on-name' }, f.name),
        h('span', { class: 'on-dim' }, f.readOnly ? t('common.read-only-2') : ''),
        h('span', { class: 'on-dim' }, when(f.modified)), h('span', { class: 'on-dim' }, size(f.size)),
        h('button', { type: 'button', class: 'on-link', onClick: () => versions(f).catch(failed) }, t('common.versions')),
        h('a', { class: 'on-link', href: download(f.path), download: '' }, t('common.download')))));
      if (!list.children.length) list.append(h('p', { class: 'on-none' }, query ? t('common.no-files-match') : t('common.no-files-yet')));
      more.replaceChildren(...(said.next ? [h('button', { type: 'button', class: 'on-button', onClick: () => show(query, said.next) }, t('common.more-files'))] : []));
    } catch (err) {
      if (mine === asked) list.replaceChildren(h('p', { class: 'on-none' }, err.message));
    }
  };
  let late = null;
  const find = h('input', { type: 'search', class: 'on-input', placeholder: t('common.search-my-files'), 'aria-label': t('common.search-my-files'), onInput: () => { clearTimeout(late); late = setTimeout(() => show(find.value.trim()), 200); } });

  const add = async (files) => {
    for (const f of files) {
      try { await sendFile(f, { most: start.limits.file }); } catch (err) { bar('note', `${f.name}: ${err.message}`); }
    }
    show(find.value.trim());
  };
  const pick = h('input', { type: 'file', multiple: true, hidden: true, onChange: () => add([...pick.files]).then(() => { pick.value = ''; }) });
  document.addEventListener('dragover', (e) => e.preventDefault());
  document.addEventListener('drop', (e) => { e.preventDefault(); if (e.dataTransfer?.files.length) add([...e.dataTransfer.files]); });

  const kept = h('section', { hidden: !start.recovery.length });
  kept.append(h('h2', {}, t('common.work-not-saved')), h('div', { class: 'on-files' }, start.recovery.map((r) => {
    const row = h('div', { class: 'on-row' }, mark(r.app), h('span', { class: 'on-name' }, r.name || t('common.untitled')), h('span', { class: 'on-dim' }, when(r.at)),
      h('a', { class: 'on-link', href: edit(r.app, { recover: r.file }), target: '_blank' }, t('common.open-the-copy')),
      h('button', { type: 'button', class: 'on-link', onClick: async () => {
        const { response } = await messageDialog({ message: t('common.discard-this-copy'), detail: t('common.not-saved-lost'), buttons: [t('common.discard-it'), t('common.cancel')], defaultId: 1, cancelId: 1 });
        if (response !== 0) return;
        await askJson('api/discard', { json: { file: r.file } }).then(() => { row.remove(); kept.hidden = !kept.querySelector('.on-row'); }, failed);
      } }, t('common.discard-it')));
    return row;
  })));

  root.replaceChildren(h('main', { class: 'on-start' },
    h('header', {}, h('h1', {}, 'Rutba Office'), h('span', { class: 'on-gap' }), h('span', { class: 'on-dim' }, start.person.name || '')),
    start.development ? h('p', { class: 'on-dev' }, t('common.development-server-no')) : null,
    h('section', { class: 'on-apps' }, start.apps.map((a) => h('div', { class: `on-app ${a.id}` }, mark(a.id), h('strong', {}, a.name),
      a.may ? h('a', { class: 'on-button primary', href: edit(a.id), target: '_blank' }, t('common.new')) : h('span', { class: 'on-dim' }, a.message || t('common.not-available'))))),
    kept,
    h('section', {}, h('div', { class: 'on-head' }, h('h2', {}, t('common.my-files')), h('span', { class: 'on-gap' }), find, h('button', { type: 'button', class: 'on-button', onClick: () => pick.click() }, t('common.add-computer')), pick), list, more),
    h('footer', {}, h('span', {}, t('common.rutba-office-version', { version: start.version })), h('a', { class: 'on-link', href: 'source' }, t('common.source-code-licence')))));
  show('');
  // Another tab may have saved, or closed with work not saved.
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') show(find.value.trim()); });
}

try {
  page(await askJson('api/start'));
} catch (err) {
  root.replaceChildren(h('main', { class: 'on-stop' }, h('h1', {}, 'Rutba Office'), h('p', {}, err.message)));
}
