// The first page: the apps offered, the person's drive, and any work that was
// not saved. Where in the drive it is goes in the address after the #, so the
// browser's Back and Forward work and a folder can be kept as a bookmark.

import { t } from '@rutba/office-ui/messages';
import { folderDialog, messageDialog, nameDialog, newFolder } from './dialogs.js';
import { bar, dialog, h, mark, menu, size, when } from './dom.js';
import { about, driveList, searchBox } from './drive.js';
import { askJson, sendFile } from './line.js';
import { sweepScratch } from './scratch.js';
import { invitation, leaving, sharing } from './sharing.js';

// An invitation is taken out of the address at once, so that it is in nobody's view, and kept with the page until it is answered.
const joined = /\/join\/([\w-]+)$/.exec(window.location.pathname);
if (joined) window.history.replaceState({ join: joined[1] }, '', '../');

const root = document.getElementById('root');
const dark = window.matchMedia('(prefers-color-scheme: dark)');
const paint = () => { document.documentElement.dataset.theme = dark.matches ? 'dark' : 'light'; };
dark.addEventListener('change', paint);
paint();
const edit = (app, more = {}) => `edit?${new URLSearchParams({ app, ...more })}`;
const download = (path) => `api/download?file=${encodeURIComponent(path)}`;
const failed = (err) => bar('note', err.message);
const post = (at, json) => askJson(`api/${at}`, { json });
const hashOf = (place) => `#${new URLSearchParams(place)}`;
const placeNow = () => {
  const said = new URLSearchParams(window.location.hash.slice(1));
  const [key] = ['folder', 'in'].filter((k) => said.get(k));
  return key ? { [key]: said.get(key) } : {};
};

/** The versions kept of a file. `changed` hears that an older one was made the newest. */
const versions = async (f, changed) => {
  const said = await askJson(`api/versions?file=${encodeURIComponent(f.path)}`);
  const refused = h('p', { class: 'on-said', role: 'alert' });
  await dialog({
    title: t('common.versions-of-name', { name: f.name }),
    className: 'open',
    body: (done) => [
      h('div', { class: 'on-list' }, said.versions.map((v) => h('div', { class: 'on-row' },
        v.current ? h('span', { class: 'on-name' }, when(v.at)) : h('a', { class: 'on-name', href: edit(f.app, { file: v.path }), target: '_blank' }, when(v.at)),
        h('span', { class: 'on-dim' }, v.current ? t('common.now') : v.by || ''),
        h('span', { class: 'on-dim' }, size(v.size)),
        v.current || f.may === 'view' ? null : h('button', { type: 'button', class: 'on-link', onClick: () => post('version', { file: v.path }).then(() => { done(null); changed(); }, (err) => { refused.textContent = err.message; }) }, t('common.make-newest')),
        h('a', { class: 'on-link', href: download(v.path), download: '' }, t('common.download'))))),
      refused,
      h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), h('button', { type: 'button', class: 'on-button primary', onClick: () => done(null) }, t('common.close'))),
    ],
  });
};

function page(start) {
  const { drive, top } = start;
  const may = new Set(start.apps.filter((a) => a.may).map((a) => a.id));
  const again = () => { view.go(view.place); space(); };
  const act = (at, json) => post(at, json).then(again, failed);

  /** What can be done with a file or folder, as far as this drive and this person's rights to it go. */
  const actions = (f) => {
    if (f.id === top.id) return [];
    const mine = drive.sharing && f.may === 'own' && [t('common.share-2'), () => sharing(f).then(again)];
    // What is in a shared folder is left with the folder. The list of what is shared has the things themselves.
    const leave = drive.sharing && f.may !== 'own' && view.place.in === 'shared' && [t('common.leave'), () => leaving(f).then((done) => done && again(), failed)];
    if (f.may === 'view') return [leave].filter(Boolean);
    return [
      mine,
      drive.rename && [t('common.rename-2'), () => {
        const ending = f.kind === 'folder' ? '' : /\.[^.]+$/.exec(f.name)?.[0] || '';
        return nameDialog({ title: t('common.rename'), value: f.name.slice(0, f.name.length - ending.length), action: t('common.rename'), run: (name) => post('rename', { id: f.id, name: name + ending }) }).then((done) => done && again());
      }],
      drive.move && !f.shared && [t('common.move-2'), () => folderDialog({ title: t('common.move-name', { name: f.name }), not: f.id, run: (to) => post('move', { id: f.id, folder: to.id }) }).then((done) => done && again())],
      drive.trash && !f.shared && [t('pictures.move-to-trash'), () => act('trash', { id: f.id })],
      leave,
    ].filter(Boolean);
  };

  const forGood = async (f) => {
    const { response } = await messageDialog({ message: t('common.delete-name-good', { name: f.name }), detail: t('common.cannot-brought-back'), buttons: [t('common.delete-for-good'), t('common.cancel')], defaultId: 1, cancelId: 1 });
    if (response === 0) await act('purge', { id: f.id });
  };

  const view = driveList({
    className: 'on-files',
    to: (place) => { window.location.hash = hashOf(place); },
    none: (place) => (place.q ? t('common.no-files-match') : place.in === 'trash' ? t('common.trash-empty') : t('common.no-files-yet')),
    shown: () => {
      const { place, folder } = view;
      if (!place.q) find.clear();
      for (const el of tabs.children) {
        if (el.dataset.in === (place.in || (place.q ? '' : 'mine'))) el.setAttribute('aria-current', 'page'); else el.removeAttribute('aria-current');
      }
      const here = Boolean(folder && folder.may !== 'view');
      make.hidden = !drive.makeFolder || !here;
      upload.hidden = !here;
      // A new document made while a folder is shown is meant for it.
      for (const el of document.querySelectorAll('.on-app a')) el.href = edit(el.dataset.app, here && folder.id !== top.id ? { folder: folder.id } : {});
    },
    rowOf: (f) => {
      const trashed = view.place.in === 'trash';
      const at = f.kind === 'folder' ? hashOf({ folder: f.id }) : may.has(f.app) ? edit(f.app, { file: f.path }) : null;
      const more = trashed ? [] : actions(f);
      return h('div', { class: 'on-row', 'data-id': f.id, 'data-path': f.path }, mark(f.kind === 'folder' ? 'folder' : f.app),
        at && !trashed ? h('a', { class: 'on-name', href: at, target: f.kind === 'folder' ? undefined : '_blank' }, f.name) : h('span', { class: 'on-name' }, f.name),
        h('span', { class: 'on-dim' }, f.may === 'view' ? t('common.read-only-2') : ''),
        f.shared ? h('span', { class: 'on-dim' }, f.may !== 'own' && f.owner ? f.owner : t('common.shared')) : null,
        h('span', { class: 'on-dim' }, when(f.at || f.modified)), h('span', { class: 'on-dim' }, f.kind === 'folder' ? t('common.folder') : size(f.size)),
        trashed ? [
          h('button', { type: 'button', class: 'on-link', onClick: () => act('restore', { id: f.id }) }, t('ui.restore')),
          h('button', { type: 'button', class: 'on-link', onClick: () => forGood(f) }, t('common.delete-for-good')),
        ] : f.kind === 'folder' ? null : [
          h('button', { type: 'button', class: 'on-link', onClick: () => versions(f, again).catch(failed) }, t('common.versions')),
          h('a', { class: 'on-link', href: download(f.path), download: '' }, t('common.download')),
        ],
        more.length ? menu(t('broadcast.live-dialog.more-for-name', { name: f.name }), more) : null);
    },
  });

  const find = searchBox(view);
  find.hidden = !drive.find;
  const tab = (key, label, place) => h('a', { class: 'on-tab', 'data-in': key, href: hashOf(place) }, label);
  const tabs = h('nav', { class: 'on-tabs', 'aria-label': t('common.my-files') },
    tab('mine', t('common.my-files'), {}), tab('recent', t('common.recent'), { in: 'recent' }),
    drive.shared ? tab('shared', t('common.shared-with-me'), { in: 'shared' }) : null,
    drive.trash ? tab('trash', t('common.trash-can'), { in: 'trash' }) : null);
  // The place already in the address: a search is left, and the list read again.
  tabs.addEventListener('click', (e) => { if (e.target.hash !== undefined && e.target.href === window.location.href) view.go(placeNow()); });
  window.addEventListener('hashchange', () => view.go(placeNow()));

  const used = h('span', { class: 'on-dim' });
  const space = async () => {
    if (!drive.quota) return;
    try {
      const said = await askJson('api/space');
      used.textContent = said.total ? t('common.used-total-used', { used: size(said.used), total: size(said.total) }) : t('common.used-used', { used: size(said.used) });
    } catch { used.textContent = ''; }
  };

  const add = async (files) => {
    const folder = view.folder && view.folder.may !== 'view' ? view.folder.id : null;
    for (const f of files) {
      try { await sendFile(f, { folder, most: start.limits.file }); } catch (err) { bar('note', `${f.name}: ${err.message}`); }
    }
    again();
  };
  const pick = h('input', { type: 'file', multiple: true, hidden: true, onChange: () => add([...pick.files]).then(() => { pick.value = ''; }) });
  const upload = h('button', { type: 'button', class: 'on-button', onClick: () => pick.click() }, t('common.add-computer'));
  const make = h('button', { type: 'button', class: 'on-button', onClick: () => newFolder(view.folder.id).then((made) => made && again()) }, t('mail.new-folder-2'));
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

  const signOut = async () => {
    try { window.location.assign((await askJson(start.signOut, { json: {} })).go); } catch (err) { failed(err); }
  };

  root.replaceChildren(h('main', { class: 'on-start' },
    h('header', {}, h('h1', {}, 'Rutba Office'), h('span', { class: 'on-gap' }), h('span', { class: 'on-dim on-person' }, start.person.name || ''),
      start.signOut ? h('button', { type: 'button', class: 'on-link', onClick: signOut }, t('common.sign-out')) : null),
    start.development ? h('p', { class: 'on-dev' }, t('common.development-server-no')) : null,
    h('section', { class: 'on-apps' }, start.apps.map((a) => h('div', { class: `on-app ${a.id}` }, mark(a.id), h('strong', {}, a.name),
      a.may ? h('a', { class: 'on-button primary', 'data-app': a.id, href: edit(a.id), target: '_blank' }, t('common.new')) : h('span', { class: 'on-dim' }, a.message || t('common.not-available'))))),
    kept,
    h('section', {}, h('div', { class: 'on-head' }, tabs, h('span', { class: 'on-gap' }), find, make, upload, pick), view.trail, view.list, used),
    h('footer', {}, h('span', {}, t('common.rutba-office-version', { version: start.version })), h('a', { class: 'on-link', href: 'source' }, t('common.source-code-licence')))));
  view.go(placeNow());
  space();
  const { join } = window.history.state || {};
  if (join && drive.sharing) {
    invitation(join).then((got) => {
      window.history.replaceState(null, '', window.location.href);
      if (got) window.location.hash = got.kind === 'folder' ? hashOf({ folder: got.id }) : hashOf({ in: 'shared' });
    });
  }
  // Another tab may have saved, or closed with work not saved.
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && !document.querySelector('.on-dialog, .on-menu')) again(); });
}

sweepScratch().catch(() => {});
try {
  page(await about());
} catch (err) {
  root.replaceChildren(h('main', { class: 'on-stop' }, h('h1', {}, 'Rutba Office'), h('p', {}, err.message)));
}
