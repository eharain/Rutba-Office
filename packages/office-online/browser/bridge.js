// The window's shell in a browser tab.
//
// On the desktop preload.js puts `rutbaOffice` in the window before the
// program starts. Here this script does: it opens a window on the server, is
// told which calls it may make, makes one function for each, and only then
// brings in the program, the same app.js the desktop runs.

import { t } from '@rutba/office-ui/messages';
import { nameOf } from './dialogs.js';
import { bar, h, unbar } from './dom.js';
import { Line, ask, askJson, sendFile } from './line.js';
import { holdLocal, isLocal, keptLocal } from './local.js';
import { pageCalls, showPrint } from './page.js';

const query = new URLSearchParams(window.location.search);
const app = query.get('app') || '';
const file = query.get('file') || null;

/** Nothing to edit here: said in the page, with the way back to the files. */
function stopped(err) {
  if (err.code === 'sign-in') {
    window.location.replace('./');
    return;
  }
  document.getElementById('root').replaceChildren(h('main', { class: 'on-stop' }, h('h1', {}, 'Rutba Office'), h('p', {}, err.message), h('a', { class: 'on-link', href: './' }, t('common.my-files'))));
}

/** The address as it should be loaded again: this file, and nothing of how the window first came to be. */
function nowAt(path) {
  const at = new URL(window.location.href);
  at.search = '';
  at.searchParams.set('app', app);
  at.searchParams.set('file', path);
  for (const k of ['lang', 'digits']) if (query.has(k)) at.searchParams.set(k, query.get(k));
  window.history.replaceState(null, '', at);
}

function open(made) {
  const listeners = new Map();
  const office = {
    version: made.version,
    apps: new Set(made.contract.packs.map((p) => p.id)),
    unsaved: { dirty: false },
    over: false,
    emit: (event, data) => { for (const f of [...(listeners.get(event) || [])]) f(data); },
    keep: (at) => keptLocal(at, (f) => sendFile(f, { window: made.id, most: made.limits.file })),
    closed: () => { office.over = true; return ask('api/window/close', { json: {}, window: made.id }); },
  };

  /** Load the page again without the browser asking: the copy the server kept is offered as it opens. */
  const again = () => {
    office.unsaved = { dirty: false };
    window.location.reload();
  };
  const files = { label: t('common.my-files'), href: './' };
  const reload = { label: t('common.load-again'), run: again };
  // A document never saved has no address to load again: its copy is on the page of files.
  const back = () => (new URLSearchParams(window.location.search).has('file') ? [reload, files] : [files]);

  const heard = {
    'online:lease-lost': ({ name, may }) => bar('lease', may === false ? t('common.may-no-longer', { name }) : t('common.name-may-now', { name }), [], { closes: false }),
    'online:engine-stopped': () => bar('stopped', t('common.document-closed-server'), back(), { closes: false }),
    'online:barred': ({ message }) => bar('barred', message, [files], { closes: false }),
    'online:allowed': () => unbar('barred'),
  };
  const line = new Line({
    id: made.id,
    limits: made.limits,
    said: (event, data) => (heard[event] ? heard[event](data) : office.emit(event, data)),
    state: (how, err) => {
      if (office.over) return;
      // One of them at a time, and neither once the server answers. Signing in is done in another tab: this one holds the work.
      unbar('line');
      unbar('sign-in');
      if (how === 'lost') bar('line', t('common.no-connection-server'), [], { closes: false });
      if (how === 'sign-in') bar('sign-in', err.message, [{ label: t('common.sign-in'), href: './' }], { closes: false });
      if (how === 'gone') bar('gone', t('common.server-closed-window'), back(), { closes: false });
    },
  });

  /** A file of the person's own goes up before a call names it: into My files to be opened, lent for anything else. */
  const sent = async (group, name, payload) => {
    if (!Object.values(payload || {}).some(isLocal)) return payload;
    const out = { ...payload };
    for (const [k, v] of Object.entries(out)) {
      if (!isLocal(v)) continue;
      const keeps = group === 'app' || name === 'open';
      out[k] = (keeps ? await office.keep(v) : await keptLocal(v, (f) => sendFile(f, { window: made.id, lent: true, most: made.limits.file }))).path;
    }
    return out;
  };

  /** What the page does with an answer on its way to the window. */
  const after = async (group, name, payload, answer) => {
    if (answer?.print) {
      await showPrint(answer.print, answer.as);
      // No file was made here, so the window is not told that one was.
      if (name === 'pdf') throw Object.assign(new Error(t('common.choose-save-pdf')), { name: 'OfficeError', code: 'print-window' });
      return { ok: true };
    }
    if ((name === 'export' || name === 'pdf') && typeof answer?.path === 'string') {
      bar('made', t('common.name-files', { name: nameOf(answer.path) }), [{ label: t('common.download'), href: `api/download?file=${encodeURIComponent(answer.path)}`, download: true }]);
    }
    if (group === 'doc' && name === 'save' && answer?.path?.startsWith('/f/')) nowAt(answer.path);
    return answer;
  };

  const here = pageCalls(office);
  const bridge = {
    __contract: made.contract,
    __words: () => null,
    boot: () => ({ app, file, platform: 'web', arch: '', versions: { office: made.version } }),
    pathOf: holdLocal,
    on: (event, handler) => {
      if (!listeners.has(event)) listeners.set(event, new Set());
      listeners.get(event).add(handler);
      return () => listeners.get(event).delete(handler);
    },
  };
  for (const [group, names] of Object.entries(made.contract.methods)) {
    bridge[group] = Object.fromEntries(names.map((name) => [name, here[group]?.[name]
      ? async (payload) => here[group][name](payload ?? {})
      : async (payload) => after(group, name, payload, await line.call(group, name, await sent(group, name, payload)))]));
  }
  globalThis.rutbaOffice = bridge;

  // A button may start a call and not wait for its answer: a refusal would be lost, and the button seem broken.
  window.addEventListener('unhandledrejection', (e) => {
    if (e.reason?.code !== 'desktop-only') return;
    e.preventDefault();
    bar('note', e.reason.message);
  });
  document.addEventListener('fullscreenchange', async () => office.emit('win:state', await here.win.state()));
  window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', (e) => office.emit('theme:changed', { dark: e.matches }));
  window.addEventListener('beforeunload', (e) => { if (office.unsaved.dirty) e.preventDefault(); });
  window.addEventListener('pagehide', () => {
    if (office.over) return;
    office.over = true;
    // The page is going: this one request is let finish after it. What was not saved is kept.
    ask('api/window/leave', { json: {}, window: made.id, keepalive: true }).catch(() => {});
  });
  window.addEventListener('pageshow', (e) => { if (e.persisted) window.location.reload(); });
  line.listen();

  if (made.kept) {
    bar('kept', t('common.later-copy-name', { name: made.kept.name }), [
      { label: t('common.open-the-copy'), run: () => { office.unsaved = { dirty: false }; window.location.replace(`edit?app=${encodeURIComponent(app)}&recover=${encodeURIComponent(made.kept.file)}`); } },
      { label: t('common.discard-it'), run: (gone) => bridge.doc.discardRecovery({ file: made.kept.file }).then(gone, (err) => bar('kept', err.message)) },
    ]);
  }
}

try {
  open(await askJson('api/window', { json: { app, file } }));
  // Beside the page, where the program's own parts look for each other.
  await import(new URL('app.js', document.baseURI).href);
} catch (err) {
  stopped(err);
}
