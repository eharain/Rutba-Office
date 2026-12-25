// The window's shell in a browser tab.
//
// On the desktop preload.js puts `rutbaOffice` in the window before the
// program starts. Here this script does: it opens a window on the server, is
// told which calls it may make, makes one function for each, and only then
// brings in the program, the same app.js the desktop runs.

import { t } from '@rutba/office-ui/messages';
import { nameOf } from './dialogs.js';
import { bar, h, unbar } from './dom.js';
import { Line, ask, askJson, fits, sendFile } from './line.js';
import { holdLocal, isLocal, keptLocal, localFile } from './local.js';
import { blobOf, pageCalls, showPrint } from './page.js';
import { pdfPage } from './pdf.js';
import { sweepScratch } from './scratch.js';

const query = new URLSearchParams(window.location.search);
const app = query.get('app') || '';
const file = query.get('file') || null;
/** The page of another program this window was opened from, when the server's settings name its site. The address bar is not asked: only the server knows. */
const cameFrom = document.querySelector('meta[name="office-back"]')?.content || null;
const ONCE = 'rutba-office-sign-in';

/** Nothing to edit here: said in the page, with the way back to the files. */
function stopped(err) {
  // The server sends a page that is loaded to the sign-in, and from there back to the same file. Once: it may go on saying no.
  if (err.code === 'sign-in' && !sessionStorage.getItem(ONCE)) {
    sessionStorage.setItem(ONCE, '1');
    window.location.reload();
    return;
  }
  sessionStorage.removeItem(ONCE);
  document.getElementById('root').replaceChildren(h('main', { class: 'on-stop' }, h('h1', {}, 'Rutba Office'), h('p', {}, err.message),
    h('p', {}, h('a', { class: 'on-link', href: './' }, t('common.my-files'))), cameFrom ? h('p', {}, h('a', { class: 'on-link', href: cameFrom }, t('common.back'))) : null));
}

/** The address as it should be loaded again: this file, and nothing of how the window first came to be. */
function nowAt(path) {
  const at = new URL(window.location.href);
  at.search = '';
  at.searchParams.set('app', app);
  at.searchParams.set('file', path);
  for (const k of ['lang', 'digits', 'back']) if (query.has(k)) at.searchParams.set(k, query.get(k));
  window.history.replaceState(null, '', at);
}

function open(made) {
  const listeners = new Map();
  /** The files that wait to be saved to this computer: what of them only this page has. */
  const waiting = new Set();
  const office = {
    app,
    limits: made.limits,
    version: made.version,
    apps: new Set(made.contract.packs.map((p) => p.id)),
    unsaved: { dirty: false },
    over: false,
    back: cameFrom,
    emit: (event, data) => { for (const f of [...(listeners.get(event) || [])]) f(data); },
    keep: (at) => keptLocal(at, (f) => sendFile(f, { window: made.id, most: made.limits.file })),
    write: (payload) => bridge.fs.write(payload),
    /** A file for the person's own computer goes with the browser's downloads. The line stays, with the file, until it is closed. */
    toComputer: (file_, why, drop) => {
      const href = URL.createObjectURL(file_);
      const row = bar(`computer-${waiting.size + 1}-${Date.now()}`, why
        ? t('common.name-computer-refused', { name: file_.name, why })
        : t('common.name-computer-large', { name: file_.name, most: Math.round(made.limits.file / 1048576) }), [{ label: t('common.download-again'), href, download: file_.name }]);
      waiting.add(row);
      new MutationObserver((_, seen) => {
        if (row.isConnected) return;
        seen.disconnect();
        waiting.delete(row);
        URL.revokeObjectURL(href);
        drop();
      }).observe(row.parentNode, { childList: true });
      row.querySelector('a').click();
    },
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
      const there = keeps ? await office.keep(v) : await keptLocal(v, (f) => sendFile(f, { window: made.id, lent: true, most: made.limits.file }));
      if (keeps) pdfs?.kept(there);
      out[k] = there.path;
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
    // Image, Video and PDF read their files themselves. Its project is what the window holds, and an export is another file.
    if ((['image', 'pdf'].includes(app) || (app === 'video' && /\.rvid$/i.test(answer))) && group === 'app' && name === 'addRecent' && String(answer).startsWith('/f/')) nowAt(answer);
    if (group === 'fs' && name === 'write' && !/\.(rimg|rvid)$/i.test(answer.path)) bar(app === 'video' && !/\.(mp4|webm)$/i.test(answer.path) ? 'made-beside' : 'made', t('common.name-files', { name: nameOf(answer.path) }), [{ label: t('common.download'), href: `api/download?file=${encodeURIComponent(answer.path)}`, download: true }]);
    return answer;
  };

  const here = pageCalls(office);
  const readHere = here.fs.read;
  /** A PDF window's own half: the bytes its PDFs are drawn from, and what the server is asked about them. */
  const pdfs = app === 'pdf' ? pdfPage({
    call: (group, name, payload) => line.call(group, name, payload),
    // One of the person's own that is too large is not read into the page first.
    readFile: async (at) => {
      if (isLocal(at.path)) fits((await here.fs.stat(at)).size, made.limits.file);
      return readHere(at);
    },
    print: showPrint,
    toComputer: (file_, why) => office.toComputer(file_, why, () => {}),
    made: (path) => bar('made', t('common.name-files', { name: nameOf(path) }), [{ label: t('common.download'), href: `api/download?file=${encodeURIComponent(path)}`, download: true }]),
  }) : null;
  if (pdfs) {
    here.pdf = pdfs.pdf;
    here.fs = { ...here.fs, read: pdfs.read };
    here.doc = { ...here.doc, keepCopy: pdfs.keepCopy, readCopy: pdfs.readCopy };
  }
  /** The path of a new file called `name`, in the folder another one is in. */
  const newBeside = async (beside, name) => {
    const within = /^\/new\/([^/]+)\/[^/]+$/.exec(beside)?.[1] || (/^\/f\//.test(beside) ? (await askJson(`api/files?beside=${encodeURIComponent(beside)}`)).folder.id : null);
    return `/new/${within ? `${within}/` : ''}${name}`;
  };
  const bridge = {
    __contract: made.contract,
    __words: () => null,
    boot: () => ({ app, file, platform: 'web', arch: '', versions: { office: made.version } }),
    pathOf: holdLocal,
    limits: { file: made.limits.file },
    blobOf,
    newBeside,
    /** A file that is only in this page, put into My files beside another one. Answers its new path. */
    keepBeside: async (at, beside) => {
      const f = localFile(at);
      if (!f) throw new Error('That file is no longer here. Choose it again.');
      const path = await newBeside(beside, nameOf(at));
      return (await line.call('fs', 'write', { path, bytes: new Uint8Array(await f.arrayBuffer()) })).path;
    },
    on: (event, handler) => {
      if (!listeners.has(event)) listeners.set(event, new Set());
      listeners.get(event).add(handler);
      return () => listeners.get(event).delete(handler);
    },
  };
  for (const [group, names] of Object.entries(made.contract.methods)) {
    bridge[group] = Object.fromEntries(names.map((name) => [name, here[group]?.[name]
      ? async (payload) => here[group][name](payload ?? {})
      // A film looked at from this computer stays there: only a project goes into My files by being opened.
      : async (payload) => (app === 'video' && name === 'addRecent' && isLocal(payload?.path) && !/\.rvid$/i.test(payload.path)) ? null : after(group, name, payload, await line.call(group, name, await sent(group, name, payload)))]));
  }
  globalThis.rutbaOffice = bridge;

  // A button may start a call and not wait for its answer: a refusal would be lost, and the button seem broken.
  window.addEventListener('unhandledrejection', (e) => {
    if (e.reason?.code !== 'desktop-only') return;
    e.preventDefault();
    bar('note', e.reason.message);
  });
  document.addEventListener('fullscreenchange', async () => {
    // The browser keeps the Escape that ends full screen to itself. A slide show is given it, and so ends with it.
    if (!document.fullscreenElement && !office.leaving && document.querySelector('.sl-present')) window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', cancelable: true }));
    office.emit('win:state', await here.win.state());
  });
  window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', (e) => office.emit('theme:changed', { dark: e.matches }));
  window.addEventListener('beforeunload', (e) => { if (office.unsaved.dirty || waiting.size) e.preventDefault(); });
  window.addEventListener('pagehide', () => {
    if (office.over) return;
    office.over = true;
    // The page is going: this one request is let finish after it. What was not saved is kept.
    ask('api/window/leave', { json: {}, window: made.id, keepalive: true }).catch(() => {});
  });
  window.addEventListener('pageshow', (e) => { if (e.persisted) window.location.reload(); });
  line.listen();
  if (app === 'video') sweepScratch().catch(() => {});

  // The window's own way of closing, so that work not saved is asked about first.
  if (cameFrom) bar('back', new URL(cameFrom).host, [{ label: t('common.back'), run: () => here.win.close() }]);

  if (made.kept) {
    bar('kept', t('common.later-copy-name', { name: made.kept.name }), [
      { label: t('common.open-the-copy'), run: () => { office.unsaved = { dirty: false }; window.location.replace(`edit?app=${encodeURIComponent(app)}&recover=${encodeURIComponent(made.kept.file)}${cameFrom ? `&back=${encodeURIComponent(cameFrom)}` : ''}`); } },
      { label: t('common.discard-it'), run: (gone) => bridge.doc.discardRecovery({ file: made.kept.file }).then(gone, (err) => bar('kept', err.message)) },
    ]);
  }
}

try {
  open(await askJson('api/window', { json: { app, file } }));
  sessionStorage.removeItem(ONCE);
  // Beside the page, where the program's own parts look for each other.
  await import(new URL('app.js', document.baseURI).href);
} catch (err) {
  stopped(err);
}
