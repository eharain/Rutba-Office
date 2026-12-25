// The calls the page answers itself: what is the browser's own to do (tabs,
// the clipboard, printing, files on the person's computer). Every row
// src/policy.js marks `page` is here, and tests/online-contract.test.js holds
// the two lists together. Nothing here touches the page until it is called.

import { t } from '@rutba/office-ui/messages';
import { DESKTOP_ONLY } from '../src/errors.js';
import { aboutDialog, messageDialog, nameOf, openDialog, openTab, saveDialog } from './dialogs.js';
import { bar } from './dom.js';
import { ask, askJson } from './line.js';
import { holdLocal, isLocal, localFile } from './local.js';
import { isScratch, scratchCalls, scratchFile, scratchThere } from './scratch.js';

const fail = (message, code = 'failed') => Object.assign(new Error(message), { name: 'OfficeError', code });

const statOf = (at, f = localFile(at)) => {
  const time = f?.lastModified || Date.now();
  return f ? { path: at, name: nameOf(at), dir: false, size: f.size, mtime: time, ctime: time, ext: (/\.[^.]+$/.exec(f.name)?.[0] || '').toLowerCase(), readonly: true } : null;
};
const local = (at) => localFile(at) || (() => { throw fail(isLocal(at) ? 'That file is no longer here. Choose it again.' : DESKTOP_ONLY, isLocal(at) ? 'not-found' : 'desktop-only'); })();

/** A file to be read whole: one from this computer is here, and one in My files is fetched as a download is, which asks again whether the person may have it. */
const fileAt = async (at) => {
  if (typeof at !== 'string' || !/^\/[fv]\//.test(at)) return { file: local(at) };
  const got = await ask(`api/download?file=${encodeURIComponent(at)}`);
  return { file: new File([await got.blob()], nameOf(at)), version: decodeURIComponent(got.headers.get('x-office-version') || '') || null };
};

/** The bytes behind a path, whole and unread: a film may be larger than a page should hold twice. */
export const blobOf = async (at, { signal = null } = {}) => {
  if (isScratch(at)) return scratchFile(at);
  if (typeof at !== 'string' || !/^\/[fv]\//.test(at)) return local(at);
  return (await ask(`api/download?file=${encodeURIComponent(at)}`, { signal })).blob();
};

/** A file of My files as the desktop would describe it, or null when it is not there or is not this person's to see. */
const statIn = async (at) => {
  try {
    const f = await (await ask(`api/stat?file=${encodeURIComponent(at)}`)).json();
    const time = Date.parse(f.modified) || Date.now();
    return { path: f.path, name: f.name, dir: false, size: f.size, mtime: time, ctime: time, ext: (/\.[^.]+$/.exec(f.name)?.[0] || '').toLowerCase(), readonly: f.may === 'view' };
  } catch (err) {
    if (err?.code === 'not-found' || err?.code === 'forbidden') return null;
    throw err;
  }
};
const TYPES = { mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm', wav: 'audio/wav', png: 'image/png', jpg: 'image/jpeg' };
const named = (blob, name) => new File([blob], name, { type: TYPES[/\.([^.]+)$/.exec(name)?.[1]?.toLowerCase()] || blob.type });

const BLOCKED = 'The browser did not let Rutba Office use the clipboard. Allow it in the address bar, or use the copy and paste keys.';
const clip = async (run) => {
  try {
    if (!navigator.clipboard) throw new Error('none');
    return await run();
  } catch {
    throw fail(BLOCKED, 'forbidden');
  }
};
async function clipped(type) {
  for (const item of await navigator.clipboard.read()) if (item.types.includes(type)) return item.getType(type);
  return null;
}
/** Any picture as the PNG the clipboard takes. */
async function png(bytes) {
  const bitmap = await createImageBitmap(new Blob([bytes]));
  const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
  canvas.getContext('2d').drawImage(bitmap, 0, 0);
  return { blob: await canvas.convertToBlob({ type: 'image/png' }), width: bitmap.width, height: bitmap.height };
}

/** The pages in a frame nobody sees, for the browser's print window. A sheet's page opens the window itself. */
export function showPrint(id, as) {
  document.querySelector('iframe.on-print')?.remove();
  const frame = document.createElement('iframe');
  frame.className = 'on-print';
  frame.title = t('common.print');
  frame.tabIndex = -1;
  return new Promise((resolve, reject) => {
    frame.addEventListener('load', () => {
      try {
        if (as === 'pdf') {
          frame.contentWindow.focus();
          frame.contentWindow.print();
        }
        resolve();
      } catch {
        reject(fail('The browser could not print these pages. Save them as a PDF and print that.'));
      }
    }, { once: true });
    frame.src = `print/${encodeURIComponent(id)}`;
    document.body.append(frame);
  });
}

/**
 * A page an app laid out itself, given to the browser's print window. It is
 * the app's own HTML and runs no script here: the frame allows none.
 */
async function printLaid({ html, pages = null }) {
  const laid = new DOMParser().parseFromString(String(html ?? ''), 'text/html');
  // Only the sheets asked for. An app lays each on a page of its own.
  if (Array.isArray(pages)) [...laid.querySelectorAll('section.sheet')].forEach((sheet, i) => { if (!pages.includes(i + 1)) sheet.remove(); });
  document.querySelector('iframe.on-print')?.remove();
  const frame = document.createElement('iframe');
  frame.className = 'on-print';
  frame.title = t('common.print');
  frame.tabIndex = -1;
  frame.setAttribute('sandbox', 'allow-same-origin allow-modals');
  frame.srcdoc = `<!doctype html>${laid.documentElement.outerHTML}`;
  await new Promise((resolve) => {
    frame.addEventListener('load', resolve, { once: true });
    document.body.append(frame);
  });
  try {
    await Promise.all([...frame.contentDocument.images].map((img) => img.decode()));
    frame.contentWindow.focus();
    frame.contentWindow.print();
  } catch {
    throw fail('The browser could not print these pages. Export the picture and print that.');
  }
}

/** The picture held for the print window: one at a time, let go when the next is made. */
let toPrint = null;

/** Whether a folder of My files has a file of the name this path would give one. */
async function isThere(path) {
  const [, , folder, name] = path.split('/');
  return Boolean((await askJson(`api/named?folder=${encodeURIComponent(folder)}&name=${encodeURIComponent(name)}`)).node);
}

/** `office`: what the bridge keeps about this window. */
export function pageCalls(office) {
  const state = () => ({ maximized: false, fullscreen: Boolean(document.fullscreenElement), focused: document.hasFocus(), platform: 'web' });
  // The browser answers before it says that full screen changed, and it is said late on a busy computer. Each change
  // waits for the one before to be over: a show ended and begun again at once would otherwise be taken for ended.
  let turning = Promise.resolve();
  const turned = () => new Promise((resolve) => {
    document.addEventListener('fullscreenchange', resolve, { once: true });
    setTimeout(resolve, 1000);
  });
  const turnFullscreen = async (on) => {
    const wanted = on ?? !document.fullscreenElement;
    if (wanted === Boolean(document.fullscreenElement)) return;
    const over = turned();
    office.leaving = !wanted;
    try {
      await (wanted ? document.documentElement.requestFullscreen() : document.exitFullscreen());
      await over;
    } catch { /* the browser said no: the answer says how it is */ } finally { office.leaving = false; }
  };
  const leaveFor = () => {
    window.close();
    // Only a tab a page opened may be closed by one. Any other goes back to the page it came from, or to the files.
    setTimeout(() => window.location.replace(office.back || './'), 150);
  };
  const close = async ({ force = false } = {}) => {
    const { dirty, name, asksItself } = office.unsaved;
    if (dirty && !force && !asksItself) {
      const { response } = await messageDialog({
        message: name ? t('shell.save-changes-name', { name }) : t('shell.main.save-changes-document'),
        detail: t('common.dont-save-changes'),
        buttons: [t('common.save'), t('pdf.dont-save'), t('common.cancel')],
        defaultId: 0,
        cancelId: 2,
      });
      if (response === 2) return false;
      if (response === 0) {
        office.emit('app:command', { command: 'file.saveAndClose', args: null });
        return false;
      }
    }
    office.unsaved = { dirty: false };
    await office.closed().catch(() => {});
    leaveFor();
    return true;
  };

  return {
    app: {
      version: async () => ({ name: 'Rutba Office', version: office.version, electron: null, chrome: null, node: null, platform: 'web', arch: '', locale: navigator.language, region: (navigator.language.split('-')[1] || '').toUpperCase() || null }),
      // One place, whatever it is asked for: a name under it is a name in My files.
      paths: async () => Object.fromEntries(['home', 'documents', 'pictures', 'videos', 'downloads', 'userData', 'temp'].map((k) => [k, '/new'])),
    },
    win: {
      create: async ({ app, file = null, query = {} } = {}) => {
        if (app === 'home' && query?.about) return void await aboutDialog(office.version);
        if (app === 'home') {
          if (Object.keys(query || {}).some((k) => ['voices', 'notifications', 'whatsnew'].includes(k))) {
            bar('note', t('common.works-rutba-office'));
            return { id: null };
          }
          openTab('./', t('common.my-files'));
          return { id: null };
        }
        // Presenter View is one presentation in two windows, and a document here belongs to one.
        if (!office.apps.has(app) || query?.presenter) throw fail(DESKTOP_ONLY, 'desktop-only');
        const at = new URL('edit', window.location.href);
        const go = async (to) => {
          at.searchParams.set('app', app);
          if (to) at.searchParams.set('file', to);
          for (const [k, v] of Object.entries(query || {})) if (v !== undefined && v !== null && !['app', 'file'].includes(k)) at.searchParams.set(k, String(v));
          return at.href;
        };
        const name = file ? nameOf(file) : t('mail.dialogs.rutba-office');
        openTab(await go(isLocal(file) ? (await office.keep(file)).path : file), name);
        return { id: null };
      },
      close,
      setTitle: async ({ title }) => void (document.title = String(title || 'Rutba Office')),
      setDocumentEdited: async () => {},
      setDirty: async ({ dirty, name, asksItself } = {}) => void (office.unsaved = { dirty: Boolean(dirty), name, asksItself: Boolean(asksItself) }),
      fullscreen: async ({ on } = {}) => {
        turning = turning.then(() => turnFullscreen(on));
        await turning;
        return { fullscreen: Boolean(document.fullscreenElement), display: null };
      },
      state: async () => state(),
    },
    fs: {
      read: async ({ path }) => {
        const { file, version = null } = await fileAt(path);
        // Which version these bytes are is given back with a save, so nobody's later one is written over.
        return { bytes: new Uint8Array(await file.arrayBuffer()), stat: { ...statOf(path, file), version } };
      },
      readHead: async ({ path, bytes = 262144, offset = 0 }) => ({ bytes: new Uint8Array(await local(path).slice(offset, offset + bytes).arrayBuffer()), stat: statOf(path) }),
      readText: async ({ path }) => ({ text: await local(path).text(), stat: statOf(path) }),
      stat: async ({ path }) => {
        if (scratchThere(path)) return statOf(path, await scratchFile(path));
        return office.app === 'video' && /^\/f\//.test(path) ? statIn(path) : statOf(path);
      },
      exists: async ({ path }) => (office.app === 'pdf' && /^\/new\/[^/]+\/./.test(path) ? isThere(path) : office.app === 'video' && /^\/f\//.test(path) ? Boolean(await statIn(path)) : Boolean(localFile(path)) || scratchThere(path)),
      ...scratchCalls,
      /**
       * A finished file goes to its place: into My files, or back to the window
       * as one of its own (`/hold/<name>`). One larger than My files takes, or
       * that they do not take now, is saved to the person's own computer. It is
       * never thrown away: the page has it until the person has put the line away.
       */
      keepTemp: async ({ path, to }) => {
        const name = nameOf(to);
        const file = named(await scratchFile(path), name);
        if (to.startsWith('/hold/')) {
          const at = holdLocal(file);
          return { path: at, stat: statOf(at) };
        }
        let why = null;
        if (file.size <= office.limits.file) {
          try {
            const kept = await office.write({ path: to, bytes: new Uint8Array(await file.arrayBuffer()) });
            await scratchCalls.dropTemp({ path });
            return { path: kept.path, where: 'files', stat: { path: kept.path, name: kept.name, dir: false, size: file.size } };
          } catch (err) {
            why = err.message;
          }
        }
        office.toComputer(file, why, () => scratchCalls.dropTemp({ path }));
        return { path: null, where: 'computer', stat: { path: null, name, dir: false, size: file.size } };
      },
    },
    dialog: {
      open: openDialog,
      save: saveDialog,
      message: messageDialog,
      error: async ({ title, content }) => void await messageDialog({ message: title, detail: content }),
    },
    shell: {
      openExternal: async ({ url }) => {
        const to = new URL(String(url));
        if (!['http:', 'https:', 'mailto:'].includes(to.protocol)) throw fail('This link cannot be opened from here.', 'bad-request');
        window.open(to.href, '_blank', 'noopener,noreferrer');
        return true;
      },
    },
    clipboard: {
      writeText: async ({ text }) => clip(() => navigator.clipboard.writeText(String(text ?? ''))),
      readText: async () => clip(() => navigator.clipboard.readText()),
      write: async ({ text, html }) => clip(() => navigator.clipboard.write([new ClipboardItem({
        'text/plain': new Blob([String(text ?? '')], { type: 'text/plain' }),
        ...(html ? { 'text/html': new Blob([String(html)], { type: 'text/html' }) } : {}),
      })])),
      read: async () => clip(async () => {
        const [text, html] = [await clipped('text/plain'), await clipped('text/html')];
        return { text: text ? await text.text() : '', html: html ? await html.text() : '' };
      }),
      writeImage: async ({ bytes }) => clip(async () => {
        const { blob, width, height } = await png(bytes);
        await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
        return { width, height };
      }),
      readImage: async () => clip(async () => {
        const blob = await clipped('image/png');
        if (!blob) return null;
        const { width, height } = await createImageBitmap(blob);
        return { bytes: new Uint8Array(await blob.arrayBuffer()), width, height };
      }),
    },
    print: {
      // Which printer, how many copies: the browser's print window asks that.
      printers: async () => [{ name: 'browser', description: t('common.browsers-print-window'), default: true, state: '' }],
      // A picture is laid out and printed in the page. None of it goes to the server.
      picture: async ({ bytes, type }) => {
        if (toPrint) URL.revokeObjectURL(toPrint);
        toPrint = URL.createObjectURL(new Blob([bytes], { type }));
        return { url: toPrint, size: bytes.length };
      },
      pageSummary: async ({ html }) => ({ kind: 'page', pages: new DOMParser().parseFromString(String(html ?? ''), 'text/html').querySelectorAll('section.sheet').length || 1, first: null }),
      page: async (job) => { await printLaid(job); return { ok: true }; },
      pagePdf: async (job) => {
        await printLaid(job);
        // No file was made here, so the window is not told that one was.
        throw fail(t('common.choose-save-pdf'), 'print-window');
      },
    },
  };
}
