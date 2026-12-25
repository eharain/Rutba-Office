// The calls the server answers itself, because they are about a person's files
// and settings, or need a file fetched before the engine can work on it.
//
// Every function is given `{ desk, win, after }` and the fields desk.js let
// through. A path in an answer is a scratch path, and becomes the file's token
// on its way out (Desk.parcel); `after` runs once the answer has been packed.

import fs from 'node:fs';
import path from 'node:path';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { DESKTOP_ONLY, NOT_THERE, refuse } from './errors.js';
import { cleanName, extOf, fileToken, newToken, randomId, readToken } from './names.js';
import { APPS, appForKind, appForName, writesName } from './policy.js';

const LONG = { long: true };
const tooLarge = (limits) => refuse('too-large', `This file is larger than the ${Math.round(limits.file / 1048576)} MB the online version opens.`);

/** Closed again for good when the window it was opened for has gone meanwhile. */
async function still(desk, win, id) {
  if (desk.windows.get(win.id) === win) return;
  await desk.engine?.call('close', { id }, null).catch(() => {});
  refuse('window-gone', 'This window was closed.');
}

/** What the storage says of a file. A folder of that id is no file, whatever its name ends in. */
export async function fileOf(desk, id) {
  const file = await desk.office.part('storage').stat({ person: desk.person, id });
  return file.kind === 'folder' ? refuse('not-found', NOT_THERE) : file;
}

/** A stored file, or an earlier version of one, in the person's scratch folder. The entry is `busy` until the caller lets go. */
export async function fetchFile(desk, { id, version = null }, { lease = false } = {}) {
  const storage = desk.office.part('storage');
  const file = await fileOf(desk, id);
  if (file.size > desk.limits.file) tooLarge(desk.limits);
  const readOnly = Boolean(version || file.may === 'view');
  const entry = desk.scratch.add({ kind: version ? 'v' : 'f', id, name: file.name, version: version || file.version, readOnly });
  entry.busy = true;
  let fetched = null;
  try {
    fetched = desk.fetching();
    if (lease && !readOnly) await desk.takeLease(entry);
    const got = await storage.open({ person: desk.person, id, version });
    if (got.bytes.byteLength > desk.limits.file) tooLarge(desk.limits);
    entry.version = version || got.file.version;
    if (got.file.may === 'view') entry.readOnly = true;
    if (entry.kind === 'f') desk.scratch.write();
    desk.place(entry, got.bytes);
    return entry;
  } catch (err) {
    desk.releaseLease(entry);
    desk.scratch.drop(entry);
    throw err;
  } finally {
    fetched?.();
  }
}

/** A file of the person's to be read and not kept open: compare. */
async function lend(desk, token) {
  const said = readToken(token, ['f', 'v', 't']);
  if (said.kind === 't') return tempEntry(desk, said.id);
  const entry = await fetchFile(desk, said);
  // Not the open file: nothing is ever saved to it.
  entry.readOnly = true;
  return entry;
}

function tempEntry(desk, id) {
  return [...desk.scratch.entries.values()].find((e) => e.kind === 't' && e.id === id) || refuse('not-found', 'That file is no longer there.');
}

/** Any window may be asked for any kind, so the person's leave is asked for the app that owns it, not the window's. */
async function mayMake(desk, kind) {
  const app = appForKind(kind);
  if (!app || !APPS[app].make) refuse('desktop-only', DESKTOP_ONLY);
  await desk.mayUse(app);
}

/** Where a save or an export goes: a new name, or a file of the person's that they chose to replace. */
async function target(desk, token, own = null) {
  const said = readToken(token, ['new', 'f']);
  if (said.kind === 'new') {
    const entry = desk.scratch.add({ kind: 'new', folder: said.folder, name: said.name });
    entry.busy = true;
    return entry;
  }
  if (own?.kind === 'f' && own.id === said.id) return own;
  if (desk.openIn(said.id)) refuse('held', 'That file is open. Close it first, or choose another name.');
  const file = await fileOf(desk, said.id);
  if (file.may === 'view') refuse('read-only', 'That file can only be read. Choose another name.');
  const entry = desk.scratch.add({ kind: 'f', id: file.id, name: file.name, version: file.version });
  entry.busy = true;
  try {
    await desk.takeLease(entry);
  } catch (err) {
    desk.scratch.drop(entry);
    throw err;
  }
  return entry;
}

/** A file made by an export: written by the engine into its scratch place, then given to the storage part. */
async function making({ desk, after }, token, make) {
  const entry = await target(desk, token);
  after.push(() => { entry.busy = false; desk.sweep(); });
  const { answer, bytes = null } = await make(desk.scratch.pathOf(entry));
  const at = await desk.keep(desk.scratch.pathOf(entry), bytes || fs.readFileSync(desk.scratch.pathOf(entry)));
  return { ...answer, path: at };
}

/** A document just opened, new, recovered or taken up. */
async function opened({ desk, win }, answer, { entry = null, kept = null } = {}) {
  if (!answer?.id) return answer;
  await still(desk, win, answer.id);
  desk.addDoc(win, answer, entry, kept);
  return entry?.readOnly ? { ...answer, readOnly: true } : answer;
}

async function saveOne({ desk, win, after }, doc, { id, path: token = null, conformance }) {
  const own = doc.entry;
  let entry = own;
  if (token) entry = await target(desk, token, own);
  else if (!own) refuse('bad-request', 'This document has never been saved, so it needs a name.');
  if (entry === own && (own.readOnly || own.kind === 'v')) refuse('read-only', 'This file can only be read. Use Save As to keep your changes in a new file.');
  if (entry === own && own.kind === 'f' && (!own.lease || own.lease.lost)) {
    refuse('lease-lost', 'This file is no longer held for you, so it was not saved. Use Save As to keep your work in a new file.');
  }
  // A file made here and never stored is saved as a new file of the person's.
  after.push(() => { entry.busy = false; desk.sweep(); });
  const answer = await desk.ask('saveAsync', { id, path: desk.scratch.pathOf(entry), ...(conformance ? { conformance } : {}) }, win, LONG);
  // Some forms are copies: the document goes on being the file it was.
  const meta = await desk.ask('meta', { id }, win);
  const now = desk.scratch.entryAt(meta?.path);
  if (now && now !== own) {
    desk.releaseLease(own);
    doc.entry = now;
  }
  doc.kept = null;
  return answer;
}

/** The files opened lately that are still the person's to open. One the storage cannot tell about now keeps the name it had. */
export async function recentFiles(desk) {
  const { recent } = await desk.mine();
  const storage = desk.office.part('storage');
  const rows = await Promise.all(recent.map(async ({ id, name, app, at }) => {
    try {
      return { file: await storage.stat({ person: desk.person, id }), app, at };
    } catch (err) {
      return err.code === 'not-found' || err.code === 'forbidden' ? null : { file: { id, name, kind: 'file' }, app, at };
    }
  }));
  return rows.filter(Boolean);
}

/** An earlier version becomes the newest one, saved like any other, so there is a version more and none less. */
export async function makeNewest(desk, token) {
  const { id, version } = readToken(token, ['v']);
  const storage = desk.office.part('storage');
  if (await desk.heldBy(id, null)) refuse('held', 'You have this file open. Close it first.');
  const file = await fileOf(desk, id);
  if (file.may === 'view') refuse('forbidden', 'You may look at this file and not change it.');
  const entry = { id };
  await desk.takeLease(entry);
  let fetched = null;
  try {
    fetched = desk.fetching();
    const { bytes } = await storage.open({ person: desk.person, id, version });
    return await storage.save({ person: desk.person, id, bytes, base: file.version, lease: entry.lease.lease });
  } finally {
    fetched?.();
    desk.releaseLease(entry);
  }
}

/** Into the trash, unless it is open here or holds something that is. */
export async function throwAway(desk, id) {
  const storage = desk.office.part('storage');
  if (await desk.heldBy(id, null)) refuse('held', 'You have this file open. Close it first.');
  for (const doc of [...desk.docs.values()]) {
    if (doc.entry?.kind !== 'f' || !(await isWithin(desk, doc.entry.id, id))) continue;
    if (await desk.heldBy(doc.entry.id, null)) refuse('held', `You have ${doc.entry.name} open. Close it first.`);
  }
  await storage.trash({ person: desk.person, id });
}

/** Whether a file is the thing with this id, or lies somewhere below it. */
async function isWithin(desk, file, id) {
  const storage = desk.office.part('storage');
  try {
    for (let at = file, deep = 0; at && deep < 100; deep += 1) {
      if (at === id) return true;
      at = (await storage.stat({ person: desk.person, id: at })).folder;
    }
  } catch (err) {
    if (err.code !== 'not-found' && err.code !== 'forbidden') throw err;
  }
  return false;
}

const MERGE_AWAY = new Set(['attach', 'sheets', 'createList', 'reattach', 'messages']);
const PROOF_AWAY = new Set(['dictionaryImport', 'dictionaryExport']);

export const calls = {
  app: {
    recent: async ({ desk }) => (await recentFiles(desk)).map(({ file, app, at }) => ({ path: fileToken(file.id, file.name), name: file.name, app, at })),
    addRecent: async ({ desk }, { path: token, app }) => {
      // The desktop's windows note whatever they open. Only a stored file can be opened again.
      if (typeof token !== 'string' || !token.startsWith('/f/')) return true;
      const said = readToken(token, ['f']);
      // A recovered copy is of a file that may be the person's no longer. There is nothing to note then, and nothing is wrong.
      const file = await fileOf(desk, said.id).catch((err) => { if (err?.code === 'not-found') return null; throw err; });
      if (file) await desk.addRecent(file, Object.hasOwn(APPS, app || '') ? app : appForName(file.name));
      // Where it is now: a picture from the person's computer was put into My files on its way here.
      return file ? token : true;
    },
    removeRecent: async (at, { path: token }) => {
      const said = readToken(token, ['f']);
      const mine = await at.desk.mine();
      mine.recent = mine.recent.filter((r) => r.id !== said.id);
      await at.desk.writeSettings();
      return calls.app.recent(at);
    },
    clearRecent: async ({ desk }) => {
      (await desk.mine()).recent = [];
      await desk.writeSettings();
      return [];
    },
  },

  store: {
    get: async ({ desk }, { key, fallback = null }) => {
      const { store } = await desk.mine();
      return Object.hasOwn(store, key) ? store[key] : fallback;
    },
    set: async ({ desk }, { key, value = null }) => {
      await desk.setSetting(key, value);
      return value;
    },
    delete: async ({ desk }, { key }) => {
      await desk.setSetting(key, undefined);
      return true;
    },
    all: async ({ desk }) => ({ ...(await desk.mine()).store }),
  },

  fs: {
    write: ({ desk, win }, { path: token, bytes, base }) => keepMade(desk, win.app, token, bytes, base),
  },

  doc: {
    new: async (at, { kind, template, design }) => {
      at.desk.room();
      await mayMake(at.desk, kind);
      return opened(at, await at.desk.ask('new', { kind, ...(template ? { template } : {}), ...(design ? { design } : {}) }, at.win, LONG));
    },

    open: async (at, { path: token, kind, password }) => {
      const { desk, win } = at;
      desk.room();
      const said = readToken(token, ['f', 'v', 't']);
      const app = appForName(said.name);
      await mayMake(desk, kind || app);
      if (app) await desk.mayUse(app);
      let entry;
      let opening = null;
      if (said.kind === 't') entry = tempEntry(desk, said.id);
      else {
        if (said.kind === 'f') {
          const other = await desk.heldBy(said.id, win);
          if (other) refuse('held', other.win === win ? 'This file is open in this window already.' : 'You have this file open in another tab. Go on there, or close it first.');
        }
        if (said.kind === 'f') opening = desk.markOpening(said.id, win);
        try {
          entry = await fetchFile(desk, said, { lease: true });
        } catch (err) {
          opening?.done();
          throw err;
        }
      }
      try {
        // The name in a token is only what the page was shown; the stored name decides.
        const own = appForName(entry.name);
        if (!own || !APPS[own].make) refuse('desktop-only', DESKTOP_ONLY);
        if (own !== app) await desk.mayUse(own);
        const answer = await desk.ask('openAsync', { path: desk.scratch.pathOf(entry), kind: kind || APPS[own].kind, ...(password == null ? {} : { password }) }, win, LONG);
        return await opened(at, answer, { entry: answer?.id ? entry : null });
      } finally {
        entry.busy = false;
        if (![...desk.docs.values()].some((d) => d.entry === entry)) {
          desk.releaseLease(entry);
          at.after.push(() => desk.sweep());
        }
        opening?.done();
      }
    },

    recoverable: async ({ desk }) => desk.recoverable().map((e) => {
      const entry = desk.scratch.sourceOf(e);
      return { file: desk.scratch.keptTokenOf(e), kind: e.kind, name: e.name, at: e.at, encrypted: Boolean(e.encrypted), from: entry ? desk.scratch.tokenOf(entry) : null };
    }),

    recover: async (at, { file, password }) => {
      const { desk, win } = at;
      desk.room();
      const token = readToken(file, ['r']);
      await mayMake(desk, desk.keptFrom(file, token).kind);
      // The page that offered the copy has the file open, and is the one this window takes the place of.
      const from = desk.scratch.entryAt(desk.keptFrom(file, token).path);
      if (from?.kind === 'f') await desk.heldBy(from.id, win);
      const kept = desk.keptFrom(file, token);
      const entry = desk.scratch.entryAt(kept.path);
      if (entry) {
        desk.scratch.ready(entry);
        entry.busy = true;
      }
      try {
        const answer = await desk.ask('recoverAsync', { file: kept.file, ...(password == null ? {} : { password }) }, win, LONG);
        if (!answer?.id) return answer;
        // The file may be with somebody else by now. The recovered work is shown all the same, and Save says so.
        if (entry?.kind === 'f' && !desk.openIn(entry.id)) await desk.takeLease(entry).catch(() => {});
        const said = await opened(at, answer, { entry, kept: kept.file });
        return { ...said, recoveredFrom: file };
      } finally {
        if (entry) entry.busy = false;
        at.after.push(() => desk.sweep());
      }
    },

    discardRecovery: async ({ desk }, { file }) => {
      const kept = desk.keptFrom(file, readToken(file, ['r']));
      if (kept.own) desk.scratch.dropCopy(kept.file);
      else await desk.ask('discardRecovery', { file: kept.file });
      desk.sweep();
      return true;
    },

    keepCopy: async ({ desk, win }, { name, path: token = null, bytes: sent, base = null, pages, title }) => {
      await desk.mayUse(win.app);
      const bytes = win.app === 'pdf' && pages ? (await desk.pdf('assemble', { pages, title }, win, LONG)).bytes : sent;
      if (!bytes?.byteLength) refuse('bad-request', 'There is nothing to keep.');
      const said = token ? readToken(token, ['f', 'new']) : null;
      if (bytes.byteLength > desk.limits.file) tooLarge(desk.limits);
      const others = [...desk.scratch.copies.values()].filter((e) => e.file !== win.copy).reduce((sum, e) => sum + e.size, 0);
      if (others + bytes.byteLength > desk.limits.copies) refuse('too-large', 'There is no room for one more recovery copy. Open or discard the ones on the start page.');
      // The window may have gone while the person's leave was asked for: then nobody would answer for the copy.
      if (win.ending) refuse('window-gone', 'This window was closed.');
      const from = said?.kind === 'f' ? { id: said.id, name: cleanName(said.name), version: base } : null;
      const kept = desk.scratch.keepCopy({ file: win.copy, kind: APPS[win.app].kind, name: cleanName(name, win.app === 'image' ? 'Picture' : APPS[win.app].name), from, bytes });
      win.copy = kept.file;
      return { file: desk.scratch.keptTokenOf(kept), at: kept.at };
    },

    dropCopy: async ({ desk, win }) => {
      const dropped = Boolean(win.copy) && desk.scratch.dropCopy(win.copy);
      win.copy = null;
      return { dropped };
    },

    /** The window goes on with the copy as its own, so it is kept until the work is saved or let go. */
    readCopy: async ({ desk, win }, { file }) => {
      await desk.mayUse(win.app);
      const kept = desk.keptFrom(file, readToken(file, ['r']));
      if (!kept.own || appForKind(kept.kind) !== win.app || win.ending) refuse('not-found', 'That recovery copy is no longer there.');
      const bytes = new Uint8Array(desk.scratch.readCopy(kept));
      if (win.copy) desk.scratch.dropCopy(win.copy);
      win.copy = kept.file;
      return { bytes, name: kept.name, path: kept.from ? fileToken(kept.from.id, kept.from.name) : null, at: kept.at, kind: kept.kind, version: kept.from?.version ?? null };
    },

    adopt: async (at, { id }) => {
      const answer = await at.desk.ask('adopt', { id }, at.win, LONG);
      at.desk.orphans.delete(id);
      return opened(at, answer);
    },

    close: async ({ desk, win }, { id }) => {
      const doc = desk.docOf(win, id);
      const answer = await desk.ask('close', { id }, win);
      desk.forget(doc);
      desk.sweep();
      return answer;
    },

    /** One save of a document at a time: the next goes on from the version the last one made. */
    save: (at, args) => {
      const doc = at.desk.docOf(at.win, args.id);
      const next = (doc.line || Promise.resolve()).then(() => saveOne(at, doc, args));
      doc.line = next.catch(() => {});
      return next;
    },

    saveLosses: async ({ desk, win }, { id, path: token }) => {
      const doc = desk.docOf(win, id);
      const name = token ? readToken(token, ['new', 'f', 't', 'v']).name : doc.entry?.name || '';
      return desk.ask('saveLosses', { id, path: name }, win, LONG);
    },

    export: async (at, { id, format, path: token, options }) => {
      const { desk, win } = at;
      return making(at, token, async (file) => ({
        answer: await desk.ask('export', { id, format, path: file, ...(options ? { options } : {}) }, win, LONG),
      }));
    },

    compare: async ({ desk, win, after }, { original, revised, author }) => {
      desk.room();
      const lent = [];
      after.push(() => { for (const e of lent) e.busy = false; desk.sweep(); });
      for (const token of [original, revised]) lent.push(await lend(desk, token));
      const answer = await desk.ask('compare', { original: desk.scratch.pathOf(lent[0]), revised: desk.scratch.pathOf(lent[1]), ...(author ? { author } : {}) }, win, LONG);
      if (answer?.id) desk.orphans.add(answer.id);
      return answer;
    },

    /** Compare Presentations: the other file is lent for the one call, and its name is all that is kept of it. */
    deckReview: async ({ desk, win, after }, { id, action, path: token, ids }) => {
      if (action !== 'compare') return desk.ask('deckReview', { id, action, ids }, win, LONG);
      const other = await lend(desk, token);
      after.push(() => { other.busy = false; desk.sweep(); });
      return desk.ask('deckReview', { id, action, path: desk.scratch.pathOf(other) }, win, LONG);
    },

    objectFile: async ({ desk, win }, { id, part }) => {
      const answer = await desk.ask('objectFile', { id, part }, win, LONG);
      const from = answer?.path;
      const rel = typeof from === 'string' ? path.relative(desk.scratch.temp, from) : '..';
      if (!from || rel.startsWith('..') || path.isAbsolute(rel)) refuse('failed', 'That object could not be opened.');
      const entry = desk.scratch.add({ kind: 't', id: randomId(), name: path.basename(from) });
      desk.place(entry, fs.readFileSync(from));
      removeTree(path.dirname(from));
      return { ...answer, path: desk.scratch.pathOf(entry) };
    },

    redact: async (at, { id, action, marks, pictures, path: token }) => {
      const { desk, win } = at;
      if (action !== 'apply') return desk.ask('redact', { id, action, marks, pictures }, win, LONG);
      return making(at, token, async (file) => ({ answer: await desk.ask('redact', { id, action, marks, pictures, path: file }, win, LONG) }));
    },

    mailMerge: async ({ desk, win }, args) => {
      if (MERGE_AWAY.has(args.action) || args.path) refuse('desktop-only', DESKTOP_ONLY);
      const answer = await desk.ask('mailMerge', args, win, LONG);
      if (['finish', 'makeLabels', 'makeEnvelope'].includes(args.action) && answer?.id && !desk.docs.has(answer.id)) desk.orphans.add(answer.id);
      return answer;
    },

    proof: async ({ desk, win }, args) => {
      if (PROOF_AWAY.has(args.action) || args.path) refuse('desktop-only', DESKTOP_ONLY);
      return desk.ask('proof', args, win);
    },
  },

  pdf: {
    /** From the person's files by its token, or from the page's own bytes: a file of their computer, a recovery copy, a source let go. */
    open: async ({ desk, win, after }, { path: token = null, version = null, bytes = null, name = '' }) => {
      await desk.mayUse('pdf');
      if (bytes) {
        if (bytes.byteLength > desk.limits.file) tooLarge(desk.limits);
        return desk.pdf('open', { bytes, name: cleanName(name, 'PDF') }, win, LONG);
      }
      if (!token) refuse('bad-request', 'There is nothing to open.');
      const entry = await lend(desk, token);
      after.push(() => desk.sweep());
      try {
        // The name in a token is only what the page was shown; the stored name decides.
        if (appForName(entry.name) !== 'pdf') refuse('bad-request', 'That file is not a PDF.');
        if (version && entry.version !== version) refuse('conflict', 'This file was saved again after it was read.');
        return await desk.pdf('open', { path: desk.scratch.pathOf(entry), name: entry.name }, win, LONG);
      } finally {
        entry.busy = false;
      }
    },

    assemble: (at, args) => written(at, 'assemble', args),
    redact: (at, args) => written(at, 'redact', args),
    compress: (at, args) => written(at, 'compress', args),

    /** Signed by the person who is signed in, whatever the page says. */
    annotate: ({ desk, win }, args) => desk.pdf('annotate', { ...args, author: desk.person.name || 'Rutba Office' }, win, LONG),

    /** The pages for the browser's own print window. One at a time a window: the last one is not asked for again. */
    printPages: async ({ desk, win }, { pages, title }) => {
      const { bytes } = await desk.pdf('printPages', { pages, title }, win, LONG);
      if (win.printed) desk.prints.delete(win.printed);
      win.printed = desk.holdPrint({ type: 'application/pdf', body: Buffer.from(bytes), name: cleanName(title, 'PDF').replace(/\.pdf$/i, '') });
      return { print: win.printed, as: 'pdf' };
    },
  },

  print: {
    summary: async ({ desk, win }, { id, options = {} }) => {
      await desk.ask('prepareMath', { id }, win, LONG);
      return desk.ask('printSummary', { id, options: options || {} }, win, LONG);
    },

    preview: async ({ desk, win }, { id, options = {} }) => {
      await desk.ask('prepareMath', { id }, win, LONG);
      const source = await desk.ask('printSource', { id, options: options || {} }, win, LONG);
      if (!source?.pdf) return { first: null };
      return { first: (await desk.engine.cut(source.pdf, [1])).pdf };
    },

    pdf: async (at, { id, path: token, options, pages }) => {
      const { desk, win } = at;
      const { pages: chosen, ...layout } = options || {};
      const wanted = pages ?? chosen ?? null;
      await desk.ask('prepareMath', { id }, win, LONG);
      const source = await desk.ask('printSource', { id, options: layout }, win, LONG);
      if (!source?.pdf) {
        // A sheet's pages are broken by the browser that prints them, so its PDF is made there too.
        const { name } = readToken(token, ['new', 'f']);
        return { print: desk.holdPrint({ type: 'text/html', body: source.html, name: name.replace(/\.pdf$/i, '') }), as: 'page' };
      }
      return making(at, token, async () => {
        const cut = await desk.engine.cut(source.pdf, wanted);
        return { answer: { format: 'pdf', pages: cut.pages }, bytes: cut.pdf };
      });
    },

    /** The pages, held for the browser's own print window: browser/bridge.js shows them to it. */
    document: async ({ desk, win }, { id, options, pages }) => {
      const { pages: chosen, ...layout } = options || {};
      await desk.ask('prepareMath', { id }, win, LONG);
      const source = await desk.ask('printSource', { id, options: layout }, win, LONG);
      const name = String(source.name || 'Document').replace(/\.[^.]+$/, '');
      if (source.html) return { print: desk.holdPrint({ type: 'text/html', body: source.html, name }), as: 'page' };
      const cut = await desk.engine.cut(source.pdf, pages ?? chosen ?? null);
      return { print: desk.holdPrint({ type: 'application/pdf', body: Buffer.from(cut.pdf), name }), as: 'pdf' };
    },
  },
};

/**
 * What the page of `app` made, kept as a new file or in the place of one the person chose. `base` is the version the
 * page had read: the storage part refuses when somebody has saved the file since. Without one the newest is replaced.
 */
async function keepMade(desk, app, token, bytes, base = null) {
  const said = readToken(token, ['new', 'f']);
  const mine = (name) => writesName(app, name) || refuse('desktop-only', DESKTOP_ONLY);
  mine(said.name);
  await desk.mayUse(app);
  if (!bytes?.byteLength) refuse('bad-request', 'There is nothing to save.');
  if (said.kind === 'new') {
    const made = await desk.keepNew(said.name, bytes, said.folder);
    return { path: fileToken(made.id, made.name), name: made.name, size: made.size, version: made.version };
  }
  if (bytes.byteLength > desk.limits.file) tooLarge(desk.limits);
  const file = await fileOf(desk, said.id);
  // The name in a token is only what the page was shown; the stored name decides.
  mine(file.name);
  // An app that writes several kinds of file never puts one in the place of another: a film stays a film.
  // What it writes beside a film it names after the film, and that has a file of its own, new or made before.
  if (APPS[app].beside && extOf(said.name) !== extOf(file.name)) {
    if (appForName(file.name) !== app || !APPS[app].beside.includes(extOf(said.name))) refuse('bad-request', 'That file is of another kind. Choose another name.');
    const name = cleanName(said.name);
    const there = await desk.office.part('storage').named({ person: desk.person, folder: file.folder, name });
    const at = there && there.kind !== 'folder' ? fileToken(there.id, there.name) : newToken(name, file.folder);
    return keepMade(desk, app, at, bytes);
  }
  if (file.may === 'view') refuse('read-only', 'That file can only be read. Choose another name.');
  const entry = { id: file.id };
  await desk.takeLease(entry);
  try {
    const saved = await desk.office.part('storage').save({ person: desk.person, id: file.id, bytes, base: base ?? file.version, lease: entry.lease.lease });
    return { path: fileToken(file.id, file.name), name: file.name, size: bytes.byteLength, version: saved.version };
  } finally {
    desk.releaseLease(entry);
  }
}

/**
 * A PDF the engine made from a window's pages: kept where the person chose, or handed to the page when no place was
 * named. One larger than the online version keeps goes to the page as well, marked `large`, for the person's computer.
 */
async function written({ desk, win }, name, { path: token = null, base = null, ...args }) {
  if (token && appForName(readToken(token, ['new', 'f']).name) !== 'pdf') refuse('bad-request', 'A PDF is saved under a name that ends in .pdf.');
  await desk.mayUse('pdf');
  const { bytes, ...said } = await desk.pdf(name, args, win, LONG);
  if (!token) return { ...said, bytes };
  if (bytes.byteLength > desk.limits.file) return { ...said, bytes, large: true };
  return { ...said, ...(await keepMade(desk, 'pdf', token, bytes, base)) };
}

/** The app that opens a file of this name, or a refusal. */
export const openerOf = (name) => appForName(name) || refuse('bad-request', `Rutba Office online cannot open ${extOf(name) ? `a .${extOf(name)} file` : 'a file of this kind'}.`);

/** An empty document, kept as a new file and open nowhere: what a page of another program asks for. */
export const makeBlank = (desk, app, name, folder = null) => desk.aside('blank', async () => {
  await desk.mayUse(app);
  desk.room();
  const { kind, make } = APPS[app];
  const entry = desk.scratch.add({ kind: 'new', folder, name: extOf(name) === extOf(make) ? name : cleanName(`${name}.${extOf(make)}`) });
  entry.busy = true;
  let id = null;
  try {
    ({ id } = await desk.ask('new', { kind }, null, LONG));
    await desk.ask('saveAsync', { id, path: desk.scratch.pathOf(entry) }, null, LONG);
    return { id: entry.id, name: entry.name };
  } finally {
    if (id) await desk.engine?.call('close', { id }, null).catch(() => {});
    // Let go before the answer: the file may be opened in a window at once.
    await desk.releaseLease(entry);
    entry.busy = false;
  }
});

/** A PDF of a document as it was last saved, kept as a new file in `folder`. The document is only read, and needs no lease. */
export const makePdf = (desk, id, folder) => desk.aside('pdf', async () => {
  const app = openerOf((await fileOf(desk, id)).name);
  await desk.mayUse(app);
  if (app === 'pdf') refuse('bad-request', 'This file is a PDF already.');
  // A sheet's pages are broken by the browser that prints them: there is none here.
  if (APPS[app].kind !== 'doc') refuse('bad-request', `A PDF can be made here from a document only. Open this file in ${APPS[app].name} and print it to a PDF.`);
  desk.room();
  // Asked before the file is read and again after, so that what is typed meanwhile is not passed over.
  const before = await desk.office.unsaved(id, desk);
  const entry = await fetchFile(desk, { id });
  let doc = null;
  try {
    doc = await desk.ask('openAsync', { path: desk.scratch.pathOf(entry), kind: APPS[app].kind }, null, LONG);
    if (!doc?.id) refuse('bad-request', 'This document has a password. Open it and make the PDF there.');
    const unsaved = before || await desk.office.unsaved(id, desk);
    await desk.ask('prepareMath', { id: doc.id }, null, LONG);
    const source = await desk.ask('printSource', { id: doc.id, options: {} }, null, LONG);
    const { pdf, pages } = await desk.engine.cut(source.pdf, null);
    const made = await desk.keepNew(cleanName(`${entry.name.replace(/\.[^.]+$/, '')}.pdf`), pdf, folder);
    return { id: made.id, name: made.name, pages, unsaved };
  } finally {
    if (doc?.id) await desk.engine?.call('close', { id: doc.id }, null).catch(() => {});
    entry.busy = false;
  }
});

/** Bytes from the person's own computer, kept as a file of theirs or, `lent`, as one that is only read. */
export async function upload(desk, name, bytes, { lent = false, folder = null } = {}) {
  openerOf(name);
  if (lent) {
    const entry = desk.scratch.add({ kind: 't', id: randomId(), name });
    desk.place(entry, bytes);
    return { path: desk.scratch.tokenOf(entry), name: entry.name };
  }
  const file = await desk.keepNew(name, bytes, folder);
  return { path: fileToken(file.id, file.name), name: file.name, size: file.size, modified: file.modified, version: file.version };
}
