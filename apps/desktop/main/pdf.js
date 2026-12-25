// The PDF app's engine, on the main process: the files a window has open,
// read by @rutba/pdf's reader, and new files made from their pages.
//
// A window draws pages itself (pdf.js, in the window) and keeps the list of
// pages it is building, so undo and redo are the window's. What happens
// here is the part that must not redraw anything: the structure of each
// file read once, and on Save, Extract, Split or a recovery copy, a new PDF
// assembled from the pages named, each copied byte for byte.
//
// Every source is held whole in memory while its window has it open, so a
// file can be saved over itself: the new bytes come from the copy held
// here, and are written beside the file and renamed over it.
//
// Recognise Text adds an invisible text layer to scanned pages as an
// incremental update (@rutba/pdf/textlayer): the file's bytes with the
// update after them become a new source, the old one kept for Undo. A Save
// of a source's own pages, all of them, in order and unturned, writes those
// bytes as they are, so the original stays the exact start of the file.
//
// Comments are written the same way (@rutba/pdf/annotations): each change
// an incremental update, the file with it a new source, the old one kept
// for Undo. So are a form's values (@rutba/pdf/forms) and signatures placed
// as stamps.
//
// Redaction is the one change written whole (@rutba/pdf/redact): an update
// would keep the old bytes, the words under the marks among them. Applying
// writes a new file of the window's pages with what the marks covered taken
// out of each page's content, and the window opens it.
//
// A file protected with a password is opened here locked, and unlocked with
// the password the window's Password dialog was given (unlock): it is held
// with the file, in memory, for reading again what is written into it, and
// goes when the window closes; nothing writes it anywhere. Everything
// written from a protected file keeps its protection: an update is
// encrypted as the file is, and a new file of its pages (Save, Extract,
// Split, a recovery copy, a redacted or smaller copy) is written under the
// same Encrypt dictionary, so the same passwords open it.

import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import pdfRead from '@rutba/pdf/reader';
import pdfAssemble from '@rutba/pdf/assemble';
import pdfTextLayer from '@rutba/pdf/textlayer';
import pdfAnnotations from '@rutba/pdf/annotations';
import pdfForms from '@rutba/pdf/forms';
import pdfRedact from '@rutba/pdf/redact';
import { findAll } from '@rutba/editing/find';
import pdfNavigation from '@rutba/pdf/navigation';
import pdfCompress from '@rutba/pdf/compress';

const { openPdf, PdfReadError } = pdfRead;
const { assemble } = pdfAssemble;
const { addTextLayer } = pdfTextLayer;
const { readAnnotations, annotate } = pdfAnnotations;
const { readFields, fillFields, addCheckboxes } = pdfForms;
const { redactPages, scrubber, redactionPlan, pageGlyphs, quadsOf } = pdfRedact;
const { outlinePages, readLinks, pageLabels, labelText } = pdfNavigation;
const { compressPlan, compressPdf } = pdfCompress;

/** Who a comment is signed by: the account at the keyboard, as the other apps sign theirs. */
function userName() {
  try {
    // The screens build signs as an invented person (see documents.js).
    if (process.env.RUTBA_SCREENS_AUTHOR) return process.env.RUTBA_SCREENS_AUTHOR;
    return os.userInfo().username || 'Rutba Office user';
  } catch {
    return 'Rutba Office user';
  }
}

/** Whether the pages named are one source's own, every one, in order, each as the file turns it. */
function wholeSource(items) {
  const file = items[0]?.file;
  if (!file || items.some((it) => it.file !== file) || items.length !== file.pageCount) return false;
  return items.every((it, i) => it.page === i && (it.rotate === undefined || it.rotate === null || Number(it.rotate) === file.pageInfo(i).rotate));
}

/** A sentence for a file that cannot be read, by what went wrong. */
function readFailure(err, name) {
  if (err instanceof PdfReadError && err.code === 'not-pdf') return new Error(`${name} is not a PDF.`);
  if (err instanceof PdfReadError) return new Error(`${name} could not be read as a PDF: ${err.message}`);
  return err;
}

// A locked PDF opened in memory (memory-files.js): read from the table and
// sealed through it. Nothing is ever at its path on the disk. The table is the
// core's, handed to the pack's register in its context (pdf-pack.js): a pack
// may not import a file that stays in the core, or it cannot move into its
// pack (pack-contents.js; the release build stopped there, 14 Nov 2026).
let memoryFiles = () => null;
const inMemory = (p) => Boolean(p && memoryFiles()?.isUnder(p));
const readPdf = (file) => (inMemory(file) ? memoryFiles().read(file) : fsp.readFile(file));
const readPdfSync = (file) => (inMemory(file) ? memoryFiles().readSync(file) : fs.readFileSync(file));

/** A finished PDF put where it goes: sealed through the table for a file opened in memory, else written whole. */
async function writeOut(target, data) {
  if (inMemory(target)) {
    await memoryFiles().write(target, Buffer.from(data));
    return;
  }
  await fsp.mkdir(path.dirname(target), { recursive: true });
  await writeWhole(target, data);
}

async function writeWhole(target, data) {
  const temp = path.join(path.dirname(target), `.${path.basename(target)}.${process.pid}.saving`);
  const old = await fsp.stat(target).catch(() => null);
  try {
    await fsp.writeFile(temp, data);
    try {
      await fsp.rename(temp, target);
    } catch (err) {
      if (!old || !['EPERM', 'EACCES', 'EBUSY'].includes(err.code)) throw err;
      await fsp.copyFile(temp, target);
    }
  } finally {
    await fsp.rm(temp, { force: true }).catch(() => {});
  }
}

/**
 * The window's pages with every source's redaction marks applied, written
 * whole: one pass over each source's marked pages, then one rewrite of the
 * window's list that takes the marked words out of everything else too.
 */
function redactWindowWith(get, pages, images = {}, title) {
  const removed = { glyphs: 0, pictures: 0, images: 0, annotations: 0, pages: 0 };
  const bySource = new Map();
  const words = [];
  const under = {};
  const unpaintedBySource = new Map();
  for (const id of new Set((pages || []).map((p) => p.source))) {
    const { file } = get(id);
    const out = redactPages(file, { images: images[id] || null });
    bySource.set(id, out.items);
    words.push(...out.phrases);
    for (const [k, n] of Object.entries(out.under)) under[k] = (under[k] || 0) + n;
    for (const k of Object.keys(removed)) removed[k] += out.removed[k] || 0;
    unpaintedBySource.set(id, out.unpainted);
  }
  if (!removed.pages) throw new Error('Nothing is marked for redaction.');
  const scrub = scrubber(words);
  for (const [k, n] of Object.entries(under)) scrub.note(k, n);
  const items = pages.map((p) => ({ ...bySource.get(p.source)[Number(p.page)], rotate: p.rotate }));
  const bytes = assemble(items, { title, scrub });
  // Pictures left off, by the window's page numbers.
  const unpainted = [];
  pages.forEach((p, i) => {
    const hit = (unpaintedBySource.get(p.source) || []).find((u) => u.page === Number(p.page));
    if (hit) unpainted.push({ page: i + 1, count: hit.count });
  });
  return { bytes, removed, elsewhere: scrub.counts, words: scrub.shown, unpainted };
}

/**
 * @param {{ memoryFiles?: () => object|null, online?: boolean }} [core]   the core's in-memory table, as its getter.
 *   `online`: the window is a browser's, over a connection. A file changed goes back to it as what was added to the
 *   bytes it has, and a print copy goes to the browser's own reader, so it carries nothing that acts.
 */
export function createPdfService({ memoryFiles: table, online = false } = {}) {
  if (table) memoryFiles = table;
  let next = 1;
  /** id -> { file, path, name, owner, password } */
  const open = new Map();

  const forget = (owner) => {
    for (const [id, entry] of open) if (entry.owner === owner) open.delete(id);
  };
  const watched = new Set();
  // Reduce File Size's files between its two steps.
  const compressing = new Map();
  const watch = (win) => {
    if (!win || watched.has(win.id)) return;
    const id = win.id;
    watched.add(id);
    win.once('closed', () => { watched.delete(id); forget(id); });
  };

  const get = (id) => {
    const entry = open.get(id);
    if (!entry) throw Object.assign(new Error('That PDF is no longer open.'), { code: 'pdf-gone' });
    return entry;
  };
  const redactWindow = (pages, images, title) => redactWindowWith(get, pages, images, title);

  /**
   * Pages from a PDF opened from the Locker are written only back into it
   * (owner, 13 Nov: the Locker's Unlock and Send are how a copy leaves it).
   */
  const lockedSources = (pages) => [...new Set((pages || []).map((p) => open.get(p.source)?.path).filter((f) => f && memoryFiles()?.isLocked(f)))];
  const staysInLocker = (pages, target) => {
    const from = lockedSources(pages);
    if (!from.length) return;
    const same = (a, b) => (process.platform === 'win32' || process.platform === 'darwin' ? path.resolve(a).toLowerCase() === path.resolve(b).toLowerCase() : path.resolve(a) === path.resolve(b));
    if (target && from.length === 1 && same(target, from[0])) return;
    throw Object.assign(new Error(`${path.basename(from[0])} is in the Locker, so it is saved only back into it. To have a copy somewhere else, use Unlock or Send in the Locker.`), { code: 'LOCKER_ONLY' });
  };

  const describe = (id, entry) => {
    const { file } = entry;
    const pages = [];
    // A locked file's page tree can be out of sight (in an encrypted object stream): its pages come once it is unlocked.
    let count = 0;
    try { count = file.pageCount; } catch (err) { if (!file.locked) throw err; }
    for (let i = 0; i < count; i++) {
      const p = file.pageInfo(i);
      pages.push({ width: p.width, height: p.height, rotate: p.rotate });
    }
    return {
      id,
      name: entry.name,
      path: entry.path,
      size: file.buf.length,
      version: file.version,
      encrypted: file.encrypted,
      locked: file.locked,
      access: file.access,
      permissions: file.permissions,
      problem: file.securityProblem,
      repaired: file.repaired,
      title: file.info().title || '',
      pages,
    };
  };

  /** A file written from an open one, read as its source was: with the password it was unlocked with. */
  const reopen = (entry, bytes) => {
    const file = openPdf(bytes, { password: entry.password || '' });
    file.pages();
    return file;
  };
  /**
   * Whether a file opened here is one that cannot be read without its password (an owner password
   * alone does not make it so). Found by reading the file again with no password: once a file, and
   * kept, since its bytes do not change (a print of 500 pages of one file reads it once, not 500 times).
   */
  const passwordNeeded = new WeakMap();
  const needsPassword = (file) => {
    if (!file.encrypted) return false;
    if (passwordNeeded.has(file)) return passwordNeeded.get(file);
    let needed;
    try {
      // Through the module, not a copy taken at the start, so a check can count the readings.
      needed = pdfRead.openPdf(file.buf).locked;
    } catch {
      needed = true;
    }
    passwordNeeded.set(file, needed);
    return needed;
  };
  /** A file written from an open one, for the window: whole, or online the end of it that is new. */
  const handed = (entry, bytes) => {
    const { buf } = entry.file;
    if (online && bytes.length > buf.length && buf.equals(bytes.subarray(0, buf.length))) return { tail: new Uint8Array(bytes.subarray(buf.length)) };
    return { bytes: new Uint8Array(bytes) };
  };
  /** The password of the protected file the pages named come from, to read again what is made of them. */
  const passwordOf = (pages) => (pages || []).map((p) => open.get(p.source)).find((e) => e?.file.security)?.password || '';

  return {
    /** Read a PDF (from disk, or bytes a window holds) and keep it for its window. */
    open: async ({ path: file = null, bytes = null, name = '' }, win) => {
      const label = name || (file ? path.basename(file) : 'This file');
      const data = bytes ? Buffer.from(bytes) : await readPdf(file);
      let pdf;
      try {
        pdf = openPdf(data);
        if (!pdf.locked) pdf.pages();
      } catch (err) {
        throw readFailure(err, label);
      }
      const id = `p${next++}`;
      const entry = { file: pdf, path: file || null, name: label, owner: win?.id ?? null, password: '' };
      open.set(id, entry);
      watch(win);
      return describe(id, entry);
    },

    /**
     * A protected file opened with its password (the user's or the owner's):
     * read from then on decrypted, the password held with it in memory. A
     * password that is not right answers `wrong`, the file as it was.
     */
    unlock: ({ id, password }) => {
      const entry = get(id);
      const access = entry.file.unlock(String(password ?? ''));
      if (!access) return { ...describe(id, entry), wrong: true };
      entry.password = String(password ?? '');
      try {
        entry.file.pages();
      } catch (err) {
        throw readFailure(err, entry.name);
      }
      return describe(id, entry);
    },

    close: ({ id }) => ({ closed: open.delete(id) || compressing.delete(id) }),

    /**
     * The pages as they stand, as one PDF for Office's print dialog (B9): the file's own pages, not
     * pictures of them. `locked` says one of them is in the Locker: the print service then hands them
     * to the printer from memory, and never writes a PDF of them outside the Locker.
     *
     * Pages from a file that opens only with its password, opened with it in this window, go to the
     * dialog unprotected: the dialog counts them, cuts out the pages asked for and draws page one, and
     * none of that can be done to a file it has no password for. `passwordProtected` says so, and the
     * print service then writes no PDF of them (the dialog's Save as PDF would be a copy without the
     * password).
     */
    printPages: async ({ pages, title }) => {
      const items = (pages || []).map((p) => ({ file: get(p.source).file, page: Number(p.page), rotate: p.rotate }));
      if (!items.length) throw new Error('There is nothing to print.');
      // Asked once for each file the pages come from, not once a page.
      const passwordProtected = [...new Set(items.map((item) => item.file))].some(needsPassword);
      const own = !online && !passwordProtected && open.get(pages[0].source)?.updated && wholeSource(items);
      const bytes = own ? items[0].file.buf : assemble(items, { title, still: online, ...(passwordProtected ? { security: null } : {}) });
      return { bytes: new Uint8Array(bytes), locked: lockedSources(pages).length > 0, passwordProtected };
    },

    /**
     * A new PDF of the pages named, in order: [{ source, page, rotate }],
     * `page` 0-based and `rotate` the page's rotation in degrees. Written to
     * `path` when one is given (whole or not at all), else handed back.
     */
    assemble: async ({ pages, path: target = null, title }) => {
      staysInLocker(pages, target);
      const items = (pages || []).map((p) => ({ file: get(p.source).file, page: Number(p.page), rotate: p.rotate }));
      // A recognised file saved as it is: its bytes, the text layer appended to the original.
      const own = (pages || []).length && open.get(pages[0].source)?.updated && wholeSource(items)
        && (title === undefined || title === null || title === items[0].file.info().title);
      const bytes = own ? items[0].file.buf : assemble(items, { title });
      if (!target) return { bytes: new Uint8Array(bytes), size: bytes.length };
      await writeOut(target, bytes);
      return { path: target, size: bytes.length };
    },

    /**
     * Recognise Text's answer written into the file: an invisible text layer
     * on the pages named ([{ page, lines: [{ words: [{ text, x, y, width,
     * size, angle }] }] }], in each page's own coordinates) as an
     * incremental update. The result is a new source beside the old one,
     * which stays open for Undo.
     */
    addText: ({ id, pages }, win) => {
      const entry = get(id);
      const { bytes, pages: written } = addTextLayer(entry.file, pages || []);
      const file = reopen(entry, bytes);
      const newId = `p${next++}`;
      const added = { file, path: entry.path, name: entry.name, owner: entry.owner ?? win?.id ?? null, updated: true, password: entry.password };
      open.set(newId, added);
      return { ...describe(newId, added), written, bytes: new Uint8Array(bytes) };
    },

    /** The comments on every page of an open PDF, whoever wrote them. */
    annotations: ({ id }) => readAnnotations(get(id).file),

    /**
     * Comments added, answered, resolved, changed or deleted, written as an
     * incremental update signed by the account at the keyboard (or the
     * author given). A new source, the old one kept for Undo; its comments
     * come back with it.
     */
    annotate: ({ id, changes, author }, win) => {
      const entry = get(id);
      const { bytes, added: made } = annotate(entry.file, changes || {}, { author: author || userName() });
      const file = reopen(entry, bytes);
      const newId = `p${next++}`;
      const added = { file, path: entry.path, name: entry.name, owner: entry.owner ?? win?.id ?? null, updated: true, password: entry.password };
      open.set(newId, added);
      return { ...describe(newId, added), added: made, annotations: readAnnotations(file), fields: readFields(file), ...handed(entry, bytes) };
    },

    /**
     * Each match of `query` on a page as QuadPoints, measured on the page's own
     * glyphs. `count` lets the window see whether this agrees with what it found.
     */
    matchQuads: ({ source, page, query }) => {
      const { text, boxes, unsure } = pageGlyphs(get(source).file, page);
      const matches = unsure ? [] : findAll(text, query);
      return { count: matches.length, unsure, quads: matches.flatMap((m) => quadsOf(boxes, m.start, m.end)) };
    },

    /**
     * The pictures under the redaction marks of the sources named that only
     * the window can decode (JPEG): each with its bytes and the pixels the
     * marks cover, for the window to hand back decoded.
     */
    redactPlan: ({ sources }) => (sources || []).flatMap((id) => {
      const entry = get(id);
      return redactionPlan(entry.file).map((p) => ({ ...p, source: id, data: new Uint8Array(p.data) }));
    }),

    /**
     * Apply the redaction marks: each source's marked pages rewritten with
     * what the marks covered removed, and the window's pages written whole
     * to `path` as a new file, or handed back without one. `images`: { [source]: { [key]: { width, height, data } } }.
     */
    redact: async ({ pages, path: target = null, images = {}, title }) => {
      staysInLocker(pages, target);
      const { bytes, ...summary } = redactWindow(pages, images, title);
      if (!target) return { bytes: new Uint8Array(bytes), size: bytes.length, ...summary };
      await writeOut(target, bytes);
      return { path: target, size: bytes.length, ...summary };
    },

    /**
     * What applying would do, before anything is saved: the counts by kind of
     * what goes besides the pages' content (bookmarks, comments, the title),
     * the words searched for, and the pictures that would be left off each
     * page of the window because they cannot be painted out.
     */
    redactPreview: ({ pages, images = {}, title }) => {
      const { bytes, ...summary } = redactWindow(pages, images, title);
      return { ...summary, size: bytes.length };
    },

    /**
     * Reduce File Size, first step: the window's pages as one file, and its
     * pictures shown at more than `dpi`, each with its bytes (a JPEG's own,
     * or its samples) and the size it needs, for the window to encode.
     */
    compressPlan: ({ pages, dpi }) => {
      const items = (pages || []).map((p) => ({ file: get(p.source).file, page: Number(p.page), rotate: p.rotate }));
      // The pages as one file, read (a protected one with its password) for both steps.
      const whole = wholeSource(items) ? items[0].file : openPdf(assemble(items), { password: passwordOf(pages) });
      const token = `c${next++}`;
      whole.lockedPages = lockedSources(pages).length ? pages : null;
      compressing.set(token, whole);
      return { token, size: whole.buf.length, plan: compressPlan(whole, { dpi }).map((p) => ({ ...p, data: new Uint8Array(p.data) })) };
    },

    /** Reduce File Size, second step: the pictures handed back, the file written whole to `path`, or handed back without one. */
    compress: async ({ token, dpi, images = {}, path: target = null }) => {
      const whole = compressing.get(token);
      if (!whole) throw Object.assign(new Error('That PDF is no longer open.'), { code: 'pdf-gone' });
      compressing.delete(token);
      if (whole.lockedPages) staysInLocker(whole.lockedPages, target);
      const given = Object.fromEntries(Object.entries(images).map(([k, v]) => [k, { ...v, data: Buffer.from(v.data) }]));
      const { bytes, replaced, before } = compressPdf(whole, { dpi, images: given });
      if (!target) return { bytes: new Uint8Array(bytes), before, after: bytes.length, replaced };
      await writeOut(target, bytes);
      return { path: target, before, after: bytes.length, replaced };
    },

    /** An open PDF's bookmarks (each with its page), its pages' labels, and its links. */
    navigation: ({ id }) => {
      const { file } = get(id);
      const labels = pageLabels(file);
      return { outline: outlinePages(file), labels: labels ? labels.map(labelText) : null, links: readLinks(file) };
    },

    /** The fields of an open PDF's form, with their values and where their widgets are. */
    fields: ({ id }) => readFields(get(id).file),

    /**
     * Form values written, as an incremental update with the appearances
     * other readers show: { [fieldId or name]: value }. A new source, the old
     * one kept for Undo.
     */
    fill: ({ id, values }, win) => {
      const entry = get(id);
      const { bytes, changed } = fillFields(entry.file, values || {});
      const file = reopen(entry, bytes);
      const newId = `p${next++}`;
      const added = { file, path: entry.path, name: entry.name, owner: entry.owner ?? win?.id ?? null, updated: true, password: entry.password };
      open.set(newId, added);
      return { ...describe(newId, added), changed, annotations: readAnnotations(file), fields: readFields(file), ...handed(entry, bytes) };
    },

    /**
     * Check box fields made where a scanned form's tick boxes are (Find
     * Fields): [{ page, rect, name, checked }], as an incremental update. A
     * new source, the old one kept for Undo.
     */
    addCheckboxes: ({ id, boxes }, win) => {
      const entry = get(id);
      const { bytes, added: made } = addCheckboxes(entry.file, boxes || []);
      const file = reopen(entry, bytes);
      const newId = `p${next++}`;
      const added = { file, path: entry.path, name: entry.name, owner: entry.owner ?? win?.id ?? null, updated: true, password: entry.password };
      open.set(newId, added);
      return { ...describe(newId, added), added: made, annotations: readAnnotations(file), fields: readFields(file), bytes: new Uint8Array(bytes) };
    },

    /** The words on one page of an open PDF, as its content draws them. */
    text: ({ id, page }) => get(id).file.pageText(Number(page) || 0),

    /** A file on disk read and described without keeping it: for the checks, and for a page count before inserting. */
    inspect: async ({ path: file, password = '' }) => {
      const pdf = openPdf(readPdfSync(file), { password });
      return {
        pages: pdf.locked ? [] : Array.from({ length: pdf.pageCount }, (_, i) => ({ ...pdf.pageInfo(i), text: pdf.pageText(i) })),
        encrypted: pdf.encrypted,
        locked: pdf.locked,
        access: pdf.access,
        title: pdf.info().title || '',
      };
    },
  };
}
