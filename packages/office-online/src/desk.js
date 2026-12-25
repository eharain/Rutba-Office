// One person at work: their windows, the documents open in them, the engine
// that holds those documents, their scratch folder, pictures and settings.
//
// Everything a window asks for is looked up here, on its own person's desk,
// so an id of somebody else's is simply an id that is not there. The office
// (index.js) keeps the desks apart and calls `tick`, the one clock everything
// that happens by time goes by: leases, recovery copies, windows left behind.

import fs from 'node:fs';
import path from 'node:path';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { calls } from './calls.js';
import { Engine } from './engine.js';
import { DESKTOP_ONLY, NOT_THERE, OnlineError, isKnown, refuse } from './errors.js';
import { randomId } from './names.js';
import { APPS, rowFor } from './policy.js';
import { Scratch } from './scratch.js';
import { Turns } from './turns.js';
import { pack } from './wire.js';

const STOPPED = new Set(['engine-stopped', 'timed-out', 'too-large']);
const RECENT_MOST = 40;

const isObject = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
/** What a plain field may be. Null and undefined always pass: the desktop's own calls send them. */
const FITS = {
  text: (v) => typeof v === 'string',
  number: (v) => typeof v === 'number' && Number.isFinite(v),
  flag: (v) => typeof v === 'boolean',
  list: Array.isArray,
  object: isObject,
  bytes: (v) => v instanceof Uint8Array,
  any: () => true,
};

/**
 * An op that has the engine read a file it names by a path: a list for a chart or a table, or a screen
 * recording. A window online has no paths, so none is right. (The `path` of another op is a line that is drawn.)
 */
const readsAPath = (op) => Boolean(op?.source && (op.source.path !== undefined || op.source.kind === 'csv')) || (op?.op === 'addMedia' && op.path !== undefined && op.path !== null);

export class Desk {
  /** `office` is what index.js shares between the desks: parts, limits, data, mount, version, log and `mayStart`. */
  constructor({ person, office }) {
    this.person = person;
    this.office = office;
    this.limits = office.limits;
    this.scratch = new Scratch({ data: office.data, person: person.id });
    this.windows = new Map();
    this.fetches = 0; // files on their way out of storage
    this.opening = new Map(); // a stored file's id -> what markOpening made, while a window is opening it
    this.docs = new Map(); // the engine's id -> { id, win, kind, entry, kept }
    this.orphans = new Set(); // made by one window for another to take up
    this.blobs = new Map();
    this.held = 0;
    this.prints = new Map();
    this.waiting = 0;
    this.numbers = 0;
    this.engine = null;
    this.engineSince = 0;
    this.idleSince = Date.now();
    this.copiedAt = Date.now();
    this.settings = null;
    this.saving = Promise.resolve();
  }

  /* ── the engine ─────────────────────────────────────────────────────── */

  async working() {
    if (this.engine && !this.engine.ended) return this.engine;
    const { store } = await this.mine();
    if (this.engine && !this.engine.ended) return this.engine;
    this.office.mayStart();
    const engine = new Engine({
      scratch: this.scratch,
      person: this.person,
      settings: { ...store },
      limits: this.limits,
      mount: this.office.mount,
      version: this.office.version,
      keep: (file, bytes) => this.keep(file, bytes),
      log: this.office.log,
    });
    this.engine = engine;
    this.engineSince = Date.now();
    this.copiedAt = Date.now();
    engine.on('hold', (m) => this.hold(m));
    engine.on('release', (m) => this.letGo(m.id));
    engine.on('setting', (m) => this.setSetting(m.key, m.value).catch(() => {}));
    engine.on('gone', ({ code }) => {
      if (this.engine !== engine) return;
      this.engine = null;
      const lost = [...this.docs.values()];
      this.docs.clear();
      this.orphans.clear();
      for (const doc of lost) this.releaseLease(doc.entry);
      this.sweep();
      for (const win of new Set(lost.map((d) => d.win).filter(Boolean))) this.tell(win, 'online:engine-stopped', { code });
    });
    return engine;
  }

  /** A call about a PDF of this window. The engine knows which window has each open, and says of any other that it is not there. */
  async pdf(name, args, win, how = {}) {
    if (win.barred && name === 'open') refuse('forbidden', win.barred);
    const engine = await this.working();
    // The window may have gone while the engine started: nobody would let go of what it opens now.
    if (win.ending) refuse('window-gone', 'This window was closed.');
    win.pdfs = true;
    return engine.pdf(name, args, win.n, how);
  }

  async ask(name, args, win = null, how = {}) {
    return (await this.working()).call(name, args, win?.n ?? null, how);
  }

  /** The copies of unsaved work are brought up to date: before a file is read, and by the clock. */
  async copyNow() {
    this.copiedAt = Date.now();
    if (this.engine && !this.engine.ended && this.docs.size) await this.engine.call('autosave', { now: true }, null, { long: true });
  }

  /* ── pictures and pages to print ────────────────────────────────────── */

  hold({ id, bytes, type, name, options = {}, owner }) {
    const { group = null, generation = null } = options;
    if (group) for (const [old, b] of this.blobs) if (b.owner === owner && b.group === group && b.generation !== generation) this.letGo(old);
    this.letGo(id);
    this.blobs.set(id, { bytes: Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength), type: String(type || 'application/octet-stream'), name, group, generation, owner });
    this.held += bytes.byteLength;
    for (const old of this.blobs.keys()) {
      if (this.held <= this.limits.pictures || old === id) break;
      this.letGo(old);
    }
  }

  letGo(id) {
    const b = this.blobs.get(id);
    if (b) this.held -= b.bytes.length;
    this.blobs.delete(id);
  }

  /** A page laid out for the browser's own print window, fetched once or twice and then forgotten. */
  holdPrint(job) {
    const id = randomId();
    this.prints.set(id, { ...job, at: Date.now() });
    for (const old of this.prints.keys()) if (this.prints.size > 4) this.prints.delete(old);
    return id;
  }

  /* ── settings and recent files ──────────────────────────────────────── */

  async mine() {
    this.settings ||= (async () => {
      const got = (await this.office.settings.get({ person: this.person })) || {};
      const store = Object.assign(Object.create(null), isObject(got.store) ? got.store : {});
      return { store, recent: Array.isArray(got.recent) ? got.recent.filter((r) => typeof r?.id === 'string') : [] };
    })();
    try {
      return await this.settings;
    } catch (err) {
      this.settings = null;
      throw err;
    }
  }

  async writeSettings() {
    const { store, recent } = await this.mine();
    const settings = { store: { ...store }, recent };
    const next = this.saving.then(() => this.office.settings.set({ person: this.person, settings }));
    this.saving = next.catch(() => {});
    return next;
  }

  async setSetting(key, value) {
    const { store } = await this.mine();
    if (!key || key.length > 200) refuse('bad-request', 'That setting has no name.');
    const had = Object.hasOwn(store, key);
    const old = store[key];
    if (value === undefined) delete store[key];
    else store[key] = value;
    if (JSON.stringify(store).length > this.limits.settings) {
      if (had) store[key] = old;
      else delete store[key];
      refuse('full', 'Your settings take more room than the online version keeps.');
    }
    await this.writeSettings();
  }

  async addRecent({ id, name }, app) {
    const mine = await this.mine();
    mine.recent = [{ id, name, app, at: Date.now() }, ...mine.recent.filter((r) => r.id !== id)].slice(0, RECENT_MOST);
    await this.writeSettings();
  }

  /* ── windows ────────────────────────────────────────────────────────── */

  /** Whether the person may use an app: asked again when the last answer is old. Throws in the host's words. */
  async mayUse(app) {
    const said = await this.office.part('access').may({ person: this.person, app });
    if (said !== true) refuse('forbidden', said?.message || `You cannot use ${APPS[app].name} here.`);
  }

  async openWindow(app) {
    if (!Object.hasOwn(APPS, app)) refuse('bad-request', 'There is no such app.');
    await this.mayUse(app);
    if (this.windows.size >= this.limits.windows) {
      const left = [...this.windows.values()].find((w) => !this.isThere(w));
      if (left) await this.leave(left);
      else refuse('too-many', 'You have too many windows open. Close one and try again.');
    }
    const now = Date.now();
    const win = { id: randomId(), n: ++this.numbers, app, stream: null, queue: [], goneAt: now, asksUntil: 0, askedAt: now, barred: null, ending: null, copy: null, turns: new Turns() };
    this.windows.set(win.id, win);
    // The engine loads while the page does. One that cannot start says so to the first call that needs it.
    if (APPS[app].make) this.working().catch(() => {});
    return win;
  }

  windowOf(id) {
    return this.windows.get(id) || refuse('window-gone', 'This window was closed on the server. Open the file again from your files.');
  }

  /** Whether the window's page is still open: listening, or out of sight and asking now and then. */
  isThere(win) {
    return Boolean(win.stream) || win.asksUntil > Date.now();
  }

  /** Whether the window's page has gone, or goes within the moment a tab just closed takes to be missed. */
  async isGoing(win, { within = 1500 } = {}) {
    const end = Date.now() + within;
    while (this.isThere(win) && !win.ending) {
      if (Date.now() >= end) return false;
      await new Promise((r) => { setTimeout(r, 50); });
    }
    return true;
  }

  /** The page is listening. What was said while it was away is said now. */
  listen(win, stream) {
    win.stream?.end();
    win.stream = stream;
    win.goneAt = null;
    for (const m of win.queue.splice(0)) stream.send(m);
    if (stream.asks) return;
    // The newest line goes last, so the first of too many is the oldest.
    this.windows.delete(win.id);
    this.windows.set(win.id, win);
    const open = [...this.windows.values()].filter((w) => w.stream && !w.stream.asks);
    for (const w of open.slice(0, Math.max(0, open.length - this.limits.lines))) {
      w.stream.asks = true;
      w.stream.send({ event: 'online:ask' });
      w.stream.end();
    }
  }

  /** The page stopped listening: its unsaved work is copied at once, and the window waits a while for it. */
  unheard(win, stream) {
    if (win.stream !== stream) return;
    win.stream = null;
    win.goneAt = Date.now();
    win.asksUntil = stream.asks ? win.goneAt + this.limits.asksMs : 0;
    // A page that only asks now and then is not one that was lost.
    if (!stream.asks) this.copyNow().catch(() => {});
  }

  tell(win, event, data) {
    if (win.stream) win.stream.send({ event, data });
    else if (win.queue.length < 100) win.queue.push({ event, data });
  }

  /** The page has gone without closing its document: a recovery copy stays. */
  leave(win) {
    return this.#endWindow(win, 'leaveWindow');
  }

  /** The person closed the window, and answered for what was not saved. */
  shut(win) {
    if (win.copy) this.scratch.dropCopy(win.copy);
    win.copy = null;
    return this.#endWindow(win, 'closeWindow');
  }

  /** Asked twice, the second waits for the first: a file is free only when its window is done with. */
  #endWindow(win, how) {
    win.ending ||= this.#windUp(win, how);
    return win.ending;
  }

  async #windUp(win, how) {
    this.windows.delete(win.id);
    win.stream?.end();
    const mine = [...this.docs.values()].filter((d) => d.win === win);
    if (mine.length && this.engine && !this.engine.ended) {
      try {
        await this.engine.call(how, win.n, null, { long: true });
      } catch (err) {
        if (!isKnown(err)) this.office.log(`closing a window: ${err.message}`);
      }
    }
    // The PDFs it had open are only copies: their going needs no waiting for, and an engine that has ended has none.
    if (win.pdfs && this.engine && !this.engine.ended) this.engine.pdf('leave', {}, win.n).catch(() => {});
    for (const doc of mine) this.forget(doc);
    for (const [id, b] of this.blobs) if (b.owner === win.n) this.letGo(id);
    this.sweep();
    if (!this.windows.size) this.idleSince = Date.now();
  }

  /* ── documents, their files and their leases ────────────────────────── */

  docOf(win, id) {
    const doc = typeof id === 'string' ? this.docs.get(id) : null;
    return doc && doc.win === win ? doc : refuse('not-found', 'That document is not open in this window.');
  }

  addDoc(win, meta, entry = null, kept = null) {
    const doc = { id: meta.id, kind: meta.kind, win, entry, kept };
    this.docs.set(meta.id, doc);
    return doc;
  }

  forget(doc) {
    this.docs.delete(doc.id);
    this.releaseLease(doc.entry);
  }

  /** A file out of storage is in this server's memory whole: only so many at once. The caller says when it has gone on. */
  fetching() {
    if (this.fetches >= this.limits.fetches) refuse('too-many', 'Too many files are being fetched at once. Try again in a moment.');
    this.fetches += 1;
    let done = false;
    return () => {
      if (!done) this.fetches -= 1;
      done = true;
    };
  }

  room() {
    if (this.docs.size + this.orphans.size >= this.limits.documents) refuse('too-many', 'You have too many documents open. Close one and try again.');
  }

  async takeLease(entry) {
    if (entry.lease && !entry.lease.lost) return;
    const got = await this.office.part('leases').take({ person: this.person, id: entry.id });
    if (!got?.lease) {
      const own = got?.heldBy?.id === this.person.id;
      refuse('held', own
        ? 'You have this file open somewhere else. Close it there first, or try again in a few minutes.'
        : `${got?.heldBy?.name || 'Somebody else'} is working on this file. You can open it when they have closed it.`);
    }
    const now = Date.now();
    entry.lease = { lease: got.lease, until: got.until, renewAt: now + (got.until - now) / 3, lost: false };
  }

  /** Nobody need wait for it. Who hands the file straight to a window does. */
  releaseLease(entry) {
    const lease = entry?.lease;
    if (!lease) return undefined;
    entry.lease = null;
    return lease.lost ? undefined : this.office.part('leases').release({ person: this.person, id: entry.id, lease: lease.lease }).catch(() => {});
  }

  /** `may` is false when it is known that the person may no longer change the file, and not only that somebody else could. */
  loseLease(entry, may = null) {
    if (!entry.lease || entry.lease.lost) return;
    entry.lease.lost = true;
    for (const doc of this.docs.values()) if (doc.entry === entry && doc.win) this.tell(doc.win, 'online:lease-lost', { id: doc.id, name: entry.name, may });
  }

  /** Whether the person may still change a file they no longer hold: null when that cannot be told now. */
  async mayStill(entry) {
    try {
      return (await this.office.part('storage').stat({ person: this.person, id: entry.id })).may !== 'view';
    } catch (err) {
      return err.code === 'not-found' || err.code === 'forbidden' ? false : null;
    }
  }

  async #renew(entry, now) {
    const { lease } = entry;
    lease.renewAt = now + Math.max(1000, (lease.until - now) / 3);
    try {
      const got = await this.office.part('leases').renew({ person: this.person, id: entry.id, lease: lease.lease });
      if (entry.lease !== lease) return;
      if (!got) this.loseLease(entry, await this.mayStill(entry));
      else Object.assign(lease, { until: got.until, renewAt: Date.now() + (got.until - Date.now()) / 3 });
    } catch {
      /* no answer is not a no: asked again until the lease runs out */
    }
  }

  /** The window of this person's that has a stored file open, if any. */
  openIn(id) {
    return [...this.docs.values()].find((d) => d.entry?.kind === 'f' && d.entry.id === id) || null;
  }

  /** Whether a file has changes here that are not saved: in a window, or, `kept`, in a copy kept of one that is gone. */
  async unsaved(id, { kept = false } = {}) {
    if (kept && this.recoverable().some((e) => this.scratch.sourceOf(e)?.id === id)) return true;
    const doc = this.openIn(id);
    if (!doc || !this.engine || this.engine.ended) return false;
    // A window that closes meanwhile has nothing more to say.
    return (await this.engine.call('meta', { id: doc.id }, doc.win?.n ?? null).catch(() => null))?.dirty === true;
  }

  /** A file on its way into a window. It has its lease already and no document yet; `done` says that it is in, or was let go. */
  markOpening(id, win) {
    const mark = { win };
    mark.over = new Promise((resolve) => {
      mark.done = () => {
        if (this.opening.get(id) === mark) this.opening.delete(id);
        resolve();
      };
    });
    this.opening.set(id, mark);
    return mark;
  }

  /**
   * What stands in the way of `win` having a stored file: the document or the opening of another window of
   * this person's, or null. A window whose page has gone, a reload above all, gives the file up at once, and
   * one just closed is heard to go a moment later, so it is given that moment.
   */
  async heldBy(id, win) {
    for (;;) {
      const other = this.openIn(id) || this.opening.get(id);
      if (!other) return null;
      if (other.win === win || !(await this.isGoing(other.win))) return other;
      await this.leave(other.win);
      await other.over;
    }
  }

  /** The engine saves a file: the storage part has it before the document counts as saved. Answers the path it is under. */
  async keep(file, bytes) {
    const entry = this.scratch.entryAt(file) || refuse('not-found', NOT_THERE);
    if (bytes.byteLength > this.limits.file) refuse('too-large', 'This file has grown larger than the online version keeps.');
    const storage = this.office.part('storage');
    if (entry.kind === 'f') {
      if (!entry.lease || entry.lease.lost) refuse('lease-lost', 'This file is no longer held for you, so it was not saved. Use Save As to keep your work in a new file.');
      try {
        const stored = await storage.save({ person: this.person, id: entry.id, bytes, base: entry.version, lease: entry.lease.lease });
        entry.version = stored.version;
        this.scratch.write();
      } catch (err) {
        if (err?.code === 'lease-lost') this.loseLease(entry);
        if (err?.code === 'forbidden' || err?.code === 'not-found') this.loseLease(entry, false);
        throw err;
      }
      return file;
    }
    const stored = await this.keepNew(entry.name, bytes, entry.folder);
    Object.assign(entry, { kind: 'f', id: stored.id, folder: null, version: stored.version });
    const at = this.scratch.rename(entry, stored.name);
    this.scratch.write();
    // Nobody else knows the file yet. If the lease cannot be had now, the next save says so.
    await this.takeLease(entry).catch(() => { entry.lease = null; });
    return at;
  }

  /** Bytes kept as a new file, in a folder the person chose or in their own top one. */
  async keepNew(name, bytes, folder = null) {
    if (bytes.byteLength > this.limits.file) refuse('too-large', 'This file is larger than the online version keeps.');
    const storage = this.office.part('storage');
    return storage.create({ person: this.person, folder: folder || (await storage.root({ person: this.person })).id, name, bytes });
  }

  /** A stored file, an earlier version or bytes of one, written where the engine can read it. */
  place(entry, bytes) {
    this.scratch.ready(entry);
    fs.writeFileSync(this.scratch.pathOf(entry), bytes, { mode: 0o600 });
    return this.scratch.pathOf(entry);
  }

  /** Scratch copies no document uses and no recovery copy names go. Files made for a window to open stay until the desk is cleared. */
  sweep() {
    const used = new Set([...this.docs.values()].map((d) => d.entry).filter(Boolean));
    const named = new Set(this.scratch.kept().map((e) => this.scratch.dirOf(e.path)).filter(Boolean));
    for (const entry of [...this.scratch.entries.values()]) {
      if (used.has(entry) || entry.busy || entry.kind === 't') continue;
      this.releaseLease(entry);
      if (named.has(entry.dir)) this.scratch.empty(entry);
      else this.scratch.drop(entry);
    }
  }

  /** The recovery copies of documents that are not open now, newest first. */
  recoverable() {
    const live = (e) => (e.own ? [...this.windows.values()].some((w) => w.copy === e.file) : [...this.docs.values()].some((d) => {
      if (d.kept === e.file) return true;
      const [id, made] = String(e.file).replace(/\..*$/, '').split('-');
      return id === d.id && parseInt(made, 36) >= this.engineSince;
    }));
    return this.scratch.kept().filter((e) => !live(e)).sort((a, b) => b.at - a.at);
  }

  keptFrom(token, { id }) {
    return this.recoverable().find((e) => this.scratch.keptId(e) === id) || refuse('not-found', 'That recovery copy is no longer there.');
  }

  /* ── calls ──────────────────────────────────────────────────────────── */

  /** The fields of a payload a call looks at, each of the kind its row says. */
  #fields(row, given, win) {
    const payload = isObject(given) ? given : {};
    const args = Object.create(null);
    for (const [field, kind] of Object.entries(row.args)) {
      const v = payload[field];
      if (kind === 'doc') {
        args[field] = this.docOf(win, v).id;
        continue;
      }
      if (kind === 'orphan') {
        if (typeof v !== 'string' || !this.orphans.has(v)) refuse('not-found', 'That document is no longer waiting to be opened.');
        args[field] = v;
        continue;
      }
      if (v === undefined || v === null) {
        if (v === null) args[field] = null;
        continue;
      }
      if (!(FITS[kind] || FITS.text)(v)) refuse('bad-request', `The call's ${field} is not what it should be.`);
      args[field] = v;
    }
    if (row.open) for (const k of Object.keys(payload)) if (!(k in args) && k !== '__proto__') args[k] = payload[k];
    return { ...args };
  }

  /** One call of a window's, answered as a parcel. */
  async call(win, group, name, payload) {
    const row = rowFor(group, name, win.app);
    if (!row || row.by === 'page') refuse('desktop-only', DESKTOP_ONLY);
    if (this.waiting >= this.limits.waiting) refuse('too-many', 'Too many things are being done at once. Try again in a moment.');
    this.waiting += 1;
    const after = [];
    try {
      const args = this.#fields(row, payload, win);
      if (name === 'apply' && args.ops?.some(readsAPath)) refuse('desktop-only', DESKTOP_ONLY);
      const value = row.by === 'engine' ? await this.ask(row.call || name, args, win, row)
        : row.by === 'pdf' ? await this.pdf(name, args, win, row)
          : await calls[group][name]({ desk: this, win, row, after }, args);
      return this.parcel(value);
    } catch (err) {
      throw this.said(err, `${group}.${name}`);
    } finally {
      this.waiting -= 1;
      for (const run of after) run();
    }
  }

  /** Work asked for without a window. It counts as a call, and its errors are said like one's. */
  async aside(what, run) {
    if (this.waiting >= this.limits.waiting) refuse('too-many', 'Too many things are being done at once. Try again in a moment.');
    this.waiting += 1;
    try {
      return await run();
    } catch (err) {
      throw this.said(err, what);
    } finally {
      this.waiting -= 1;
      if (!this.windows.size) this.idleSince = Date.now();
      this.sweep();
    }
  }

  parcel(value) {
    return pack(value === undefined ? null : value, {
      text: (s) => {
        const out = this.scratch.shows(s);
        if (out === null) throw new Error('an answer would have shown where the files are kept');
        return out;
      },
    });
  }

  /** An error as the person may read it. What is not ours or the engine's is logged and said in one sentence. */
  said(err, what) {
    if (err?.code === 'ERR_ACCESS_DENIED') return new OnlineError('desktop-only', DESKTOP_ONLY);
    if (isKnown(err) || err?.engine) {
      if (err.engine && !isKnown(err) && /^E[A-Z]{2,}$/.test(err.code || '')) this.office.log(`${what}: ${err.code}`);
      const message = this.scratch.shows(String(err.message), { words: true }) ?? 'That did not work.';
      return new OnlineError(isKnown(err) ? err.code : 'failed', message);
    }
    this.office.log(`${what}: ${err?.stack || err}`);
    return new OnlineError('failed', 'That did not work. Try again.');
  }

  /* ── the clock ──────────────────────────────────────────────────────── */

  tick(now = Date.now()) {
    const { limits } = this;
    for (const win of [...this.windows.values()]) {
      if (win.goneAt && now - win.goneAt > limits.graceMs) {
        this.leave(win).catch((err) => this.office.log(`leaving a window: ${err.message}`));
        continue;
      }
      if (now - win.askedAt > limits.accessMs) {
        win.askedAt = now;
        this.mayUse(win.app).then(
          () => { if (win.barred) { win.barred = null; this.tell(win, 'online:allowed', {}); } },
          (err) => {
            // Only a plain no counts. A part that did not answer is asked again.
            if (err.code !== 'forbidden' || win.barred) return;
            win.barred = err.message;
            this.tell(win, 'online:barred', { message: err.message });
          },
        );
      }
    }
    for (const entry of this.scratch.entries.values()) {
      if (!entry.lease || entry.lease.lost) continue;
      if (now >= entry.lease.until) this.loseLease(entry);
      else if (now >= entry.lease.renewAt) this.#renew(entry, now);
    }
    if (now - this.copiedAt > limits.autosaveMs && this.engine && !this.engine.ended && this.docs.size) {
      this.copiedAt = now;
      this.engine.call('autosave', {}, null, { long: true }).catch((err) => { if (!STOPPED.has(err.code)) this.office.log(`recovery copies: ${err.message}`); });
    }
    for (const [id, job] of this.prints) if (now - job.at > 5 * 60 * 1000) this.prints.delete(id);
  }

  /** Nobody is here, and nobody has been for a while: the desk can be cleared. */
  idle(now = Date.now()) {
    return !this.windows.size && !this.waiting && now - this.idleSince > this.limits.idleMs;
  }

  async close() {
    for (const win of [...this.windows.values()]) await this.leave(win);
    await this.saving;
    const { engine } = this;
    this.engine = null;
    await engine?.stop();
    for (const entry of this.scratch.entries.values()) this.releaseLease(entry);
    removeTree(this.scratch.files, { retries: 5 });
  }
}
