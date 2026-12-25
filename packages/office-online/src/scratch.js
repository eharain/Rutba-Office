// One person's folder on the server.
//
// The document engine works on files, so each file it is given has a scratch
// copy in a folder of its own with a random name, and this is the table from
// those folders to what they stand for. A window sees the tokens; the engine
// sees the paths; nothing else ever has both.
//
// The folder's own name carries a mark that comes from the person's id and is
// found nowhere else, so an answer about to show a path is caught by looking
// for one word.

import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { cleanName, diskName, fileToken, keptToken, newToken, randomId, tempToken, versionToken } from './names.js';

/**
 * Puts a finished file in another's place: the old one or the new one is there, never half of either.
 * Windows refuses while anything at all is reading the old one, a virus scanner above all, and lets go
 * a moment later, so it is asked again for up to a fifth of a second.
 */
export function moveOver(next, at) {
  for (let left = 20; ; left -= 1) {
    try {
      fs.renameSync(next, at);
      return;
    } catch (err) {
      if (!left || !['EPERM', 'EACCES', 'EBUSY'].includes(err.code)) throw err;
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 10);
    }
  }
}

/** Writes a small file of the server's own whole. */
export function putFile(at, data) {
  fs.writeFileSync(`${at}.new`, data, { mode: 0o600 });
  moveOver(`${at}.new`, at);
}

export const personKey = (id) => createHash('sha256').update(`rutba-office-online\n${id}`).digest('hex').slice(0, 32);

const escaped = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

export class Scratch {
  /** `data` is the server's data folder; `person` the id the host gave. What an earlier run left is cleared, but for what a recovery copy names. */
  constructor({ data, person }) {
    this.key = personKey(person);
    const root = path.join(data, 'people', this.key);
    fs.mkdirSync(root, { recursive: true, mode: 0o700 });
    this.root = fs.realpathSync.native(root);
    this.files = path.join(this.root, 'scratch');
    this.temp = path.join(this.files, 'tmp');
    this.recovery = path.join(this.root, 'recovery');
    this.pictures = path.join(this.root, 'pictures');
    this.table = path.join(this.root, 'files.json');
    this.entries = new Map();
    removeTree(this.files, { retries: 3 });
    for (const dir of [this.temp, this.recovery, this.pictures]) fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
    this.copies = this.#copiesThere();
    this.#remember();
    const parts = this.root.split(/[\\/]+/).filter(Boolean).map((p) => (encodeURI(p) === p ? escaped(p) : `(?:${escaped(p)}|${escaped(encodeURI(p))})`));
    this.shown = new RegExp(`(?:file:/*)?[\\\\/]*${parts.join('[\\\\/]+')}(?:[\\\\/]+scratch[\\\\/]+([0-9a-f]{12})(?:[\\\\/]+|(?![0-9a-z])))?`, 'gi');
  }

  /** What the recovery copies of an earlier run came from: which stored file, and at which version. */
  #remember() {
    let known = {};
    try { known = JSON.parse(fs.readFileSync(this.table, 'utf8')); } catch { /* none yet */ }
    const named = new Set(this.#engineKept().map((e) => this.dirOf(e.path)).filter(Boolean));
    for (const [dir, e] of Object.entries(known)) if (named.has(dir) && e && typeof e === 'object') this.entries.set(dir, { ...e, dir });
    this.write();
  }

  /* The recovery copies of windows that keep their own document: this server writes them, beside the engine's. */

  /** Those of an earlier run whose bytes are there whole. A file that no line names was never finished, and goes. */
  #copiesThere() {
    let list = [];
    try { list = JSON.parse(fs.readFileSync(path.join(this.pictures, 'index.json'), 'utf8')); } catch { /* none yet */ }
    const there = (Array.isArray(list) ? list : []).filter((e) => {
      try { return /^[0-9a-f]{32}\.copy$/.test(e.file) && fs.statSync(path.join(this.pictures, e.file)).size === e.size; } catch { return false; }
    });
    const named = new Set(['index.json', ...there.map((e) => e.file)]);
    for (const name of fs.readdirSync(this.pictures)) if (!named.has(name)) removeTree(path.join(this.pictures, name), { retries: 3 });
    return new Map(there.map((e) => [e.file, { ...e, own: true }]));
  }

  #writeCopies() {
    putFile(path.join(this.pictures, 'index.json'), JSON.stringify([...this.copies.values()]));
  }

  /** Bytes kept as a copy, in the place of the one of that name when there is one. `from` is the stored file it came from. */
  keepCopy({ file = null, kind, name, from = null, bytes }) {
    const next = { file: `${randomId()}.copy`, kind, name: cleanName(name), from, at: Date.now(), size: bytes.byteLength, own: true };
    putFile(path.join(this.pictures, next.file), bytes);
    this.copies.set(next.file, next);
    if (file) this.copies.delete(file);
    this.#writeCopies();
    if (file) removeTree(path.join(this.pictures, file), { retries: 3 });
    return next;
  }

  readCopy(entry) {
    return fs.readFileSync(path.join(this.pictures, entry.file));
  }

  dropCopy(file) {
    if (!this.copies.delete(file)) return false;
    this.#writeCopies();
    removeTree(path.join(this.pictures, file), { retries: 3 });
    return true;
  }

  /** The stored file a recovery copy came from, or null: a new one, or one made here. */
  sourceOf(kept) {
    if (!kept.own) return this.entryAt(kept.path);
    return kept.from ? { kind: 'f', ...kept.from } : null;
  }

  /** The recovery copies written, the engine's and those kept here. */
  kept() {
    return [...this.#engineKept(), ...this.copies.values()];
  }

  /** The engine's, as it lists them: read here so that the start page needs no engine. */
  #engineKept() {
    for (const name of ['index.json', 'index.json.bak']) {
      try {
        const list = JSON.parse(fs.readFileSync(path.join(this.recovery, name), 'utf8'));
        if (Array.isArray(list)) {
          return list.filter((e) => {
            try { return typeof e.file === 'string' && fs.statSync(path.join(this.recovery, path.basename(e.file))).size > 0; } catch { return false; }
          });
        }
      } catch { /* the other one, or none */ }
    }
    return [];
  }

  /** The token of a recovery copy, and its copy by token: only what is in the list is ever found. */
  keptId(entry) {
    return createHash('sha256').update(`${this.key}\n${entry.file}`).digest('hex').slice(0, 32);
  }

  write() {
    const out = {};
    for (const [dir, e] of this.entries) if (e.kind !== 'new') out[dir] = { kind: e.kind, id: e.id, name: e.name, version: e.version, base: e.base, readOnly: e.readOnly };
    putFile(this.table, JSON.stringify(out));
  }

  /** A folder for one file. `kind` is f (stored), v (an earlier version), new, or t (made here). */
  add({ kind, id = null, folder = null, name, version = null, readOnly = false }) {
    const dir = randomId().slice(0, 12);
    const entry = { dir, kind, id, folder, name: cleanName(name), base: diskName(name), version, readOnly };
    this.entries.set(dir, entry);
    this.ready(entry);
    if (kind !== 'new') this.write();
    return entry;
  }

  /** The folder an entry's copy is in, made again if it had gone. */
  ready(entry) {
    fs.mkdirSync(path.join(this.files, entry.dir), { recursive: true, mode: 0o700 });
  }

  pathOf(entry) {
    return path.join(this.files, entry.dir, entry.base);
  }

  /** The name the storage gave a file, taken as the scratch copy's too. */
  rename(entry, name) {
    entry.name = cleanName(name);
    entry.base = diskName(name);
    return this.pathOf(entry);
  }

  dirOf(file) {
    if (typeof file !== 'string') return null;
    const rel = path.relative(this.files, file).split(/[\\/]/);
    return rel.length === 2 && /^[0-9a-f]{12}$/.test(rel[0]) ? rel[0] : null;
  }

  entryAt(file) {
    const dir = this.dirOf(file);
    return dir ? this.entries.get(dir) || null : null;
  }

  drop(entry) {
    if (!entry || !this.entries.delete(entry.dir)) return;
    removeTree(path.join(this.files, entry.dir), { retries: 3 });
    if (entry.kind !== 'new') this.write();
  }

  /** An entry whose copy goes but whose name is still needed: a recovery copy came from it. */
  empty(entry) {
    if (entry) removeTree(path.join(this.files, entry.dir), { retries: 3 });
  }

  tokenOf(entry) {
    if (entry.kind === 'f') return fileToken(entry.id, entry.name);
    if (entry.kind === 'v') return versionToken(entry.id, entry.version, entry.name);
    if (entry.kind === 't') return tempToken(entry.id, entry.name);
    return newToken(entry.name, entry.folder);
  }

  keptTokenOf(kept) {
    return keptToken(this.keptId(kept), cleanName(kept.name));
  }

  /**
   * A string as a window may see it: a scratch path in it becomes the file's token, or its name in a
   * sentence (`words`). Null when it still shows where the files are, and then it is not sent.
   */
  shows(text, { words = false } = {}) {
    if (!text.toLowerCase().includes(this.key)) return text;
    let out = '';
    let at = 0;
    this.shown.lastIndex = 0;
    for (let m = this.shown.exec(text); m; m = this.shown.exec(text)) {
      const entry = m[1] ? this.entries.get(m[1].toLowerCase()) : null;
      let end = this.shown.lastIndex;
      if (entry) for (const base of [entry.base, encodeURIComponent(entry.base), encodeURI(entry.base)]) {
        if (text.startsWith(base, end)) { end += base.length; break; }
      }
      out += text.slice(at, m.index) + (entry ? (words ? entry.name : this.tokenOf(entry)) : words ? 'the file' : m[1] ? '/new/' : '');
      at = end;
      this.shown.lastIndex = end;
    }
    out += text.slice(at);
    return out.toLowerCase().includes(this.key) ? null : out;
  }
}
