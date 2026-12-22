// The parts a host supplies, in their simplest form: for development, for
// tests, and as an example of the interface docs/ONLINE.md describes.
//
// One person, no sign-in, a folder on this computer. The server listens on
// this computer only while `identity` is the one made here.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { refuse, NOT_THERE } from './errors.js';
import { cleanName, diskName, isId, randomId } from './names.js';
import { personKey } from './scratch.js';

/** One person, always there. `development` is what keeps the server on 127.0.0.1. */
export function developmentIdentity({ id = 'me', name = null } = {}) {
  let called = name;
  if (!called) try { called = os.userInfo().username; } catch { called = 'You'; }
  const person = Object.freeze({ id, name: called });
  return { development: true, who: async () => person };
}

/** Everybody signed in may use every app. */
export const openAccess = () => ({ may: async () => true });

/** Leases kept in memory: enough for one server. `holds(id, lease)` is for the storage beside it. */
export function memoryLeases({ ms = 2 * 60 * 1000, now = Date.now } = {}) {
  const held = new Map();
  const alive = (id) => {
    const l = held.get(id);
    if (l && l.until <= now()) held.delete(id);
    return held.get(id) || null;
  };
  return {
    async take({ person, id }) {
      const l = alive(id);
      if (l) return { heldBy: { id: l.person.id, name: l.person.name } };
      const made = { lease: randomId(), person, until: now() + ms };
      held.set(id, made);
      return { lease: made.lease, until: made.until };
    },
    async renew({ person, id, lease }) {
      const l = alive(id);
      if (!l || l.lease !== lease || l.person.id !== person.id) return null;
      l.until = now() + ms;
      return { until: l.until };
    },
    async release({ id, lease }) {
      if (held.get(id)?.lease === lease) held.delete(id);
    },
    holds: (id, lease) => alive(id)?.lease === lease,
    /** Taken away, as a host's administrator might: for tests. */
    takeAway: (id, person = null) => {
      held.delete(id);
      if (person) held.set(id, { lease: randomId(), person, until: now() + ms });
    },
  };
}

const KEEPS = 50;

/**
 * Files in a folder. Each file has an id of its own in `.office-online/index.json`; what a save replaces is
 * kept under `.office-online/versions`. With `each`, every person has a folder of their own below it.
 */
export function folderStorage({ folder, leases = null, each = false }) {
  const shelves = new Map();

  const shelfOf = (person) => {
    const key = each ? personKey(person.id) : '';
    if (shelves.has(key)) return shelves.get(key);
    const root = path.join(folder, key);
    fs.mkdirSync(path.join(root, '.office-online', 'versions'), { recursive: true });
    const shelf = { root: fs.realpathSync.native(root), names: new Map() };
    shelf.own = path.join(shelf.root, '.office-online');
    try {
      for (const [id, name] of Object.entries(JSON.parse(fs.readFileSync(path.join(shelf.own, 'index.json'), 'utf8')))) if (isId(id)) shelf.names.set(id, String(name));
    } catch { /* a new folder */ }
    shelves.set(key, shelf);
    return shelf;
  };

  const write = (shelf) => {
    const at = path.join(shelf.own, 'index.json');
    fs.writeFileSync(`${at}.new`, JSON.stringify(Object.fromEntries(shelf.names), null, 1));
    fs.renameSync(`${at}.new`, at);
  };

  const mark = (st) => `${st.mtimeNs}-${st.size}`;

  /** A file as it is on the disk now, or null: a real file of this folder, never a link out of it. */
  const look = (shelf, id) => {
    const name = isId(id) ? shelf.names.get(id) : null;
    if (!name) return null;
    try {
      const st = fs.lstatSync(path.join(shelf.root, name), { bigint: true });
      if (!st.isFile()) return null;
      return { id, name, size: Number(st.size), modified: Number(st.mtimeMs), version: mark(st), readOnly: false };
    } catch {
      return null;
    }
  };
  const find = (shelf, id) => look(shelf, id) || refuse('not-found', NOT_THERE);

  const versionsOf = (shelf, id) => path.join(shelf.own, 'versions', id);
  const olderFile = (shelf, id, version) => (/^\d{1,25}-\d{1,15}$/.test(version) ? path.join(versionsOf(shelf, id), version) : null);

  /** A name nobody has yet: "Report (2).docx" beside "Report.docx". */
  const freeName = (shelf, wanted) => {
    // A name that starts with a dot or `~$` would not be listed.
    const name = diskName(cleanName(wanted).replace(/^(?:[. ]|~\$)+/, ''));
    const dot = name.lastIndexOf('.');
    const [stem, ext] = dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ''];
    for (let n = 1; ; n++) {
      const next = n === 1 ? name : `${stem} (${n})${ext}`;
      if (!fs.existsSync(path.join(shelf.root, next))) return next;
    }
  };

  return {
    async list({ person, query = '', cursor = null, limit = 100 }) {
      const shelf = shelfOf(person);
      const ids = new Map([...shelf.names].map(([id, name]) => [name, id]));
      let added = false;
      const files = [];
      for (const e of fs.readdirSync(shelf.root, { withFileTypes: true })) {
        if (!e.isFile() || e.name.startsWith('.') || e.name.startsWith('~$') || cleanName(e.name) !== e.name) continue;
        if (query && !e.name.toLowerCase().includes(String(query).toLowerCase())) continue;
        if (!ids.has(e.name)) {
          ids.set(e.name, randomId());
          shelf.names.set(ids.get(e.name), e.name);
          added = true;
        }
        const file = look(shelf, ids.get(e.name));
        if (file) files.push(file);
      }
      if (added) write(shelf);
      files.sort((a, b) => b.modified - a.modified || a.name.localeCompare(b.name));
      const from = Math.max(0, Number(cursor) || 0);
      const most = Math.min(200, Math.max(1, Number(limit) || 100));
      return { files: files.slice(from, from + most), next: from + most < files.length ? String(from + most) : null };
    },

    async stat({ person, id }) {
      return find(shelfOf(person), id);
    },

    async open({ person, id, version = null }) {
      const shelf = shelfOf(person);
      const file = find(shelf, id);
      if (!version || version === file.version) return { file, bytes: new Uint8Array(fs.readFileSync(path.join(shelf.root, file.name))) };
      try {
        const bytes = new Uint8Array(fs.readFileSync(olderFile(shelf, id, String(version))));
        return { file: { ...file, version, size: bytes.length, readOnly: true }, bytes };
      } catch {
        return refuse('not-found', NOT_THERE);
      }
    },

    async create({ person, name, bytes }) {
      const shelf = shelfOf(person);
      const free = freeName(shelf, name);
      fs.writeFileSync(path.join(shelf.root, free), bytes, { flag: 'wx' });
      // An id whose file was taken away by hand is not given to the new file of that name.
      for (const [id, n] of shelf.names) if (n === free) shelf.names.delete(id);
      const id = randomId();
      shelf.names.set(id, free);
      write(shelf);
      return find(shelf, id);
    },

    async save({ person, id, bytes, base, lease }) {
      const shelf = shelfOf(person);
      const file = find(shelf, id);
      // From here to the rename nothing waits, so nothing comes between the look and the write.
      if (leases && !leases.holds(id, lease)) refuse('lease-lost', 'Somebody else has this file open now.');
      if (file.version !== base) refuse('conflict', 'This file was changed somewhere else since you opened it.');
      const at = path.join(shelf.root, file.name);
      const next = path.join(shelf.own, `${id}.new`);
      fs.writeFileSync(next, bytes);
      const older = versionsOf(shelf, id);
      fs.mkdirSync(older, { recursive: true });
      fs.copyFileSync(at, path.join(older, file.version));
      fs.renameSync(next, at);
      const all = fs.readdirSync(older).sort((a, b) => (BigInt(b.split('-')[0]) > BigInt(a.split('-')[0]) ? 1 : -1));
      for (const name of all.slice(KEEPS)) fs.rmSync(path.join(older, name), { force: true });
      return find(shelf, id);
    },

    async versions({ person, id }) {
      const shelf = shelfOf(person);
      const file = find(shelf, id);
      let older = [];
      try { older = fs.readdirSync(versionsOf(shelf, id)); } catch { /* never saved here */ }
      const row = (version) => ({ version, at: Number(BigInt(version.split('-')[0]) / 1000000n), by: person.name, size: Number(version.split('-')[1]) });
      return [row(file.version), ...older.map(row).sort((a, b) => b.at - a.at)];
    },
  };
}

/** Settings beside the person's scratch folder, for a host that keeps none itself. */
export function folderSettings({ data }) {
  const at = (person) => path.join(data, 'people', personKey(person.id), 'settings.json');
  return {
    async get({ person }) {
      try { return JSON.parse(fs.readFileSync(at(person), 'utf8')) || {}; } catch { return {}; }
    },
    async set({ person, settings }) {
      fs.mkdirSync(path.dirname(at(person)), { recursive: true, mode: 0o700 });
      fs.writeFileSync(`${at(person)}.new`, JSON.stringify(settings), { mode: 0o600 });
      fs.renameSync(`${at(person)}.new`, at(person));
    },
  };
}

/** All of them, on one folder. */
export function developmentParts({ folder, name = null, each = false, identity = null }) {
  const leases = memoryLeases();
  return { identity: identity || developmentIdentity({ name }), access: openAccess(), leases, storage: folderStorage({ folder, leases, each }) };
}
