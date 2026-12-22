// A drive on this computer's disk: folders, files with their earlier
// versions, a trash, shares and a limit on what each person may keep.
//
// What there is, whose it is and who may see it are in a database, drive.db.
// The bytes lie beside it, each under the hash of what it holds, so no name a
// person types is ever a name on the disk, and a file copied or restored
// takes no more room. docs/ONLINE.md has the calls.

import { createHash } from 'node:crypto';
import fs from 'node:fs';
import { open as openFile } from 'node:fs/promises';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { OnlineError, refuse, NOT_THERE } from './errors.js';
import { NAME_MOST, cleanName, isId, randomId } from './names.js';
import { moveOver } from './scratch.js';

const KEEPS = 50;
const DEEP = 60;
const TABLES = `
  CREATE TABLE IF NOT EXISTS people (id TEXT PRIMARY KEY, name TEXT NOT NULL, root TEXT NOT NULL);
  CREATE TABLE IF NOT EXISTS nodes (
    id TEXT PRIMARY KEY, owner TEXT NOT NULL, folder TEXT, kind INTEGER NOT NULL, name TEXT NOT NULL, key TEXT NOT NULL,
    modified INTEGER NOT NULL, trashed INTEGER
  );
  CREATE UNIQUE INDEX IF NOT EXISTS one_name ON nodes (folder, key) WHERE trashed IS NULL AND folder IS NOT NULL;
  CREATE INDEX IF NOT EXISTS in_folder ON nodes (folder, trashed, kind, key);
  CREATE INDEX IF NOT EXISTS of_owner ON nodes (owner, trashed, modified);
  CREATE TABLE IF NOT EXISTS versions (
    number INTEGER PRIMARY KEY AUTOINCREMENT, node TEXT NOT NULL, at INTEGER NOT NULL, by TEXT NOT NULL, size INTEGER NOT NULL, hash TEXT NOT NULL
  );
  CREATE INDEX IF NOT EXISTS of_node ON versions (node, number);
  CREATE INDEX IF NOT EXISTS of_hash ON versions (hash);
  CREATE TABLE IF NOT EXISTS shares (node TEXT NOT NULL, person TEXT NOT NULL, may TEXT NOT NULL, PRIMARY KEY (node, person));
  CREATE INDEX IF NOT EXISTS with_person ON shares (person);
`;
const FOLDER = 0;
const FILE = 1;
const RANK = { view: 1, edit: 2, own: 3 };
const MAY = [null, 'view', 'edit', 'own'];

/** Names are the same without regard to capitals. */
const keyOf = (name) => name.toLowerCase().normalize('NFC');
const FULL = 'There is no room left for this. Delete some files, and empty the trash.';

/** The name with a number in it: "Report (2).docx" beside "Report.docx". */
function numbered(name, n, kind) {
  if (n === 1) return name;
  const dot = kind === FILE ? name.lastIndexOf('.') : -1;
  const [stem, ext] = dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ''];
  const mark = ` (${n})`;
  return `${stem.slice(0, NAME_MOST - mark.length - ext.length).toWellFormed()}${mark}${ext}`;
}

/**
 * `folder` is this drive's alone, and one server's at a time. `total` is how many bytes each person may keep, all
 * versions and the trash counted, or null for no limit. `leases` are asked whether a save still holds its file.
 */
export function driveStorage({ folder, leases = null, total = null, keeps = KEEPS, now = Date.now }) {
  const kept = path.join(folder, 'bytes');
  const making = path.join(folder, 'making');
  fs.mkdirSync(kept, { recursive: true, mode: 0o700 });

  const db = new DatabaseSync(path.join(folder, 'drive.db'));
  try {
    db.exec('PRAGMA locking_mode = EXCLUSIVE; PRAGMA journal_mode = WAL; PRAGMA synchronous = FULL;');
    db.exec(TABLES);
  } catch (err) {
    db.close();
    throw /locked|busy/i.test(err.message) ? new Error(`Another server is using the drive in ${folder}.`) : err;
  }
  // What was half written when the server last stopped was never anybody's file. Only now, with the drive
  // known to be this server's: before, it could be what another one is writing.
  removeTree(making, { retries: 3 });
  fs.mkdirSync(making, { recursive: true, mode: 0o700 });
  const asked = new Map();
  const sql = (text) => asked.get(text) || asked.set(text, db.prepare(text)).get(text);
  const one = (text, ...args) => sql(text).get(...args) || null;
  const all = (text, ...args) => sql(text).all(...args);
  const run = (text, ...args) => sql(text).run(...args);
  /** All of it or none of it. Nothing in here waits, so nothing comes between a look and a write. */
  const together = (work) => {
    db.exec('BEGIN IMMEDIATE');
    try {
      const out = work();
      db.exec('COMMIT');
      return out;
    } catch (err) {
      db.exec('ROLLBACK');
      throw err;
    }
  };

  // ---- the bytes ------------------------------------------------------------

  const placeOf = (hash) => path.join(kept, hash.slice(0, 2), hash);
  /** Bytes written and not yet in the database, with how many are waiting: a purge leaves them be. */
  const waiting = new Map();

  /** The bytes safe on the disk, then `work(hash)`: they are nobody's until it has said whose. */
  async function withBytes(bytes, work) {
    const hash = createHash('sha256').update(bytes).digest('hex');
    waiting.set(hash, (waiting.get(hash) || 0) + 1);
    try {
      const at = placeOf(hash);
      if (!fs.existsSync(at)) {
        const next = path.join(making, randomId());
        const file = await openFile(next, 'wx', 0o600);
        try {
          await file.writeFile(bytes);
          await file.sync();
        } finally {
          await file.close();
        }
        fs.mkdirSync(path.dirname(at), { recursive: true, mode: 0o700 });
        moveOver(next, at);
      }
      return work(hash);
    } catch (err) {
      if (err?.code === 'ENOSPC') throw new OnlineError('full', 'The server has no room left for this. Try again later.');
      throw err;
    } finally {
      const left = waiting.get(hash) - 1;
      if (left) waiting.set(hash, left);
      else waiting.delete(hash);
      clear([hash]);
    }
  }

  /** Bytes no version names any more go. One that cannot go now is only room lost. */
  function clear(hashes) {
    for (const hash of new Set(hashes)) {
      if (waiting.has(hash) || one('SELECT 1 FROM versions WHERE hash = ? LIMIT 1', hash)) continue;
      try { fs.rmSync(placeOf(hash), { force: true }); } catch { /* another time */ }
    }
  }

  // ---- who may ----------------------------------------------------------------

  const rowOf = (id) => (isId(id) ? one('SELECT * FROM nodes WHERE id = ?', id) : null);

  /**
   * What a person may do with a node: the most that it, or any folder above it, gives them. `way` is the
   * folders above it that they can see, the topmost first. Null when it is not theirs to see or in the trash.
   */
  function reach(person, row) {
    const own = row.owner === person.id;
    let rank = own ? RANK.own : 0;
    let shared = false;
    let seen = 0;
    const above = [];
    for (let at = row; at; at = at.folder ? rowOf(at.folder) : null) {
      if (at.trashed !== null || above.length > DEEP * 2) return null;
      above.push(at);
      const shares = all('SELECT person, may FROM shares WHERE node = ?', at.id);
      if (shares.length) shared = true;
      const mine = shares.find((s) => s.person === person.id);
      if (mine) rank = Math.max(rank, RANK[mine.may]);
      if (own || mine) seen = above.length;
      // A folder above it was purged: nothing leads here any more.
      if (at.folder && !rowOf(at.folder)) return null;
    }
    return rank ? { rank, shared, way: above.slice(1, seen).reverse() } : null;
  }

  const gone = () => refuse('not-found', NOT_THERE);
  const theirs = (person, id, kind = null) => {
    const row = rowOf(id);
    const found = row && (kind === null || row.kind === kind) ? reach(person, row) : null;
    return found ? { row, ...found } : gone();
  };
  const mayChange = (found) => (found.rank >= RANK.edit ? found : refuse('forbidden', 'You may look at this and not change it.'));
  const mustOwn = (found) => (found.rank === RANK.own ? found : refuse('forbidden', 'Only its owner can do this.'));

  const newest = (id) => one('SELECT * FROM versions WHERE node = ? ORDER BY number DESC LIMIT 1', id);
  const nodeOf = (person, row, { rank, shared, way }) => {
    const v = row.kind === FILE ? newest(row.id) : null;
    return {
      id: row.id, kind: v ? 'file' : 'folder', name: row.name, folder: way.length ? way.at(-1).id : null,
      size: v ? v.size : 0, modified: row.modified, version: v ? String(v.number) : null, may: MAY[rank],
      owner: row.owner === person.id ? null : one('SELECT name FROM people WHERE id = ?', row.owner)?.name || null, shared,
    };
  };
  const look = (person, id) => {
    const found = theirs(person, id);
    return nodeOf(person, found.row, found);
  };

  // ---- names and room ---------------------------------------------------------

  const nameIn = (folderId, name) => one('SELECT * FROM nodes WHERE folder = ? AND key = ? AND trashed IS NULL', folderId, keyOf(name));
  const freeName = (folderId, wanted, kind) => {
    const name = cleanName(wanted, kind === FOLDER ? 'Folder' : 'Document');
    for (let n = 1; ; n += 1) if (!nameIn(folderId, numbered(name, n, kind))) return numbered(name, n, kind);
  };
  const isTaken = (name) => refuse('exists', `There is already something called ${name} here.`);

  const used = (owner) => one('SELECT COALESCE(SUM(v.size), 0) AS n FROM versions v JOIN nodes n ON n.id = v.node WHERE n.owner = ?', owner).n;
  const roomFor = (owner, more) => {
    if (total !== null && used(owner) + more > total) refuse('full', FULL);
  };

  const addNode = ({ owner, folderId, kind, name }) => {
    const id = randomId();
    run('INSERT INTO nodes (id, owner, folder, kind, name, key, modified, trashed) VALUES (?, ?, ?, ?, ?, ?, ?, NULL)', id, owner, folderId, kind, name, keyOf(name), now());
    return id;
  };
  const addVersion = (person, id, hash, size) => run('INSERT INTO versions (node, at, by, size, hash) VALUES (?, ?, ?, ?, ?)', id, now(), person.name || '', size, hash);

  const rootOf = (person) => {
    const known = one('SELECT * FROM people WHERE id = ?', person.id);
    if (known) {
      if (person.name && known.name !== person.name) run('UPDATE people SET name = ? WHERE id = ?', person.name, person.id);
      return known.root;
    }
    return together(() => {
      const id = addNode({ owner: person.id, folderId: null, kind: FOLDER, name: 'My files' });
      run('INSERT INTO people (id, name, root) VALUES (?, ?, ?)', person.id, person.name || '', id);
      return id;
    });
  };
  const notTheTop = (row) => (row.folder === null ? refuse('forbidden', 'This folder stays as it is.') : row);

  // ---- pages of a list ----------------------------------------------------------

  const pageOf = (limit) => Math.min(200, Math.max(1, Math.trunc(Number(limit)) || 100));
  const marked = (values) => Buffer.from(JSON.stringify(values)).toString('base64url');
  const from = (cursor, types) => {
    if (cursor === null || cursor === undefined || cursor === '') return null;
    let values = null;
    try { values = JSON.parse(Buffer.from(String(cursor), 'base64url').toString('utf8')); } catch { /* said below */ }
    if (!Array.isArray(values) || values.length !== types.length || values.some((v, i) => typeof v !== types[i])) refuse('not-found', 'That page of the list is not there. Load the list again.');
    return values;
  };
  /** The rows a person may see, up to a page of them, and where the next page starts. */
  const page = (person, rows, limit, mark) => {
    const most = pageOf(limit);
    const nodes = [];
    let last = null;
    for (const row of rows) {
      const found = reach(person, row);
      if (!found) continue;
      if (nodes.length === most) return { nodes, next: marked(mark(last)) };
      nodes.push(nodeOf(person, row, found));
      last = row;
    }
    return { nodes, next: null };
  };

  const below = (id) => all(`WITH RECURSIVE t(id) AS (SELECT ? UNION SELECT n.id FROM nodes n JOIN t ON n.folder = t.id WHERE n.trashed IS NULL) SELECT id FROM t`, id).map((r) => r.id);
  /** How many folders deep the deepest thing in this one is. */
  const depthOf = (id) => one(`WITH RECURSIVE t(id, d) AS (SELECT ?, 0 UNION ALL SELECT n.id, t.d + 1 FROM nodes n JOIN t ON n.folder = t.id WHERE n.trashed IS NULL AND t.d < ${DEEP * 2}) SELECT MAX(d) AS d FROM t`, id).d;
  const notTooDeep = (way, more) => {
    if (way.length + 1 + more > DEEP) refuse('forbidden', 'Folders cannot go any deeper than this.');
  };

  const calls = {
    root: ({ person }) => look(person, rootOf(person)),

    list({ person, folder: id, cursor = null, limit = 100 }) {
      const found = theirs(person, id, FOLDER);
      const [kind, key] = from(cursor, ['number', 'string']) || [-1, ''];
      const rows = sql('SELECT * FROM nodes WHERE folder = ? AND trashed IS NULL AND (kind, key) > (?, ?) ORDER BY kind, key').iterate(id, kind, key);
      return { ...page(person, rows, limit, (row) => [row.kind, row.key]), path: [...found.way, found.row].map((r) => ({ id: r.id, name: r.name })) };
    },

    named({ person, folder: id, name }) {
      theirs(person, id, FOLDER);
      const row = nameIn(id, cleanName(name));
      return row ? look(person, row.id) : null;
    },

    stat: ({ person, id }) => look(person, id),

    async open({ person, id, version = null }) {
      const found = theirs(person, id, FILE);
      const last = newest(id);
      const v = version === null || version === undefined ? last : /^\d{1,15}$/.test(version) && one('SELECT * FROM versions WHERE node = ? AND number = ?', id, Number(version));
      if (!v) gone();
      const file = { ...nodeOf(person, found.row, found), version: String(v.number), size: v.size };
      const bytes = await fs.promises.readFile(placeOf(v.hash));
      return { file: v.number === last.number ? file : { ...file, may: 'view' }, bytes: new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength) };
    },

    async create({ person, folder: id, name, bytes }) {
      // Asked before the bytes are written as well as after: they may take a while.
      const may = () => mayChange(theirs(person, id, FOLDER)).row;
      roomFor(may().owner, bytes.byteLength);
      return withBytes(bytes, (hash) => look(person, together(() => {
        const { owner } = may();
        roomFor(owner, bytes.byteLength);
        const made = addNode({ owner, folderId: id, kind: FILE, name: freeName(id, name, FILE) });
        addVersion(person, made, hash, bytes.byteLength);
        return made;
      })));
    },

    async save({ person, id, bytes, base, lease }) {
      const ready = () => {
        const { row } = mayChange(theirs(person, id, FILE));
        if (leases && !leases.holds(id, lease)) refuse('lease-lost', 'Somebody else has this file open now.');
        if (String(newest(id).number) !== base) refuse('conflict', 'This file was changed somewhere else since you opened it.');
        // The versions this one pushes out make room for it.
        const out = all('SELECT number, size, hash FROM versions WHERE node = ? ORDER BY number DESC LIMIT -1 OFFSET ?', id, keeps - 1);
        roomFor(row.owner, bytes.byteLength - out.reduce((n, v) => n + v.size, 0));
        return out;
      };
      ready();
      return withBytes(bytes, (hash) => {
        const out = together(() => {
          const old = ready();
          addVersion(person, id, hash, bytes.byteLength);
          for (const v of old) run('DELETE FROM versions WHERE number = ?', v.number);
          run('UPDATE nodes SET modified = ? WHERE id = ?', now(), id);
          return old;
        });
        clear(out.map((v) => v.hash));
        return look(person, id);
      });
    },

    versions({ person, id }) {
      theirs(person, id, FILE);
      return all('SELECT * FROM versions WHERE node = ? ORDER BY number DESC', id).map((v) => ({ version: String(v.number), at: v.at, by: v.by || null, size: v.size }));
    },

    find({ person, query, cursor = null, limit = 100 }) {
      const like = `%${keyOf(String(query ?? '')).replace(/[\\%_]/g, '\\$&')}%`;
      const [modified, id] = from(cursor, ['number', 'string']) || [Number.MAX_SAFE_INTEGER, ''];
      const rows = sql(`SELECT * FROM nodes WHERE trashed IS NULL AND folder IS NOT NULL AND key LIKE ? ESCAPE '\\' AND (modified < ? OR (modified = ? AND id > ?))
        AND (owner = ? OR owner IN (SELECT n.owner FROM shares s JOIN nodes n ON n.id = s.node WHERE s.person = ?)) ORDER BY modified DESC, id`).iterate(like, modified, modified, id, person.id, person.id);
      return page(person, rows, limit, (row) => [row.modified, row.id]);
    },

    shared({ person, cursor = null, limit = 100 }) {
      const [kind, key, id] = from(cursor, ['number', 'string', 'string']) || [-1, '', ''];
      const rows = sql('SELECT n.* FROM shares s JOIN nodes n ON n.id = s.node WHERE s.person = ? AND n.trashed IS NULL AND (n.kind, n.key, n.id) > (?, ?, ?) ORDER BY n.kind, n.key, n.id').iterate(person.id, kind, key, id);
      return page(person, rows, limit, (row) => [row.kind, row.key, row.id]);
    },

    makeFolder: ({ person, folder: id, name }) => look(person, together(() => {
      const { row, way } = mayChange(theirs(person, id, FOLDER));
      notTooDeep(way, 1);
      const clean = cleanName(name, 'Folder');
      if (nameIn(id, clean)) isTaken(clean);
      return addNode({ owner: row.owner, folderId: id, kind: FOLDER, name: clean });
    })),

    rename: ({ person, id, name }) => look(person, together(() => {
      const row = notTheTop(mayChange(theirs(person, id)).row);
      const clean = cleanName(name, row.name);
      const there = nameIn(row.folder, clean);
      if (there && there.id !== id) isTaken(clean);
      run('UPDATE nodes SET name = ?, key = ? WHERE id = ?', clean, keyOf(clean), id);
      return id;
    })),

    move: ({ person, id, folder: to }) => look(person, together(() => {
      const found = mayChange(theirs(person, id));
      const row = notTheTop(found.row);
      const goal = mayChange(theirs(person, to, FOLDER));
      // Taking it out of a folder changes that folder too: a share of the file alone is not enough.
      if (found.rank < RANK.own && !(reach(person, rowOf(row.folder))?.rank >= RANK.edit)) refuse('forbidden', 'Only its owner can do this.');
      if (goal.row.owner !== row.owner) refuse('forbidden', 'This belongs to somebody else, so it stays with them. Save a copy instead.');
      if (row.kind === FOLDER && below(id).includes(to)) refuse('forbidden', 'A folder cannot be put inside itself.');
      if (row.folder === to) return id;
      notTooDeep(goal.way, row.kind === FOLDER ? depthOf(id) + 1 : 1);
      if (nameIn(to, row.name)) isTaken(row.name);
      run('UPDATE nodes SET folder = ? WHERE id = ?', to, id);
      return id;
    })),

    trash({ person, id }) {
      const row = notTheTop(mustOwn(theirs(person, id)).row);
      run('UPDATE nodes SET trashed = ? WHERE id = ?', now(), row.id);
    },

    trashed({ person, cursor = null, limit = 100 }) {
      const most = pageOf(limit);
      const [at, id] = from(cursor, ['number', 'string']) || [Number.MAX_SAFE_INTEGER, ''];
      const rows = all('SELECT * FROM nodes WHERE owner = ? AND trashed IS NOT NULL AND (trashed < ? OR (trashed = ? AND id > ?)) ORDER BY trashed DESC, id LIMIT ?', person.id, at, at, id, most + 1);
      const shown = rows.slice(0, most);
      return { nodes: shown.map((row) => nodeOf(person, row, { rank: RANK.own, shared: false, way: [] })), next: rows.length > most ? marked([shown.at(-1).trashed, shown.at(-1).id]) : null };
    },

    restore: ({ person, id }) => look(person, together(() => {
      const row = inTrash(person, id);
      const back = rowOf(row.folder);
      const to = back && reach(person, back) ? back.id : rootOf(person);
      const name = freeName(to, row.name, row.kind);
      run('UPDATE nodes SET trashed = NULL, folder = ?, name = ?, key = ? WHERE id = ?', to, name, keyOf(name), id);
      return id;
    })),

    purge({ person, id }) {
      const hashes = together(() => {
        inTrash(person, id);
        const out = [];
        // What was put in the trash before the folder it was in is still there, on its own.
        for (const each of below(id)) {
          out.push(...all('SELECT hash FROM versions WHERE node = ?', each).map((v) => v.hash));
          for (const table of ['versions', 'shares']) run(`DELETE FROM ${table} WHERE node = ?`, each);
          run('DELETE FROM nodes WHERE id = ?', each);
        }
        return out;
      });
      clear(hashes);
    },

    quota: ({ person }) => ({ used: used(person.id), total }),

    share({ person, id, with: other, may }) {
      const row = notTheTop(mustOwn(theirs(person, id)).row);
      if (may !== 'view' && may !== 'edit') refuse('forbidden', 'A share is to view or to edit.');
      if (typeof other !== 'string' || !other || other === person.id) refuse('forbidden', 'A share is with somebody else.');
      run('INSERT INTO shares (node, person, may) VALUES (?, ?, ?) ON CONFLICT (node, person) DO UPDATE SET may = excluded.may', row.id, other, may);
    },

    unshare({ person, id, with: other }) {
      mustOwn(theirs(person, id));
      run('DELETE FROM shares WHERE node = ? AND person = ?', id, String(other));
    },
  };

  function inTrash(person, id) {
    const row = rowOf(id);
    return row && row.owner === person.id && row.trashed !== null ? row : gone();
  }

  return {
    ...Object.fromEntries(Object.entries(calls).map(([name, call]) => [name, async (args) => call(args)])),
    /** Gives the folder up. The server calls no part after `office.close()`. */
    close: () => { if (db.isOpen) db.close(); },
  };
}
