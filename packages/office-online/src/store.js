// A database of the server's own: Node's SQLite in one file, with a number
// that says how its tables are laid out.
//
// The steps go forward only. Each is done once, whole or not at all, and the
// database as it was is copied beside it first. A database from a later
// program is refused, because this one does not know what it would spoil.

import fs from 'node:fs';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';

const quoted = (file) => `'${file.replaceAll("'", "''")}'`;

/**
 * `steps[n]` is SQL, or a function of the database, that goes from number n to n + 1. `alone` keeps every other process
 * out while it is open. `what` is how a message calls it.
 */
export function openStore({ file, steps, alone = false, what = 'data' }) {
  fs.mkdirSync(path.dirname(file), { recursive: true, mode: 0o700 });
  const db = new DatabaseSync(file, { timeout: alone ? 0 : 5000 });
  const asked = new Map();
  const sql = (text) => asked.get(text) || asked.set(text, db.prepare(text)).get(text);
  const store = {
    db,
    one: (text, ...args) => sql(text).get(...args) || null,
    all: (text, ...args) => sql(text).all(...args),
    /** One row at a time, for a page that may stop early. */
    each: (text, ...args) => sql(text).iterate(...args),
    run: (text, ...args) => sql(text).run(...args),
    /** All of it or none of it. Nothing in here waits, so nothing comes between a look and a write. */
    together(work) {
      db.exec('BEGIN IMMEDIATE');
      try {
        const out = work();
        db.exec('COMMIT');
        return out;
      } catch (err) {
        if (db.isTransaction) db.exec('ROLLBACK');
        throw err;
      }
    },
    /** The database as it is at this moment, in a new file. */
    snapshot(to) {
      db.exec(`VACUUM INTO ${quoted(to)}`);
    },
    /** What SQLite itself finds wrong: an empty list when nothing is. */
    damage: () => db.prepare('PRAGMA integrity_check(20)').all().map((r) => r.integrity_check).filter((s) => s !== 'ok'),
    number: () => db.prepare('PRAGMA user_version').get().user_version,
    close: () => { if (db.isOpen) db.close(); },
  };
  try {
    db.exec(`${alone ? 'PRAGMA locking_mode = EXCLUSIVE; ' : ''}PRAGMA journal_mode = WAL; PRAGMA synchronous = FULL; BEGIN IMMEDIATE; COMMIT;`);
    const had = store.number();
    if (had > steps.length) throw new Error(`The ${what} in ${path.dirname(file)} was last used by a later version of this program (${had}, and this one knows ${steps.length}). Use that version, or a copy made before it.`);
    if (had < steps.length) {
      if (db.prepare('SELECT count(*) AS n FROM sqlite_master').get().n) {
        const beside = `${file}.before-${steps.length}`;
        fs.rmSync(beside, { force: true });
        store.snapshot(beside);
      }
      for (let n = had; n < steps.length; n += 1) {
        store.together(() => {
          // Another process may have done it while this one waited its turn.
          if (store.number() !== n) return;
          if (typeof steps[n] === 'function') steps[n](db);
          else db.exec(steps[n]);
          db.exec(`PRAGMA user_version = ${n + 1}`);
        });
      }
    }
  } catch (err) {
    store.close();
    throw /locked|busy/i.test(err.message) ? new Error(`Another server is using the ${what} in ${path.dirname(file)}.`) : err;
  }
  return store;
}
