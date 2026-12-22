// Who has signed in here, who may come in, and the sessions: people.db.
//
// A session and an invitation are kept by the hash of their secret, and the
// provider's tokens are sealed with a key made from the session's own secret,
// so this file alone lets nobody in.

import { createCipheriv, createDecipheriv, createHash, hkdfSync, randomBytes } from 'node:crypto';
import path from 'node:path';
import { openStore } from './store.js';
import { randomId } from './names.js';

const STEPS = [`
  CREATE TABLE people (
    id TEXT PRIMARY KEY, issuer TEXT NOT NULL, subject TEXT NOT NULL, name TEXT NOT NULL,
    made INTEGER NOT NULL, seen INTEGER NOT NULL, invited INTEGER, out INTEGER
  );
  CREATE TABLE sessions (
    hash TEXT PRIMARY KEY, person TEXT NOT NULL, issuer TEXT NOT NULL, sid TEXT,
    made INTEGER NOT NULL, seen INTEGER NOT NULL, checked INTEGER NOT NULL, ends INTEGER NOT NULL, sealed BLOB
  );
  CREATE INDEX sessions_of ON sessions (person);
  CREATE INDEX sessions_by_sid ON sessions (issuer, sid);
  CREATE TABLE invitations (
    id TEXT PRIMARY KEY, hash TEXT NOT NULL UNIQUE, label TEXT NOT NULL, made INTEGER NOT NULL, until INTEGER NOT NULL,
    person TEXT, used INTEGER
  );
  CREATE TABLE said (name TEXT PRIMARY KEY, value TEXT NOT NULL);
`];

export const hashOf = (secret) => createHash('sha256').update(String(secret)).digest('hex');
const keyFrom = (secret) => Buffer.from(hkdfSync('sha256', secret, '', 'rutba office online: tokens', 32));

export function seal(secret, value) {
  const iv = randomBytes(12);
  const box = createCipheriv('aes-256-gcm', keyFrom(secret), iv);
  const body = Buffer.concat([box.update(JSON.stringify(value), 'utf8'), box.final()]);
  return Buffer.concat([iv, box.getAuthTag(), body]);
}

export function unseal(secret, sealed) {
  try {
    const all = Buffer.from(sealed);
    const box = createDecipheriv('aes-256-gcm', keyFrom(secret), all.subarray(0, 12), { authTagLength: 16 });
    box.setAuthTag(all.subarray(12, 28));
    return JSON.parse(Buffer.concat([box.update(all.subarray(28)), box.final()]).toString('utf8'));
  } catch {
    return {};
  }
}

/** The people of one server. `data` is its data folder. Another process may have it open too, to invite somebody. */
export function openPeople({ data, now = Date.now }) {
  const store = openStore({ file: path.join(data, 'people.db'), steps: STEPS, what: 'list of people' });
  const { one, all, run, together } = store;
  const person = (id) => one('SELECT * FROM people WHERE id = ?', id);
  const goodInvitation = (hash) => one('SELECT * FROM invitations WHERE hash = ? AND used IS NULL AND until > ?', hash, now());

  return {
    store,
    person,
    close: store.close,

    /** Everybody is asked to sign in again when who may come in has changed. */
    rule(text) {
      together(() => {
        if (one('SELECT value FROM said WHERE name = ?', 'rule')?.value === text) return;
        run('DELETE FROM sessions');
        run('INSERT INTO said (name, value) VALUES (?, ?) ON CONFLICT (name) DO UPDATE SET value = excluded.value', 'rule', text);
      });
    },

    met({ id, issuer, subject, name }) {
      run('INSERT INTO people (id, issuer, subject, name, made, seen) VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT (id) DO UPDATE SET name = excluded.name, seen = excluded.seen', id, issuer, subject, name, now(), now());
    },

    // ---- sessions
    begin({ hash, id, issuer, sid, ends, sealed }) {
      run('INSERT INTO sessions (hash, person, issuer, sid, made, seen, checked, ends, sealed) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)', hash, id, issuer, sid, now(), now(), now(), ends, sealed);
    },
    session: (hash) => one('SELECT s.*, p.issuer AS owner, p.subject, p.name, p.out, p.invited FROM sessions s JOIN people p ON p.id = s.person WHERE s.hash = ?', hash),
    seen: (hash) => run('UPDATE sessions SET seen = ? WHERE hash = ?', now(), hash),
    renewed: (hash, { checked, sealed = null }) => (sealed ? run('UPDATE sessions SET checked = ?, sealed = ? WHERE hash = ?', checked, sealed, hash) : run('UPDATE sessions SET checked = ? WHERE hash = ?', checked, hash)),
    bySid: (issuer, sid) => all('SELECT hash FROM sessions WHERE issuer = ? AND sid = ?', issuer, sid).map((r) => r.hash),
    /** The session is gone. Answers whose it was, and whether it was the last they had. */
    end(hash) {
      return together(() => {
        const was = one('SELECT s.person, p.issuer, p.subject FROM sessions s JOIN people p ON p.id = s.person WHERE s.hash = ?', hash);
        if (!was) return null;
        run('DELETE FROM sessions WHERE hash = ?', hash);
        return { issuer: was.issuer, subject: was.subject, last: !one('SELECT 1 FROM sessions WHERE person = ? LIMIT 1', was.person) };
      });
    },
    sweep({ idle }) {
      run('DELETE FROM sessions WHERE ends <= ? OR seen <= ?', now(), now() - idle);
      run('DELETE FROM invitations WHERE until <= ? AND used IS NULL', now() - 30 * 24 * 60 * 60 * 1000);
    },

    // ---- who may come in
    good: (hash) => Boolean(goodInvitation(hash)),
    invite({ label = '', until }) {
      const made = { id: randomId().slice(0, 12), secret: randomBytes(32).toString('base64url'), until };
      run('INSERT INTO invitations (id, hash, label, made, until) VALUES (?, ?, ?, ?, ?)', made.id, hashOf(made.secret), String(label).slice(0, 200), now(), until);
      return made;
    },
    /** One person, once: whoever comes second with the same link finds it used. */
    useInvitation: (hash, id) => together(() => {
      const row = hash && goodInvitation(hash);
      if (!row) return false;
      run('UPDATE invitations SET used = ?, person = ? WHERE id = ?', now(), id, row.id);
      run('UPDATE people SET invited = ? WHERE id = ?', now(), id);
      return true;
    }),
    letIn: (id) => run('UPDATE people SET invited = ?, out = NULL WHERE id = ?', now(), id).changes > 0,
    /** They may not come in again, whatever the rule, and are signed out now. */
    putOut: (id) => together(() => {
      run('DELETE FROM sessions WHERE person = ?', id);
      return run('UPDATE people SET out = ?, invited = NULL WHERE id = ?', now(), id).changes > 0;
    }),
    withdraw: (id) => run('DELETE FROM invitations WHERE id = ? AND used IS NULL', id).changes > 0,
    list: () => all('SELECT id, name, issuer, made, seen, invited, out FROM people ORDER BY name, id'),
    invitations: () => all('SELECT id, label, made, until FROM invitations WHERE used IS NULL AND until > ? ORDER BY made', now()),

    /** A copy for safe keeping. Sessions and open invitations are left out of it. */
    copy(to) {
      store.snapshot(to);
      const copied = openStore({ file: to, steps: STEPS, alone: true });
      try {
        copied.db.exec('DELETE FROM sessions; DELETE FROM invitations WHERE used IS NULL; PRAGMA journal_mode = DELETE; VACUUM;');
      } finally {
        copied.close();
      }
    },
  };
}
