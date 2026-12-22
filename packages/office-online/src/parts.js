// The parts a host supplies, in their simplest form: for development, for
// tests, and as an example of the interface docs/ONLINE.md describes.
//
// One person, no sign-in, a drive in a folder of this computer. The server listens on
// this computer only while `identity` is the one made here.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { driveStorage } from './drive.js';
import { randomId } from './names.js';
import { personKey, putFile } from './scratch.js';

/** One person, always there. `development` is what keeps the server on 127.0.0.1. */
export function developmentIdentity({ subject = 'me', name = null } = {}) {
  let called = name;
  if (!called) try { called = os.userInfo().username; } catch { called = 'You'; }
  const person = Object.freeze({ issuer: 'this computer', subject, name: called });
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
    /** What is held now, and by whom, so that a drive can take it from somebody who may no longer change it. */
    held: () => [...held.keys()].filter(alive).map((id) => ({ id, person: held.get(id).person })),
    /** Taken away: the next renewal says so, and the next save is refused. */
    takeAway: (id, person = null) => {
      held.delete(id);
      if (person) held.set(id, { lease: randomId(), person, until: now() + ms });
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
      putFile(at(person), JSON.stringify(settings));
    },
  };
}

/** All of them, with a drive in one folder. Close its storage when the server has closed. */
export function developmentParts({ folder, name = null, identity = null, total = null }) {
  const leases = memoryLeases();
  return { identity: identity || developmentIdentity({ name }), access: openAccess(), leases, storage: driveStorage({ folder, leases, total }) };
}
