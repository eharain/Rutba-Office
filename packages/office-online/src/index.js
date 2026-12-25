// The online version of Rutba Office: the desktop program's document engines
// behind a web address, for a host that brings the files and the people.
//
// docs/ONLINE.md is the description: what the host supplies, how long a window
// lives, and what is refused.

import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { callersFrom } from './callers.js';
import { Desk } from './desk.js';
import { OnlineError, isKnown, refuse } from './errors.js';
import { httpFor, idOf, isLoopbackName, programFiles } from './http.js';
import { limitsFrom } from './limits.js';
import { folderSettings } from './parts.js';
import { personKey } from './scratch.js';

export { OnlineError } from './errors.js';
export { LIMITS } from './limits.js';
export { counts } from './policy.js';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../..');
const SOURCE = 'https://github.com/eharain/Rutba-Office';
const PARTS = {
  identity: ['who'],
  access: ['may'],
  storage: ['root', 'list', 'named', 'stat', 'open', 'create', 'save', 'versions'],
  leases: ['take', 'renew', 'release'],
  settings: ['get', 'set'],
};
/** What a part may have. A page offers only what is there. */
const TRASH = ['trash', 'trashed', 'restore', 'purge'];
const SHARING = ['sharing', 'share', 'unshare', 'leave', 'invite', 'withdraw', 'invitation', 'accept'];
const MORE = { identity: ['signIn', 'signOut'], storage: ['find', 'shared', 'makeFolder', 'rename', 'move', 'quota', ...TRASH, ...SHARING] };
/** What a host may throw for a person to read. Anything else is the host's own business, and is logged. */
const SAID = new Set(['not-found', 'forbidden', 'conflict', 'exists', 'lease-lost', 'too-large', 'full', 'unavailable']);
const WORDS = {
  identity: 'Who you are could not be checked. Try again in a moment.',
  access: 'Whether you may use this app could not be checked. Try again in a moment.',
};

export async function createOnlineOffice({
  data, mount = '', origin = null, identity, access, storage, leases, settings = null, callers: listed = [],
  limits: given, source = SOURCE, program = path.join(ROOT, 'apps/desktop/build/out'), browser = path.join(ROOT, 'apps/online/build/out'),
  log = (line) => process.stderr.write(`${line}\n`), partMs = 60 * 1000,
}) {
  if (typeof data !== 'string' || !path.isAbsolute(data)) throw new Error('data must be the full path of a folder of this server alone.');
  if (mount && !/^(\/[A-Za-z0-9_.~-]+)+$/.test(mount)) throw new Error('mount must start with / and must not end with one.');
  if (origin && new URL(origin).origin !== origin) throw new Error('origin must be a scheme and a host, such as https://example.org.');
  const parts = { identity, access, storage, leases, settings: settings || folderSettings({ data }) };
  for (const [name, calls] of Object.entries(PARTS)) {
    for (const call of calls) if (typeof parts[name]?.[call] !== 'function') throw new Error(`The ${name} part has no ${call}.`);
  }
  const thrown = TRASH.filter((call) => typeof storage[call] === 'function');
  if (thrown.length && thrown.length < TRASH.length) throw new Error(`The storage part has ${thrown.join(' and ')} without the rest of the trash: ${TRASH.join(', ')}.`);
  // A host may share in a way of its own, so some of these without the others is no fault: there is just no sharing screen.
  const shares = SHARING.every((call) => typeof storage[call] === 'function');
  if (!identity.development && !origin) throw new Error('origin must be given: it is the only site requests may come from.');
  if (!/^https?:\/\//.test(source)) throw new Error('source must be a web address.');
  const callers = callersFrom(listed);
  fs.mkdirSync(data, { recursive: true, mode: 0o700 });

  const limits = limitsFrom(given);
  const desks = new Map();
  const leaving = new Map();

  /** A part of the host's, whose silence and whose own errors never reach a person. */
  const wrapped = Object.fromEntries(Object.entries(parts).map(([part, object]) => {
    const calls = {};
    const names = [...PARTS[part], ...(MORE[part] || []).filter((name) => typeof object[name] === 'function')];
    for (const name of names) {
      calls[name] = async (args) => {
        let timer = null;
        const late = new Promise((_, reject) => { timer = setTimeout(() => reject(new Error('no answer in time')), partMs); });
        try {
          return await Promise.race([Promise.resolve().then(() => object[name](args)), late]);
        } catch (err) {
          if (SAID.has(err?.code)) throw isKnown(err) ? err : new OnlineError(err.code, String(err.message));
          log(`${part}.${name}: ${err?.stack || err}`);
          throw new OnlineError('unavailable', WORDS[part] || 'Your files could not be reached. Try again in a moment.');
        } finally {
          clearTimeout(timer);
        }
      };
    }
    return [part, calls];
  }));

  const office = {
    data, mount, origin, callers, limits, source, log, identity,
    version: JSON.parse(fs.readFileSync(path.join(ROOT, 'apps/desktop/package.json'), 'utf8')).version,
    files: programFiles([{ folder: program, at: '' }, { folder: browser, at: 'online/' }]),
    closing: false,
    shares,
    settings: wrapped.settings,
    part: (name) => wrapped[name],
    mayStart() {
      const working = [...desks.values()].filter((d) => d.engine && !d.engine.ended).length;
      if (working >= limits.engines) refuse('unavailable', 'Too many people are working here at the moment. Try again in a few minutes.');
    },
    async deskFor(person) {
      const key = personKey(person.id);
      // A desk being cleared is finished first: the next one starts from an empty scratch folder.
      while (leaving.has(key)) await leaving.get(key);
      if (office.closing) refuse('unavailable', 'The server is stopping. Try again in a moment.');
      let desk = desks.get(key);
      if (!desk) desks.set(key, desk = new Desk({ person, office }));
      if (!desk.windows.size) desk.idleSince = Date.now();
      return desk;
    },
    /** Whether somebody at work here has changed a file and not saved it, or this person's desk keeps a copy of such work. */
    async unsaved(id, own) {
      const said = await Promise.all([...desks.values()].map((desk) => desk.unsaved(id, { kept: desk === own })));
      return said.includes(true);
    },
    /** A window whose person is signed out hears nothing more until they are back. */
    hush(id) {
      for (const desk of desks.values()) desk.windows.get(id)?.stream?.end();
    },
  };

  const clear = (key, desk) => {
    desks.delete(key);
    const done = desk.close().catch((err) => log(`clearing a desk: ${err.stack}`)).finally(() => leaving.delete(key));
    leaving.set(key, done);
    return done;
  };
  const clock = setInterval(() => {
    const now = Date.now();
    for (const [key, desk] of desks) {
      if (desk.idle(now)) clear(key, desk);
      else desk.tick(now);
    }
  }, Math.max(50, Math.min(1000, limits.graceMs / 4, limits.idleMs / 4)));
  clock.unref();

  const handle = httpFor(office);
  const servers = new Set();

  return {
    handle,
    limits,
    /** Everybody at work here now: for tests, and never for a page. */
    desks: () => [...desks.values()],
    /**
     * A server of its own. Without the host's identity part it only ever listens to this computer. `before(req, res)`
     * is asked first, and answers true for an address it has seen to itself: the sign-in's.
     */
    async listen({ port = 8790, host = '127.0.0.1', before = null } = {}) {
      if (identity.development && !isLoopbackName(host)) throw new Error('This server has no sign-in, so it listens on 127.0.0.1 only. To listen elsewhere, give it an identity part (docs/ONLINE.md).');
      const server = http.createServer({ requestTimeout: 5 * 60 * 1000, headersTimeout: 20 * 1000, maxHeaderSize: 16 * 1024 }, before ? async (req, res) => { if (!(await before(req, res))) await handle(req, res); } : handle);
      server.maxConnections = 2000;
      await new Promise((resolve, reject) => {
        server.once('error', reject);
        server.listen(port, host, resolve);
      });
      servers.add(server);
      return server;
    },
    /** The person signed out: their unsaved work is kept as recovery copies and their files are let go, now. */
    async end({ issuer, subject }) {
      const key = personKey(idOf({ issuer, subject }));
      const desk = desks.get(key);
      if (desk) clear(key, desk);
      await leaving.get(key);
    },
    async close() {
      office.closing = true;
      clearInterval(clock);
      for (const [key, desk] of [...desks]) clear(key, desk);
      await Promise.all(leaving.values());
      await Promise.all([...servers].map((s) => new Promise((resolve) => { s.close(resolve); s.closeAllConnections(); })));
    },
  };
}
