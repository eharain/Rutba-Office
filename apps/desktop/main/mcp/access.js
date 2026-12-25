// Who may use the AI tools, where, and what they did (D-2026-10-16-06, -07).
//
// Off unless the person turns them on in Rutba Office: for this session, which
// ends when the Rutba Office that turned them on closes, or always. The
// setting is read afresh for every call, so switching it off takes effect at
// once, mid-conversation. Every call is kept in a log the person can read in
// the AI Tools window: the tool, the files it named or the mail account,
// calendar, address book or database it used and the step that needed,
// whether it was done and how long it took, and never what it read.

import fs from 'node:fs';
import path from 'node:path';
import { folderEntries, allows, refusalFor, FOLDERS_KEY } from './reach.js';
import { describeProcesses, isToolsCommand } from './processes.js';
import { lockerWatch } from './locker-marks.js';

export const MODE_KEY = 'ai.tools.mode';
export const SESSION_KEY = 'ai.tools.sessionPid';
export { FOLDERS_KEY };
export const MODES = ['off', 'session', 'always'];
export const LOG_FILE = 'ai-tools-log.jsonl';
const LOG_KEEP = 500;

/** Whether a process is running. */
export function alive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err.code === 'EPERM';
  }
}

/**
 * Whether the tools answer now, and if not, the sentence that says how to
 * turn them on. `settings` is the settings object as saved (settings.json).
 */
export function openNow(settings, { isAlive = alive } = {}) {
  // AI Tools is an add-on (D-2026-10-20-19): not added in Choose apps, the tools answer nothing.
  const choice = settings?.['apps.choice'];
  if (choice && !(Array.isArray(choice.addons) && choice.addons.includes('ai'))) {
    return { open: false, mode: 'off', reason: 'AI Tools is not added to this copy of Rutba Office. To add it, open Rutba Office, choose Choose apps in the launcher, and turn on AI Tools under Add-ons.' };
  }
  const mode = MODES.includes(settings?.[MODE_KEY]) ? settings[MODE_KEY] : 'off';
  if (mode === 'always') return { open: true, mode };
  if (mode === 'session' && isAlive(Number(settings?.[SESSION_KEY]))) return { open: true, mode };
  return {
    open: false,
    mode: mode === 'session' ? 'off' : mode,
    reason: 'Rutba Office’s AI tools are off. To let an AI app on this computer use them, open Rutba Office and choose AI Tools from the app menu, then turn them on for this session or always.',
  };
}

/**
 * The folders the tools may read, as saved: absolute paths, resolved. Each
 * folder has its own step (reach.js): `want` 'prepare' gives those the tools
 * may also make new files in. A folder given before 2.19 (a path alone)
 * allows both, as it did.
 */
export function foldersOf(settings, want = 'read') {
  return [...new Set(folderEntries(settings?.[FOLDERS_KEY]).filter((f) => path.isAbsolute(f.path) && allows(f.step, want)).map((f) => path.resolve(f.path)))];
}

const inside = (folder, p) => {
  const rel = path.relative(folder, p);
  return rel === '' || (!!rel && !rel.startsWith('..') && !path.isAbsolute(rel));
};
const same = (a, b) => (process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b);
const insideAny = (folders, p) => folders.some((f) => (process.platform === 'win32' ? inside(f.toLowerCase(), p.toLowerCase()) : inside(f, p)) || same(f, p));

/**
 * The full path of `given` if it lies in one of `folders`, and where it
 * really is, its links followed; else an error that says which folders it
 * may use. A relative path is taken from the first folder. A path through a
 * link that leads out of the folders is refused too: what counts is where
 * the file really is.
 */
function placeIn(folders, given) {
  if (!folders.length) throw new Error('No folder has been given to the AI tools yet. In Rutba Office, choose AI Tools from the app menu and add a folder.');
  const raw = String(given || '').trim();
  if (!raw) throw new Error('A file or folder name is needed.');
  const full = path.resolve(path.isAbsolute(raw) ? raw : path.join(folders[0], raw));
  // Where it really is: the deepest part of the path that exists, its links followed.
  let probe = full;
  while (!fs.existsSync(probe) && path.dirname(probe) !== probe) probe = path.dirname(probe);
  let real = full;
  try {
    real = path.join(fs.realpathSync.native(probe), path.relative(probe, full));
  } catch {
    real = full;
  }
  const realFolders = folders.map((f) => { try { return fs.realpathSync.native(f); } catch { return f; } });
  if (!insideAny(folders, full) || !insideAny(realFolders, real)) {
    throw new Error(`The AI tools may only use these folders: ${folders.join('; ')}. ${raw} is outside them.`);
  }
  return { full, real };
}

/**
 * The folder rule alone, for a caller that then applies the Locker rule
 * itself, in its own words (picture-tools.js). Every other caller uses
 * `resolveIn`.
 */
export const withinFolders = (folders, given) => placeIn(folders, given).full;

/**
 * The full path of a file or folder a tool may use: in one of `folders`
 * (the rule above), and not a Locker folder, in one, or one of the Locker's
 * own things (locker-marks.js), by its name here or by where it really is.
 * Every tool that lists, reads, makes or changes a file names it through
 * here, so the one rule holds for all of them.
 */
export function resolveIn(folders, given) {
  const { full, real } = placeIn(folders, given);
  const watch = lockerWatch();
  if (watch.within(full) || (real !== full && watch.within(real))) {
    let folder = false;
    try { folder = fs.statSync(full).isDirectory(); } catch { folder = false; }
    throw Object.assign(new Error(`${path.basename(full)} is ${folder ? 'a Locker folder' : 'in a Locker folder'}, and the AI tools use nothing there.`), { locker: true });
  }
  return full;
}

/**
 * A path for a new file: in the folders, and not a file already there (the
 * tools never overwrite). One in a folder set to Read only (`readOnly`) is
 * refused, naming the folder and where its setting is.
 */
export function newFileIn(folders, given, extensions, readOnly = []) {
  let full;
  try {
    full = resolveIn(folders, given);
  } catch (err) {
    if (err?.locker) throw new Error('The AI tools make nothing in a Locker folder.');
    let inRead = null;
    try { inRead = readOnly.length ? resolveIn(readOnly, given) : null; } catch (e) { if (e?.locker) throw new Error('The AI tools make nothing in a Locker folder.'); inRead = null; }
    if (!inRead) throw err;
    const folder = readOnly.find((f) => insideAny([f], inRead));
    throw new Error(refusalFor('folder', folder, 'read', 'prepare'));
  }
  const ext = path.extname(full).toLowerCase();
  if (extensions && !extensions.includes(ext)) throw new Error(`The file must end in ${extensions.join(' or ')}.`);
  if (fs.existsSync(full)) throw new Error(`${path.basename(full)} already exists, and the AI tools never overwrite a file. Choose another name.`);
  return full;
}

/** Keep one call in the log, the newest last, the oldest dropped past LOG_KEEP. */
export function logCall(dir, entry) {
  const file = path.join(dir, LOG_FILE);
  try {
    fs.mkdirSync(dir, { recursive: true });
    const lines = fs.existsSync(file) ? fs.readFileSync(file, 'utf8').split('\n').filter(Boolean) : [];
    lines.push(JSON.stringify(entry));
    fs.writeFileSync(file, `${lines.slice(-LOG_KEEP).join('\n')}\n`);
  } catch {
    // A log that cannot be written does not stop the work, and is not the work.
  }
}

export const CONNECTIONS_FILE = 'ai-tools-connections.json';

/** How long a process found to be the entry's own is not asked about again while it still runs. */
const CHECKED_FOR = 60_000;

/** When this process started: with its number, the two name one process. */
export const startedAt = () => Math.round(Date.now() - process.uptime() * 1000);

/**
 * Whether what holds an entry's number now (processes.js) is the process that
 * made the entry: started no later than the start the entry kept, and not
 * long before it. A process given the number afterwards started later.
 */
export function sameProcess(entry, found) {
  const kept = Number(entry?.started);
  return Boolean(found) && kept > 0 && found.started <= kept + 2000 && found.started >= kept - 60_000;
}

const readAll = (dir) => {
  try {
    const all = JSON.parse(fs.readFileSync(path.join(dir, CONNECTIONS_FILE), 'utf8'));
    return all && typeof all === 'object' ? all : {};
  } catch {
    return {};
  }
};

const sleep = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);

/**
 * One try at changing the connections file, which one process changes at a
 * time: several tools processes and Rutba Office write it, and two starting
 * together must not lose each other's entry. A lock file marks who is
 * writing, one left by a process stopped in the middle is taken away after
 * five seconds, and the file is written whole beside itself and then put in
 * place, so nobody reads half of it. `change(all)` answers false when there is
 * nothing to write. Answers false when another process was in the way and the
 * change is to be tried again; with `last`, it is made without the lock.
 */
function tryRewrite(dir, change, last) {
  const file = path.join(dir, CONNECTIONS_FILE);
  const lock = `${file}.lock`;
  const tmp = `${file}.${process.pid}.tmp`;
  let held = false;
  try {
    fs.mkdirSync(dir, { recursive: true });
    try {
      fs.writeFileSync(lock, String(process.pid), { flag: 'wx' });
      held = true;
    } catch {
      try {
        if (Date.now() - fs.statSync(lock).mtimeMs > 5000) fs.rmSync(lock, { force: true });
      } catch {
        /* let go since */
      }
      if (!last) return false;
    }
    const all = readAll(dir);
    if (change(all) === false) return true;
    fs.writeFileSync(tmp, JSON.stringify(all, null, 2));
    try {
      fs.renameSync(tmp, file);
    } catch (err) {
      // Windows refuses for a moment while somebody reads the file.
      if (last) throw err;
      return false;
    }
    return true;
  } catch {
    // Who is connected is shown, not needed: the work goes on.
    return true;
  } finally {
    try { fs.rmSync(tmp, { force: true }); } catch { /* none there */ }
    if (held) try { fs.rmSync(lock, { force: true }); } catch { /* taken for stale */ }
  }
}

const WAIT_FOR_TURN = 3000;
const aMoment = () => 5 + Math.random() * 15;

/** The change made before this returns, waiting for its turn: for the tools' own process, which shows no window. */
function rewrite(dir, change) {
  const until = Date.now() + WAIT_FOR_TURN;
  while (!tryRewrite(dir, change, Date.now() >= until)) sleep(aMoment());
}

/** Changes waiting for their turn, by folder: each is made after those before it. */
const waiting = new Map();

/**
 * The same for Rutba Office itself, whose windows must not stand still
 * meanwhile: made at once when nobody else is writing, else a moment later.
 * Settles when it is written.
 */
function rewriteSoon(dir, change) {
  return new Promise((resolve) => {
    const line = waiting.get(dir);
    if (line) {
      line.push({ change, resolve });
      return;
    }
    const mine = [{ change, resolve }];
    waiting.set(dir, mine);
    const until = Date.now() + WAIT_FOR_TURN;
    const go = () => {
      const all = (entries) => mine.map((one) => one.change(entries) !== false).includes(true);
      if (!tryRewrite(dir, all, Date.now() >= until)) {
        setTimeout(go, aMoment());
        return;
      }
      waiting.delete(dir);
      for (const one of mine) one.resolve();
    };
    go();
  });
}

/**
 * Who is connected: one entry per AI app that has started the tools and not
 * yet gone, with what it said it is (its name and version), where it connects
 * from, when it connected, when it last asked for something, and when the
 * tools' process started. Kept by the tools' process (node.js) and by Rutba
 * Office, which hears from it over the channel; read by the AI Tools window.
 */
export function writeConnection(dir, pid, entry) {
  rewrite(dir, entryChange(pid, entry));
}

const entryChange = (pid, entry) => (all) => {
  if (!entry) {
    if (!(pid in all)) return false;
    delete all[pid];
  } else {
    // Nothing of an earlier process that had the number is carried into this one's entry.
    all[pid] = { ...(all[pid]?.started === entry.started ? all[pid] : {}), ...entry, pid };
  }
  return true;
};

/**
 * The AI apps connected now, the newest first. An entry counts only while the
 * very process that made it runs: one whose number is `held` (its channel to
 * Rutba Office is open), or whose number and start time both match what the
 * system says. The others, those from before entries kept a start time among
 * them, are taken out of the file. When the system cannot be asked, none is
 * taken for gone. `seen` keeps what was checked, so a list read every few
 * seconds does not ask each time.
 */
export async function readConnections(dir, { isAlive = alive, describe = describeProcesses, held = () => false, seen = new Map(), now = Date.now } = {}) {
  const live = [];
  const stale = [];
  const ask = [];
  for (const [key, c] of Object.entries(readAll(dir))) {
    const pid = Number(key);
    if (held(pid)) live.push(c);
    else if (!(Number(c?.started) > 0) || !isAlive(pid)) stale.push([key, c]);
    else if (now() - (seen.get(`${pid}:${c.started}`) ?? -Infinity) < CHECKED_FOR) live.push(c);
    else ask.push([key, c]);
  }
  if (ask.length) {
    try {
      const found = await describe(ask.map(([key]) => Number(key)));
      for (const [key, c] of ask) {
        if (sameProcess(c, found.get(Number(key)))) {
          seen.set(`${key}:${c.started}`, now());
          live.push(c);
        } else stale.push([key, c]);
      }
    } catch {
      live.push(...ask.map(([, c]) => c));
    }
  }
  if (stale.length) {
    await rewriteSoon(dir, (all) => {
      let changed = false;
      for (const [key, c] of stale) {
        // Only what was judged: an entry written for the number since stays.
        if (key in all && all[key]?.started === c?.started) {
          delete all[key];
          changed = true;
        }
      }
      return changed;
    });
  }
  return live.sort((a, b) => String(b.since).localeCompare(String(a.since)));
}

/**
 * The list as Rutba Office keeps it between readings. `read()` reads it, asking
 * the system what it must. `atOnce()` never waits for that: it answers what
 * `read` gives when nothing has to be asked, else the list as last read,
 * without any entry whose process has plainly gone since (that is quick to
 * tell, and the system can take seconds to answer on a busy computer).
 * `drop(pids)` takes ended entries off, also from a reading begun before they
 * ended. `options` are readConnections' own.
 */
export function connectionList(dir, options = {}) {
  let last = [];
  let reading = null;
  let dropped = 0;
  const seen = new Map(); // what was checked, so a list read again does not ask the system again
  const isAlive = options.isAlive || alive;
  const held = options.held || (() => false);
  const present = () => last.filter((c) => held(Number(c.pid)) || isAlive(Number(c.pid)));
  const read = () => {
    if (reading) return reading;
    const at = dropped;
    const mine = readConnections(dir, { seen, ...options }).then((list) => {
      if (at === dropped) last = list;
      return list;
    }).finally(() => { if (reading === mine) reading = null; });
    reading = mine;
    return mine;
  };
  return {
    read,
    atOnce: () => Promise.race([read(), new Promise((resolve) => setImmediate(() => resolve(present())))]),
    drop(pids) {
      const gone = new Set(pids.map(Number));
      last = last.filter((c) => !gone.has(Number(c.pid)));
      dropped += 1;
      reading = null;
    },
  };
}

/**
 * Rutba Office's side of the list, for its channel (channel.js): `said` takes
 * a tools' process's `connection` request, keeping only what an entry holds;
 * `closed` takes that connection's end, which ends the entry at once, also when
 * the process was stopped by force. `held(pid)` says a process is connected
 * now. Closing the channel from this side ends no entry.
 */
export function connectionKeeper(dir) {
  const open = new Set();
  const held = (pid) => [...open].some((c) => c.pid === pid);
  const str = (v, n) => (v == null ? undefined : String(v).slice(0, n));
  return {
    held,
    said(params, client) {
      const at = Number(params.pid);
      if (!Number.isInteger(at) || at <= 0) throw new Error('A connection needs its process.');
      const e = params.entry && typeof params.entry === 'object' ? params.entry : null;
      if (e) open.add(Object.assign(client, { pid: at }));
      else open.delete(client);
      rewriteSoon(dir, entryChange(at, e && Object.fromEntries(Object.entries({ client: str(e.client, 80), clientVersion: str(e.clientVersion, 40), where: str(e.where, 64), since: str(e.since, 40), last: e.last === null ? null : str(e.last, 40), lastTool: str(e.lastTool, 60), started: Number(e.started) > 0 ? Number(e.started) : undefined }).filter(([, v]) => v !== undefined))));
    },
    closed(client, stopping) {
      if (open.delete(client) && !stopping && !held(client.pid)) rewriteSoon(dir, entryChange(client.pid, null));
    },
  };
}

/**
 * The person's Disconnect for an AI app on this computer: the tools' process
 * that made the entry is stopped, and only that one. Its number and start
 * time must both match and its command be the AI tools' own, so no other
 * program is ever stopped. The entry goes; it stays, with a reason, when the
 * system could not say what holds the number. Answers whether a process was
 * stopped.
 */
export async function endConnection(dir, pid, { isAlive = alive, describe = describeProcesses, kill = (p) => process.kill(p), own = process.pid } = {}) {
  const at = Number(pid);
  const entry = readAll(dir)[at];
  if (!entry) return false;
  let stopped = false;
  if (at !== own && isAlive(at)) {
    const unchecked = 'Rutba Office could not check which program that is, so nothing was stopped.';
    let found = null;
    try {
      found = (await describe([at])).get(at) || null;
    } catch {
      throw new Error(unchecked);
    }
    const theirs = sameProcess(entry, found);
    if (theirs && !found.command) throw new Error(unchecked);
    if (theirs && isToolsCommand(found.command)) {
      try {
        kill(at);
        stopped = true;
      } catch (err) {
        if (err.code !== 'ESRCH') throw new Error(`Rutba Office could not stop it: ${err.message}`);
      }
    }
  }
  await rewriteSoon(dir, entryChange(at, null));
  return stopped;
}

/** The log, newest first. */
export function readLog(dir, limit = 100) {
  try {
    return fs.readFileSync(path.join(dir, LOG_FILE), 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l)).reverse().slice(0, limit);
  } catch {
    return [];
  }
}

/** Make a folder for new files, answering how to take away what was made if nothing comes to be in it. */
export function folderFor(dir) {
  const first = fs.mkdirSync(dir, { recursive: true });
  return () => {
    if (!first) return;
    for (let d = dir; ; d = path.dirname(d)) {
      try {
        fs.rmdirSync(d);
      } catch {
        return;
      }
      if (d === first || path.dirname(d) === d) return;
    }
  };
}

/** A new file written once: one that appeared since it was looked for is left as it is, and one that could not be written whole is taken away with any folder made for it. */
export function writeOnce(file, bytes) {
  const undo = folderFor(path.dirname(file));
  let handle;
  try {
    handle = fs.openSync(file, 'wx');
  } catch (err) {
    undo();
    if (err.code === 'EEXIST') throw new Error(`${path.basename(file)} appeared meanwhile, and the AI tools never overwrite a file. Nothing was written. Choose another name.`);
    throw err;
  }
  try {
    fs.writeFileSync(handle, bytes);
  } catch (err) {
    fs.closeSync(handle);
    fs.rmSync(file, { force: true });
    undo();
    throw err;
  }
  fs.closeSync(handle);
}
