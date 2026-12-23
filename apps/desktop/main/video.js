// Video's work for the AI tools: a new video made from clips in order, each
// with a start and an end, and plain title cards between them, written by the
// hidden render run that the command line uses (render-run.js).
//
// Nothing here chooses a folder or a file name: the caller hands over places
// it has already checked. A run has a folder of its own, for its profile and
// for the video while it is being written, so the profile of the Office in
// use is never opened a second time and none of its settings change. The
// video is put where it was asked for only when it is whole, and never over a
// file. One export at a time for a profile, whichever program asks. No
// Electron here: the same service runs in the tools program an AI app starts.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn as spawnChild, execFile, execFileSync } from 'node:child_process';
import { pipeline } from 'node:stream/promises';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { probeMedia } from '@rutba/media/probe';
import { emptyProject, addMedia, addTitle, trimStart, trimEnd, clipById, projectDuration } from '@rutba/studio/project';
import { writeRvid } from '@rutba/studio/rvid';
import { presetBytes, projectFrame } from '@rutba/studio/presets';

/** How a render run is asked for, as docs/VIDEO-COMMAND-LINE.md gives it. The run itself is the core's (render-run.js), which a pack does not import; a test holds the two to the same word. */
export const RENDER_FLAG = '--render=';

export const VIDEO_ENDINGS = ['.mp4', '.m4v', '.mov', '.webm', '.mkv'];
export const SHAPES = ['landscape', 'square', 'vertical'];
export const QUALITIES = ['high', 'medium', 'low'];
export const MOST_ITEMS = 200;
export const MOST_SECONDS = 4 * 3600;
export const TITLE_SECONDS = 3;
const MOST_TITLE = 200;
const WHOLE_READ = 64 * 1024 * 1024;
const HEAD_READ = 8 * 1024 * 1024;
const MARGIN = 64 * 1024 * 1024;
const FOLDER_PREFIX = 'rutba-video-';
const LOCK_NAME = 'video-export.lock';
const EPS = 0.0005;
/** How much of a video is copied at a time, for a video that goes to another disk. */
const COPY_PIECE = 4 * 1024 * 1024;

/** Something asked for that cannot be done, in words for the person: nothing was written. */
function refuse(message, extra = {}) {
  return Object.assign(new Error(message), { refused: true, ...extra });
}

const round = (n) => Math.round(n * 1000) / 1000;
const megabytes = (n) => (n >= 1024 ** 3 ? `${(n / 1024 ** 3).toFixed(1)} GB` : `${Math.max(1, Math.round(n / 1024 ** 2))} MB`);
/** A length in plain words: "8 s", "2 min 5 s", "1 h 3 min". */
export function lengthWords(seconds) {
  const s = Math.max(0, Math.round(Number(seconds) || 0));
  if (s < 60) return `${s < 10 ? Math.round((Number(seconds) || 0) * 10) / 10 : s} s`;
  if (s < 3600) return `${Math.floor(s / 60)} min${s % 60 ? ` ${s % 60} s` : ''}`;
  return `${Math.floor(s / 3600)} h${Math.floor((s % 3600) / 60) ? ` ${Math.floor((s % 3600) / 60)} min` : ''}`;
}

function readAt(fd, at, length) {
  const b = Buffer.alloc(length);
  const got = fs.readSync(fd, b, 0, length, at);
  return got === length ? b : b.subarray(0, got);
}

/**
 * The parts of an MP4 that say what it is, from a file too large to read
 * whole: its first box and its movie box, which a camera or a phone writes
 * after the pictures.
 */
function mp4Heads(fd, size) {
  const parts = [];
  let at = 0;
  for (let n = 0; n < 4096 && at + 8 <= size; n++) {
    const head = readAt(fd, at, 16);
    if (head.length < 8) break;
    let length = head.readUInt32BE(0);
    const type = head.toString('latin1', 4, 8);
    if (length === 1 && head.length >= 16) length = Number(head.readBigUInt64BE(8));
    else if (length === 0) length = size - at;
    if (length < 8) break;
    if ((type === 'ftyp' || type === 'moov') && length <= WHOLE_READ) parts.push(readAt(fd, at, length));
    if (type === 'moov') break;
    at += length;
  }
  return parts.length ? Buffer.concat(parts) : null;
}

/** What a clip is: its length, its picture's size and whether it has sound. Throws a refusal for a file that is no video. */
export function readClip(file, { whole = WHOLE_READ } = {}) {
  const name = path.basename(file);
  let stat;
  try {
    stat = fs.statSync(file);
  } catch {
    throw refuse(`${name} was not found.`);
  }
  if (!stat.isFile()) throw refuse(`${name} is not a file.`);
  if (!VIDEO_ENDINGS.includes(path.extname(file).toLowerCase())) throw refuse(`${name} is not a video the AI tools can use: a clip ends in ${VIDEO_ENDINGS.join(', ')}.`);
  let probe = null;
  const fd = fs.openSync(file, 'r');
  try {
    if (stat.size <= whole) {
      probe = probeMedia(new Uint8Array(readAt(fd, 0, stat.size)), { complete: true });
    } else {
      const head = readAt(fd, 0, Math.min(HEAD_READ, stat.size));
      const bytes = head.toString('latin1', 4, 8) === 'ftyp' ? mp4Heads(fd, stat.size) : head;
      probe = bytes ? probeMedia(new Uint8Array(bytes)) : null;
    }
  } finally {
    fs.closeSync(fd);
  }
  if (!probe || !probe.hasVideo) throw refuse(`${name} is not a video with a picture that the AI tools can read.`);
  const duration = Number(probe.duration);
  if (!(duration > 0)) throw refuse(`The length of ${name} cannot be read, so it cannot be used as a clip.`);
  return { duration: round(duration), hasAudio: Boolean(probe.hasAudio), width: probe.width || null, height: probe.height || null, size: stat.size };
}

/**
 * The project for a list of clips and title cards, in order.
 *
 * `items`: `{ file, from?, to? }` for a clip (a whole path the caller has
 * checked; seconds into the clip) or `{ title, seconds? }` for a card.
 * Throws a refusal that names the item; reads the clips and writes nothing.
 * `known` holds what each clip turned out to be, by its path, so a clip used
 * many times is read once; a caller that plans twice hands the same one over.
 *
 * @returns {{ doc: object, seconds: number, clips: number, titles: number, sound: boolean }}
 */
export function planVideo({ items, shape = 'landscape', quality = 'high', fit = 'fill' } = {}, { read = readClip, known: clipsRead = new Map() } = {}) {
  if (!Array.isArray(items) || !items.length) throw refuse('A video needs at least one clip or title.');
  if (items.length > MOST_ITEMS) throw refuse(`A video made here holds at most ${MOST_ITEMS} clips and titles; ${items.length} were given.`);
  if (!SHAPES.includes(shape)) throw refuse(`The shape is one of ${SHAPES.join(', ')}.`);
  if (!QUALITIES.includes(quality)) throw refuse(`The quality is one of ${QUALITIES.join(', ')}.`);
  if (!['fill', 'whole'].includes(fit)) throw refuse('A clip either fills the frame ("fill") or is shown whole ("whole").');
  const base = emptyProject();
  let doc = { ...base, size: shape, options: { ...base.options, aspect: shape, quality } };
  let at = 0;
  let clips = 0;
  let titles = 0;
  let sound = false;
  items.forEach((item, i) => {
    const nth = i + 1;
    if (item && typeof item.file === 'string' && item.file) {
      const name = path.basename(item.file);
      const what = `Item ${nth} (${name})`;
      if (!clipsRead.has(item.file)) clipsRead.set(item.file, read(item.file));
      const known = clipsRead.get(item.file);
      const from = item.from === undefined || item.from === null ? 0 : Number(item.from);
      let to = item.to === undefined || item.to === null ? known.duration : Number(item.to);
      if (!Number.isFinite(from) || from < 0) throw refuse(`${what}: its start is not a number of seconds from 0.`);
      if (!Number.isFinite(to)) throw refuse(`${what}: its end is not a number of seconds.`);
      if (from >= known.duration) throw refuse(`${what}: it starts at ${from} s, but the clip is ${known.duration} s long.`);
      if (to > known.duration + 0.05) throw refuse(`${what}: it ends at ${to} s, but the clip is ${known.duration} s long.`);
      to = Math.min(to, known.duration);
      if (to - from < 0.1) throw refuse(`${what}: its end, ${to} s, must come at least a tenth of a second after its start, ${from} s.`);
      const added = addMedia(doc, { url: item.file, name, kind: 'video', ...known }, { at, lane: 0 });
      const id = added.ids.find((k) => clipById(added.doc, k)?.type === 'video') || added.ids[0];
      doc = added.doc;
      if (fit === 'whole') doc = { ...doc, patches: doc.patches.map((p) => (p.id === id ? { ...p, fit: 'contain' } : p)) };
      if (to < known.duration - EPS) doc = trimEnd(doc, id, at + to);
      if (from > EPS) doc = trimStart(doc, id, at + from, { ripple: true });
      at = round(at + (to - from));
      clips += 1;
      sound = sound || known.hasAudio;
    } else if (item && typeof item.title === 'string') {
      const text = item.title.trim();
      if (!text) throw refuse(`Item ${nth}: the title has no words.`);
      if (text.length > MOST_TITLE) throw refuse(`Item ${nth}: a title holds at most ${MOST_TITLE} characters; this one has ${text.length}.`);
      const seconds = item.seconds === undefined || item.seconds === null ? TITLE_SECONDS : Number(item.seconds);
      if (!Number.isFinite(seconds) || seconds < 1 || seconds > 30) throw refuse(`Item ${nth}: a title is shown for 1 to 30 seconds.`);
      const added = addTitle(doc, 'title', { at, text });
      doc = trimEnd(added.doc, added.ids[0], at + seconds);
      at = round(at + seconds);
      titles += 1;
    } else {
      throw refuse(`Item ${nth} is neither a clip (a "path") nor a title (a "title").`);
    }
  });
  const seconds = projectDuration(doc);
  if (seconds > MOST_SECONDS) throw refuse(`A video made here runs for at most ${lengthWords(MOST_SECONDS)}; this one would run for ${lengthWords(seconds)}.`);
  return { doc, seconds, clips, titles, sound };
}

/** About how large the video comes out, in bytes. */
export function videoBytes({ doc, seconds, sound }) {
  const quality = doc.options?.quality || 'high';
  return presetBytes('project', seconds, { quality, frame: projectFrame(doc), fps: Number(doc.options?.fps) || 30, sound }) || 0;
}

function freeOn(dir) {
  try {
    const s = fs.statfsSync(dir);
    return Number(s.bavail) * Number(s.bsize);
  } catch {
    return null;
  }
}

function sameDisk(a, b) {
  try {
    return fs.statSync(a).dev === fs.statSync(b).dev;
  } catch {
    return false;
  }
}

function alive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err?.code === 'EPERM';
  }
}

/**
 * A render run and everything it started, stopped: on Windows the whole tree,
 * with no window. `wait`: this program is ending, so the stop is waited for
 * (nothing started here would outlive it otherwise). Once the run has ended
 * its number may be another program's, so nothing is done.
 */
function stopTree(child, wait = false) {
  if (!child?.pid || child.exitCode !== null || child.signalCode !== null) return;
  if (process.platform === 'win32') {
    try {
      const args = ['/pid', String(child.pid), '/T', '/F'];
      if (wait) execFileSync('taskkill.exe', args, { windowsHide: true, stdio: 'ignore', timeout: 5000 });
      else execFile('taskkill.exe', args, { windowsHide: true }, () => {});
    } catch { /* the plain stop below is enough */ }
  }
  try {
    child.kill('SIGKILL');
  } catch { /* gone already */ }
}

/**
 * A run's folder removed; false when something in it is still held. The mark
 * of whose it is goes last, so a folder that cannot be cleared yet still says
 * so and is swept later.
 */
function removeFolder(folder, tries = 3) {
  try {
    for (const name of fs.readdirSync(folder)) if (name !== 'owner') removeTree(path.join(folder, name), { retries: tries });
    removeTree(folder, { retries: tries });
    return true;
  } catch (err) {
    return err?.code === 'ENOENT';
  }
}

/**
 * The hidden copy that a run was writing beside the video's place, when it had
 * one: its folder names it in `part`. Only ever a name this service gives, with
 * the number of the program that made the run in it.
 */
function partOf(folder) {
  try {
    const owner = fs.readFileSync(path.join(folder, 'owner'), 'utf8').trim();
    const part = fs.readFileSync(path.join(folder, 'part'), 'utf8');
    const name = path.basename(part);
    return /^\d+$/.test(owner) && path.isAbsolute(part) && name.startsWith('.') && name.endsWith(`.${owner}.part`) ? part : null;
  } catch {
    return null;
  }
}

/** All that a run left: the half copy beside the video's place, then its folder, which names that copy until it has gone. */
function removeRun(folder, tries) {
  const part = partOf(folder);
  if (part) {
    try {
      fs.unlinkSync(part);
    } catch (err) {
      if (err?.code !== 'ENOENT') return false;
    }
  }
  return removeFolder(folder, tries);
}

/** A copy that can be stopped part way, to a name no file has. Over once the new file is let go, whole or not. */
async function copyNew(from, to, signal) {
  const out = fs.createWriteStream(to, { flags: 'wx', highWaterMark: COPY_PIECE });
  try {
    await pipeline(fs.createReadStream(from, { highWaterMark: COPY_PIECE }), out, { signal });
  } finally {
    if (!out.closed) await new Promise((resolve) => { out.once('close', resolve); });
  }
}

/** A name taken for a video that never got it: the empty file goes, and only an empty one. */
function dropEmpty(file) {
  try {
    if (fs.statSync(file).size === 0) fs.unlinkSync(file);
  } catch { /* not there */ }
}

/**
 * What the render run is started with: the tray and the checks' own settings
 * are not handed on, the packs folder and its key are, and the window stays
 * off every screen.
 */
export function renderEnv(base, packsDir) {
  const env = {};
  for (const [k, v] of Object.entries(base || {})) {
    if (/^RUTBA_/i.test(k) && !/^RUTBA_(PACKS_DIR|PACK_PUBLIC_KEY)$/i.test(k)) continue;
    if (/^ELECTRON_RUN_AS_NODE$/i.test(k)) continue;
    env[k] = v;
  }
  if (packsDir) env.RUTBA_PACKS_DIR = packsDir;
  return { ...env, RUTBA_OFFICE_TRAY: '0', RUTBA_WINDOW_DISPLAY: 'offscreen' };
}

/** A name beside `target` that no file has: "film (2).mp4", "film (3).mp4". */
function freeName(target) {
  const { dir, name, ext } = path.parse(target);
  for (let n = 2; n < 1000; n++) {
    const next = path.join(dir, `${name} (${n})${ext}`);
    if (!fs.existsSync(next)) return next;
  }
  throw new Error(`There are too many files named like ${path.basename(target)}.`);
}

/**
 * @param {object} deps
 * @param {() => ({ exe: string, args?: string[], packsDir?: string|null })|null} deps.launch How this copy of
 *   Office is started for a render run: the core says, since only it knows where it is installed.
 * @param {string|null} deps.dataDir The profile's folder, where the mark of the one export is kept; a call may name it instead.
 */
export function createVideoService({
  launch = null,
  dataDir = null,
  tempRoot = os.tmpdir(),
  spawn = spawnChild,
  free = freeOn,
  same = sameDisk,
  stop = stopTree,
  pidAlive = alive,
  env = process.env,
  formatWait = 20000,
  goneWait = 8000,
  read = readClip,
  onExit = (fn) => process.once('exit', fn),
} = {}) {
  let run = null;
  let watching = false;
  let lockFile = dataDir ? path.join(dataDir, LOCK_NAME) : null;
  /** The profile's folder, when the caller is the one who knows it (the tools program learns it after this is made). */
  const inProfile = (dir) => {
    if (typeof dir === 'string' && dir && !(run && !run.over)) lockFile = path.join(dir, LOCK_NAME);
  };

  /**
   * The folder of a run that is over, cleared. What the run held open is let
   * go a moment after it ends, so a folder that cannot be cleared at once is
   * tried again, and once more as this program ends.
   */
  const left = new Set();
  const clearRun = (folder, tries = 3, after = [1000, 4000, 15000]) => {
    if (removeRun(folder, tries)) return left.delete(folder);
    left.add(folder);
    if (after.length) setTimeout(() => clearRun(folder, tries, after.slice(1)), after[0]).unref?.();
    return false;
  };

  /** The folder of a run that is over, removed; only ever a folder this service made. */
  const clearFolder = (folder) => {
    if (typeof folder !== 'string' || !path.basename(folder).startsWith(FOLDER_PREFIX)) return;
    if (path.resolve(path.dirname(folder)).toLowerCase() !== path.resolve(tempRoot).toLowerCase()) return;
    removeRun(folder);
  };

  /** Folders left by a program that ended before it could clear its own: each says whose it is. */
  const sweep = () => {
    let names = [];
    try {
      names = fs.readdirSync(tempRoot).filter((n) => n.startsWith(FOLDER_PREFIX));
    } catch { /* no such place */ }
    for (const name of names) {
      const folder = path.join(tempRoot, name);
      if (run && !run.over && run.folder === folder) continue;
      let owner = null;
      try {
        owner = Number(fs.readFileSync(path.join(folder, 'owner'), 'utf8'));
      } catch { /* not one of ours, or not yet marked */ }
      if (Number.isInteger(owner) && owner > 0 && (owner === process.pid || !pidAlive(owner))) removeRun(folder);
    }
  };

  /** The export another program is running for this profile, or null; a mark left by a program that has gone is cleared. */
  const heldElsewhere = () => {
    if (!lockFile) return null;
    let held;
    try {
      held = JSON.parse(fs.readFileSync(lockFile, 'utf8'));
    } catch (err) {
      if (err?.code === 'ENOENT') return null;
      held = null;
    }
    if (held && held.pid === process.pid && run && !run.over) return null;
    if (held && held.pid !== process.pid && pidAlive(held.pid)) return held;
    if (held?.folder) clearFolder(held.folder);
    try {
      fs.unlinkSync(lockFile);
    } catch { /* gone already */ }
    return null;
  };

  const takeLock = (r) => {
    if (!lockFile) return;
    try {
      fs.mkdirSync(path.dirname(lockFile), { recursive: true });
      fs.writeFileSync(lockFile, JSON.stringify({ pid: process.pid, started: r.started, folder: r.folder, name: path.basename(r.to) }), { flag: 'wx' });
    } catch (err) {
      if (err?.code === 'EEXIST') throw refuse('Another video is being exported. One is made at a time: video_export_state says how far it is.', { busy: true });
      throw err;
    }
  };

  const dropLock = () => {
    if (!lockFile) return;
    try {
      const held = JSON.parse(fs.readFileSync(lockFile, 'utf8'));
      if (held?.pid === process.pid) fs.unlinkSync(lockFile);
    } catch { /* nothing held */ }
  };

  /** A run is over: nothing of it is left running, its folder goes, and the mark is given up. */
  const finish = (r, state, { reason = null, result = null, wait = false } = {}) => {
    if (r.over) return;
    r.over = true;
    r.state = state;
    r.reason = reason;
    r.result = result;
    r.took = Math.round((Date.now() - r.started) / 100) / 10;
    if (!r.exited) stop(r.child, wait);
    r.halt.abort();
    // What the run held open is free once it has gone: its folder is tried again then.
    r.child?.once?.('close', () => clearRun(r.folder));
    if (r.placing && !wait) {
      // The video was being put in place: what was copied goes as soon as the copy lets go of it.
      left.add(r.folder);
      r.placing.finally(() => clearRun(r.folder)).catch(() => {});
    } else {
      if (r.held) dropEmpty(r.held);
      clearRun(r.folder, wait ? 8 : 3);
    }
    dropLock();
    r.settle();
  };

  /** The whole video copied beside where it is to go, under a hidden name that the run's folder keeps. */
  const copyBeside = async (r, made, target) => {
    const part = path.join(path.dirname(target), `.${path.basename(target)}.${process.pid}.part`);
    fs.writeFileSync(path.join(r.folder, 'part'), part);
    await copyNew(made, part, r.halt.signal);
    return part;
  };

  /**
   * The copy given its name, where links cannot be made. A rename goes over a
   * file, so the name is taken first with an empty file, which fails when there
   * is one, and the rename goes over that. Another program may look into the
   * new file for a moment, so a refused rename is tried again.
   */
  const giveName = async (r, part, target) => {
    fs.closeSync(fs.openSync(target, 'wx'));
    r.held = target;
    try {
      for (let tries = 0; ; tries++) {
        try {
          fs.renameSync(part, target);
          return;
        } catch (err) {
          if (tries >= 5) throw err;
          await new Promise((resolve) => { setTimeout(resolve, 100); });
          if (r.over) throw err;
        }
      }
    } finally {
      r.held = null;
      dropEmpty(target);
    }
  };

  /**
   * The whole video put where it was asked for, and never over a file: by a
   * link, after a copy when the disks differ; and where a link is refused (a
   * disk or a folder that has none), by a copy beside it that takes the name.
   * Null when the run was stopped meanwhile.
   */
  const place = async (r) => {
    const made = r.wrote || r.film;
    const size = fs.statSync(made).size;
    if (!(size > 0)) throw new Error('The export wrote an empty file.');
    let target = r.format && r.format.ext && `.${r.format.ext}` !== path.extname(r.to).toLowerCase()
      ? path.join(path.dirname(r.to), `${path.parse(r.to).name}.${r.format.ext}`)
      : r.to;
    let from = made;
    fs.mkdirSync(path.dirname(target), { recursive: true });
    if (!same(path.dirname(made), path.dirname(target))) from = await copyBeside(r, made, target);
    let links = true;
    for (let taken = 0; ;) {
      if (r.over) return null;
      try {
        if (links) fs.linkSync(from, target);
        else await giveName(r, from, target);
        break;
      } catch (err) {
        if (err?.code === 'EEXIST' && taken < 5) {
          taken += 1;
          target = freeName(target);
        } else if (err?.code !== 'EEXIST' && links) {
          links = false;
          if (from === made) from = await copyBeside(r, made, target);
        } else {
          throw err;
        }
      }
    }
    return { file: target, bytes: size };
  };

  const onLine = (r, line) => {
    const text = line.trim();
    if (!text.startsWith('{')) return;
    let e;
    try {
      e = JSON.parse(text);
    } catch {
      return;
    }
    if (!e || typeof e.event !== 'string' || r.over) return;
    if (e.event === 'step' && typeof e.step === 'string') r.step = e.step;
    else if (e.event === 'progress' && Number.isFinite(e.done)) r.done = Math.max(0, Math.min(1, e.done));
    else if (e.event === 'format') {
      r.format = { ext: String(e.ext || 'mp4').toLowerCase(), fast: e.fast !== false, hardware: Boolean(e.hardware) };
      r.known();
    } else if (e.event === 'missing' && Array.isArray(e.files)) r.missing = e.files.length;
    else if (e.event === 'wrote' && e.kind === 'film' && typeof e.file === 'string') r.wrote = e.file;
    else if (e.event === 'end') r.end = { code: String(e.code || 'FAILED'), reason: typeof e.reason === 'string' ? e.reason : null };
  };

  /** The render run has gone: with a whole video, that is put in place; otherwise the run failed and nothing is left. */
  const onClose = async (r, exit) => {
    if (r.over) return;
    const end = r.end || { code: 'FAILED', reason: null };
    if (end.code !== 'DONE' || exit !== 0) {
      const none = end.code === 'NO_ENCODER';
      finish(r, 'failed', { reason: none ? 'This computer has no encoder to write a video with.' : end.reason || 'The export stopped before the video was whole.' });
      return;
    }
    r.step = 'placing';
    try {
      r.placing = place(r);
      const result = await r.placing;
      r.placing = null;
      if (result) finish(r, 'done', { result });
    } catch (err) {
      r.placing = null;
      finish(r, 'failed', { reason: `The video was made but could not be put in ${path.dirname(r.to)}: ${err.message}` });
    }
  };

  /** What a run has come to, with no file's contents: for an answer. */
  const view = (r) => ({
    state: r.state,
    to: r.result?.file || r.to,
    asked: r.to,
    seconds: r.seconds,
    clips: r.clips,
    titles: r.titles,
    step: r.step,
    done: r.state === 'done' ? 1 : r.done,
    format: r.format,
    reason: r.reason,
    bytes: r.result?.bytes ?? null,
    took: r.took ?? Math.round((Date.now() - r.started) / 100) / 10,
    missing: r.missing || 0,
  });

  return {
    /** What a list of clips and titles would make, read and checked; nothing is written. `known`, handed on to start, saves reading the clips again. */
    plan: (asked) => {
      const known = new Map();
      const { seconds, clips, titles, sound } = planVideo(asked, { read, known });
      return { seconds, clips, titles, sound, known };
    },

    /**
     * Start the one export. `to` is a whole path the caller has checked,
     * where no file is. Answers once the run has said how it will write the
     * video (or has ended, or after a short wait): the state so far.
     */
    async start({ items, to, shape = 'landscape', quality = 'high', fit = 'fill', dataDir: dir = null, known = new Map() } = {}) {
      inProfile(dir);
      const how = launch ? launch() : null;
      if (!how?.exe) throw refuse('This copy of Rutba Office cannot export a video for the AI tools.');
      if (run && !run.over) throw refuse(`Another video is being exported (${path.basename(run.to)}, ${Math.round(run.done * 100)}% done). One is made at a time: wait for it, or stop it with video_export_cancel.`, { busy: true });
      const other = heldElsewhere();
      if (other) throw refuse(`Another video is being exported${other.name ? ` (${other.name})` : ''}, started from another connection. One is made at a time.`, { busy: true });
      if (typeof to !== 'string' || !path.isAbsolute(to)) throw refuse('The video has no place to go.');
      const made = planVideo({ items, shape, quality, fit }, { read, known });
      sweep();

      // Room for it, before anything starts: where it is written, and where it is to go.
      const size = videoBytes(made);
      // The folder it is to go in, or the nearest one above it that is there: a new folder is made only for a whole video.
      let there = path.dirname(to);
      while (!fs.existsSync(there) && path.dirname(there) !== there) there = path.dirname(there);
      const needHere = size * 2 + MARGIN;
      const needThere = size + MARGIN;
      const together = same(tempRoot, there);
      const freeHere = free(tempRoot);
      const freeThere = together ? freeHere : free(there);
      const short = (need, has, where) => refuse(`There is not enough room to make this video: about ${megabytes(need)} is needed free on the disk of ${where}, and ${megabytes(has)} is free. Nothing was made.`, { full: true });
      if (freeHere !== null && freeHere < needHere) throw short(needHere, freeHere, together ? there : tempRoot);
      if (!together && freeThere !== null && freeThere < needThere) throw short(needThere, freeThere, there);

      const folder = fs.mkdtempSync(path.join(tempRoot, FOLDER_PREFIX));
      const r = {
        to, folder, film: path.join(folder, 'out', 'film.mp4'), child: null, state: 'running', step: 'starting', done: 0,
        seconds: made.seconds, clips: made.clips, titles: made.titles, started: Date.now(), format: null, reason: null, result: null,
        wrote: null, end: null, over: false, missing: 0,
        // The render run has ended; the video is being put in place; a name taken for it; what stops a copy part way.
        exited: false, placing: null, held: null, halt: new AbortController(),
      };
      r.ended = new Promise((resolve) => { r.settle = resolve; });
      r.formatKnown = new Promise((resolve) => { r.known = resolve; });
      r.gone = new Promise((resolve) => { r.left = resolve; });
      try {
        takeLock(r);
        fs.writeFileSync(path.join(folder, 'owner'), String(process.pid));
        fs.mkdirSync(path.join(folder, 'profile'));
        fs.mkdirSync(path.join(folder, 'out'));
        const project = path.join(folder, 'video.rvid');
        fs.writeFileSync(project, writeRvid(made.doc, { projectPath: project }));
        const job = path.join(folder, 'job.json');
        fs.writeFileSync(job, JSON.stringify({ project, export: { to: r.film }, quality, owner: process.pid }));
        r.child = spawn(how.exe, [...(how.args || []), `--user-data-dir=${path.join(folder, 'profile')}`, `${RENDER_FLAG}${job}`], {
          env: renderEnv(env, how.packsDir || null), stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true,
        });
      } catch (err) {
        r.over = true;
        removeFolder(folder);
        if (!err?.busy) dropLock();
        throw err?.refused ? err : refuse(`The export could not be started: ${err.message}`);
      }
      run = r;
      if (!watching) {
        watching = true;
        // Office closing, or the AI app's program ending: the run goes with it, and its folder.
        onExit(() => {
          if (run && !run.over) finish(run, 'cancelled', { reason: 'Rutba Office closed.', wait: true });
          for (const folder of [...left]) clearRun(folder, 8, []);
        });
      }
      let rest = '';
      r.child.stdout?.on('data', (chunk) => {
        const lines = (rest + chunk.toString('utf8')).split('\n');
        rest = lines.pop();
        for (const line of lines) onLine(r, line);
      });
      r.child.on('exit', () => { r.exited = true; });
      r.child.on('error', (err) => {
        r.left();
        finish(r, 'failed', { reason: `The export could not be started: ${err.message}` });
      });
      r.child.on('close', (code) => {
        r.left();
        if (rest) onLine(r, rest);
        onClose(r, code);
      });
      let timer;
      await Promise.race([r.formatKnown, r.ended, new Promise((resolve) => { timer = setTimeout(resolve, formatWait); })]);
      clearTimeout(timer);
      return view(r);
    },

    /** How the export stands: the one running, the last one that ended, one another program runs, or none. */
    state({ dataDir: dir = null } = {}) {
      inProfile(dir);
      if (run && !run.over) return view(run);
      const other = heldElsewhere();
      if (other) return { state: 'elsewhere', name: other.name || null };
      return run ? view(run) : { state: 'none' };
    },

    /** Stop the export this program runs: the half-made video and the run go, and nothing is put in the folder. */
    async cancel({ dataDir: dir = null } = {}) {
      inProfile(dir);
      if (!run || run.over) {
        const other = heldElsewhere();
        return other ? { state: 'elsewhere', name: other.name || null } : { state: 'none', last: run ? view(run) : null };
      }
      const r = run;
      finish(r, 'cancelled', { reason: 'Cancelled.' });
      // The answer says that nothing is left, so it waits for the run to have gone, its folder with it, and a copy to have let go.
      let timer;
      const letGo = Promise.all([r.gone, r.placing?.catch(() => {})]);
      await Promise.race([letGo, new Promise((resolve) => { timer = setTimeout(resolve, goneWait); })]);
      clearTimeout(timer);
      clearRun(r.folder);
      return view(r);
    },

    /** Resolves when the export running now has ended (for the checks and for a close). */
    settled: () => (run ? run.ended : Promise.resolve()),
  };
}
