// The steps of an export, each with its deadline, and how an export ended,
// as a code a script can read (B85, S30).
//
// Before its first frame an export reads its sources, decodes and mixes the
// sound, encodes the sound and starts the picture encoder. In 2.28.0 all of
// that showed as "Starting the encoder", with no deadline: a step that never
// ended left the box there for as long as anyone waited, and said nothing.
// Now each step is named as it starts, and one that takes longer than its
// deadline ends the export with a stall that names it.

import { withDeadline, stalledError } from '@rutba/media/export';

/** How an export ended, for a script: the word on `data-export-error` and in the command line's last line. */
export const EXPORT_CODES = Object.freeze({
  DONE: 'DONE',
  STALLED: 'STALLED',
  NO_ENCODER: 'NO_ENCODER',
  NO_PICTURE: 'NO_PICTURE',
  CANCELLED: 'CANCELLED',
  BAD_INPUT: 'BAD_INPUT',
  FAILED: 'FAILED',
});

/** The command line's exit code for each ending (docs/VIDEO-COMMAND-LINE.md). */
export const EXIT_CODES = Object.freeze({
  DONE: 0,
  FAILED: 1,
  BAD_INPUT: 2,
  STALLED: 3,
  NO_ENCODER: 4,
  NO_PICTURE: 5,
  CANCELLED: 6,
});

/** The steps in the order an export takes them. */
export const EXPORT_STEPS = Object.freeze(['images', 'sources', 'sound', 'mix', 'encoder', 'sound-encode', 'file', 'frames', 'finish', 'keep']);

/**
 * How long a step may take, in milliseconds, before it is taken to have
 * stalled: a source of a few hundred megabytes is read in seconds, so three
 * minutes is a stall and not a slow disk. Frames have the encoder's own watch
 * (STALL_MS), so none here.
 */
export const STEP_MS = Object.freeze({
  images: 120000,
  sources: 180000,
  sound: 180000,
  mix: 300000,
  keep: 300000,
});

/**
 * Run `work()` as step `name`: said through `onStep(name, detail)` first,
 * and a StalledError naming it once its deadline passes. `detail` is
 * { at, of } for a step taken once for each source.
 */
export function runStep(name, work, { onStep = null, detail = null, ms = STEP_MS[name] } = {}) {
  onStep?.(name, detail);
  const what = stepWhat(name);
  return ms ? withDeadline(Promise.resolve().then(work), ms, what) : Promise.resolve().then(work);
}

/** The step's name in the stall's words: "the {what} sent nothing for n seconds". */
export function stepWhat(name) {
  return {
    images: 'picture reader',
    sources: 'source reader',
    sound: 'sound decoder',
    mix: 'sound mixer',
    keep: 'file mover',
  }[name] || name;
}

/** A stall in a named step, made here (a test's or a caller's). */
export const stepStalled = (name, ms) => stalledError(stepWhat(name), ms);

/** Whether a path names its whole place: a drive, a share, or the root. */
export const isWholePath = (p) => /^(?:[A-Za-z]:[\\/]|[\\/]{2}|\/)/.test(String(p || ''));

/**
 * Where an export goes (B97): a whole path as it is; a path given relative to
 * `base` (the project's folder in the window, the folder the command was run
 * in on the command line) put under it. Before, a relative path reached the
 * file mover, which refused it with "A file needs a place to go.". With no
 * base to put it under, an error a script can read (BAD_INPUT).
 */
export function exportTarget(target, base) {
  const t = String(target || '').trim();
  if (!t) throw Object.assign(new Error('No file was named for the export.'), { code: 'BAD_INPUT' });
  if (isWholePath(t)) return t;
  if (!base || !isWholePath(base)) throw Object.assign(new Error(`"${t}" is not a whole path, and there is no folder to put it in.`), { code: 'BAD_INPUT' });
  const sep = base.includes('\\') || /^[A-Za-z]:/.test(base) ? '\\' : '/';
  const parts = base.replace(/[\\/]+$/, '').split(/[\\/]/);
  for (const part of t.split(/[\\/]+/)) {
    if (part === '' || part === '.') continue;
    if (part === '..') { if (parts.length > 1) parts.pop(); } else parts.push(part);
  }
  return parts.join(sep);
}

/** The folder a file is in. */
export const folderOf = (p) => String(p || '').replace(/[\\/][^\\/]*$/, '');

/**
 * How an export ended, from what it threw: { code, step, reason, exit }.
 * `step` is the last step said before it ended.
 */
export function exportEnding(err, step = null) {
  if (!err) return { code: EXPORT_CODES.DONE, step, reason: null, exit: EXIT_CODES.DONE };
  const reason = String(err?.message || err);
  let code = EXPORT_CODES.FAILED;
  if (err?.name === 'AbortError') code = EXPORT_CODES.CANCELLED;
  else if (err?.stalled) code = EXPORT_CODES.STALLED;
  else if (err?.code === 'NO_ENCODER') code = EXPORT_CODES.NO_ENCODER;
  else if (err?.code === 'NO_PICTURE' || err?.code === 'no-picture') code = EXPORT_CODES.NO_PICTURE;
  else if (err?.code === 'BAD_INPUT') code = EXPORT_CODES.BAD_INPUT;
  return { code, step, reason, exit: EXIT_CODES[code] };
}
