// Office started to render, not to be used (S15, S33): `--render=<job.json>`.
//
// The film tools made every still and every export by opening Video's window
// and driving its controls, one at a time behind a lock they share. A render
// run takes a job file instead (docs/VIDEO-COMMAND-LINE.md): it opens Video's
// window hidden, never shown and never on the taskbar, which reads the
// project, makes what the job asks and says how it goes, one JSON line at a
// time, on this process's standard output. The run ends with the job's exit
// code. Each run is given a profile folder of its own (--user-data-dir) by
// tools/video-render.mjs, so two can run side by side: the profile's lock is
// the only lock Office takes.
//
// The window speaks to this process through its console, a line starting
// "rutba-render " (RENDER_MARK): no new bridge between the two.

import fs from 'node:fs';
import path from 'node:path';

export const RENDER_FLAG = '--render=';
export const RENDER_MARK = 'rutba-render ';

/** The job file this run was started with, or null for an ordinary start. */
export function renderJobFrom(argv = process.argv) {
  const arg = (argv || []).find((a) => typeof a === 'string' && a.startsWith(RENDER_FLAG));
  return arg ? arg.slice(RENDER_FLAG.length).replace(/^"|"$/g, '') : null;
}

/**
 * Why this render run may not start, or null. It needs a profile folder of
 * its own, named with `--user-data-dir=<folder>` as tools/video-render.mjs
 * names a new one for each run: without it the run would be the person's own
 * profile, writing its settings there (Video on, updates and announcements
 * off, the pronunciation list) and taking the lock of the Office they have
 * open. `personal` is that profile's base folder, which is refused too.
 */
export function renderProfileProblem({ argv = process.argv, personal = null } = {}) {
  const named = (argv || []).filter((a) => typeof a === 'string' && /^--user-data-dir=/i.test(a)).pop();
  const folder = named ? named.slice(named.indexOf('=') + 1).replace(/^"|"$/g, '').trim() : '';
  const own = 'A render run needs a profile folder of its own, named with --user-data-dir=<folder>, so it never writes to the profile of the Office in use: tools/video-render.mjs gives each run one.';
  if (!folder) return own;
  const same = (a, b) => (process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b);
  if (personal && same(path.resolve(folder), path.resolve(personal))) return own;
  return null;
}

/** A render run refused before it starts: the end line said, and the process ended with exit code 2 (BAD_INPUT). */
export function refuseRender(reason, { write = writeOut, exit }) {
  write(`${JSON.stringify({ event: 'end', code: 'BAD_INPUT', exit: 2, reason })}\n`);
  exit(2);
}

/**
 * A render run's boxes, none of which reaches the screen: what a box would
 * have said goes to the error stream as a "box" line, and a dialog to pick a
 * file is cancelled. A question is answered with its own cancelId, the
 * answer that does nothing. A question with no cancelId has no safe answer
 * (its first button may be the one that goes ahead), so it is not answered:
 * the run ends, failed, and says which box it was.
 *
 * @param {object} dialog Electron's dialog module, whose methods are replaced
 */
export function quietDialogs(dialog, { write = writeOut, exit, err = (s) => fs.writeSync(2, s) }) {
  const told = (title, content) => { try { err(`${JSON.stringify({ event: 'box', title: String(title || ''), content: String(content || '') })}\n`); } catch { /* nowhere to say it */ } };
  const optionsOf = (args) => args.find((a) => a && typeof a === 'object' && 'message' in a) || {};
  let ended = false;
  const unanswered = (o) => {
    if (ended) return;
    ended = true;
    write(`${JSON.stringify({ event: 'end', code: 'FAILED', exit: 1, reason: `A box asked a question with no answer that does nothing, so the run stopped: ${String(o.message || o.title || '')}` })}\n`);
    exit(1);
  };
  dialog.showErrorBox = told;
  dialog.showMessageBox = async (...args) => {
    const o = optionsOf(args);
    told(o.title, o.message);
    if (Number.isInteger(o.cancelId)) return { response: o.cancelId, checkboxChecked: false };
    unanswered(o);
    // Never answered: what asked waits while the run ends.
    return new Promise(() => {});
  };
  dialog.showMessageBoxSync = (...args) => {
    const o = optionsOf(args);
    told(o.title, o.message);
    if (Number.isInteger(o.cancelId)) return o.cancelId;
    unanswered(o);
    throw new Error(`A render run does not answer this box: ${String(o.message || o.title || '')}`);
  };
  dialog.showOpenDialog = async () => ({ canceled: true, filePaths: [] });
  dialog.showOpenDialogSync = () => undefined;
  dialog.showSaveDialog = async () => ({ canceled: true, filePath: '' });
  dialog.showSaveDialogSync = () => undefined;
  return dialog;
}

/** A job's fault, said once and ended with exit code 2 (BAD_INPUT). */
function bad(reason) {
  return Object.assign(new Error(reason), { code: 'BAD_INPUT' });
}

/**
 * The job, read and checked: { project, export?, frames?, cover?, speak? },
 * every path whole (the launcher made them so from the folder it was run
 * in). Throws a BAD_INPUT error saying what is wrong.
 */
export function readRenderJob(file, { read = (p) => fs.readFileSync(p, 'utf8'), exists = fs.existsSync } = {}) {
  let job;
  try {
    job = JSON.parse(read(file));
  } catch (err) {
    throw bad(`The job file could not be read: ${err.message}`);
  }
  if (!job || typeof job !== 'object') throw bad('The job file holds no job.');
  const whole = (p) => typeof p === 'string' && path.isAbsolute(p);
  const wantsProject = job.export || job.frames || job.cover;
  if (wantsProject) {
    if (!whole(job.project)) throw bad('The job names no project, or not by a whole path.');
    if (!exists(job.project)) throw bad(`There is no project at ${job.project}.`);
  }
  if (job.export && !whole(job.export.to)) throw bad('The export names no film to write, or not by a whole path.');
  if (job.cuts !== undefined) {
    if (!job.export) throw bad('The cuts are written beside a film: the job names none.');
    const c = job.cuts;
    if (!c || !['project', 'usual'].includes(c.from) || (c.names !== undefined && !(Array.isArray(c.names) && c.names.length && c.names.every((n) => typeof n === 'string' && n.trim())))) throw bad('The cuts asked for are not project, usual, or a list of names.');
  }
  if (job.frames) {
    if (!Array.isArray(job.frames.times) || !job.frames.times.length || job.frames.times.some((t) => !Number.isFinite(Number(t)) || Number(t) < 0)) throw bad('The frames are asked for at no times, or at a time that is not a number of seconds.');
    if (!whole(job.frames.dir)) throw bad('The frames name no folder, or not by a whole path.');
  }
  if (job.cover && !(Number.isFinite(Number(job.cover.at)) && Number(job.cover.at) >= 0)) throw bad('The cover is asked for at no time.');
  if (job.speak) {
    if (!Array.isArray(job.speak.lines) || !job.speak.lines.length) throw bad('There are no lines to speak.');
    if (job.speak.lines.some((l) => !l || typeof l.text !== 'string' || !l.text.trim() || typeof l.name !== 'string' || !l.name || /[\\/:*?"<>|]/.test(l.name))) throw bad('Each line to speak needs its words and a name that can be a file\'s.');
    if (!whole(job.speak.dir)) throw bad('The spoken lines name no folder, or not by a whole path.');
  }
  if (!job.export && !job.frames && !job.cover && !job.speak) throw bad('The job asks for nothing: an export, frames, a cover or spoken lines.');
  if (job.pronunciations !== undefined && !Array.isArray(job.pronunciations)) throw bad('The pronunciation list is not a list.');
  if (job.owner !== undefined && !(Number.isInteger(job.owner) && job.owner > 0)) throw bad('The owner is not the number of a process.');
  const fraction = (v) => Number.isFinite(Number(v)) && Number(v) >= 0 && Number(v) <= 1;
  if (job.focus !== undefined && !(job.focus && fraction(job.focus.x) && fraction(job.focus.y))) throw bad('The focus is not a point across and down, each 0 to 1.');
  return job;
}

/** The line the window wrote, if it is one of ours: the object, or null. */
export function renderLine(message) {
  if (typeof message !== 'string' || !message.startsWith(RENDER_MARK)) return null;
  try {
    return JSON.parse(message.slice(RENDER_MARK.length));
  } catch {
    return null;
  }
}

function processAlive(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err?.code === 'EPERM';
  }
}

// Written synchronously: on Windows a pipe is asynchronous, and an exit right after a write can lose the line.
function writeOut(s) {
  try {
    fs.writeSync(1, s);
  } catch {
    process.stdout.write(s);
  }
}

/**
 * Run the job: Video's window opened hidden with it, every line it says
 * written out, and the process ended with the code its last line gives.
 * `windows` is the shell's; `exit(code)` ends the run.
 */
export function startRender({ windows, jobFile, write = writeOut, exit, onJob = null, alive = processAlive, every = 2000 }) {
  const say = (o) => write(`${JSON.stringify(o)}\n`);
  let ended = false;
  const end = (code) => {
    if (ended) return;
    ended = true;
    // A moment for the last line to leave before the process goes.
    setTimeout(() => exit(code), 50);
  };
  let job;
  try {
    job = readRenderJob(jobFile);
  } catch (err) {
    say({ event: 'end', code: err.code || 'FAILED', exit: 2, reason: err.message });
    end(2);
    return;
  }
  say({ event: 'start', pid: process.pid, job: jobFile });
  // A run started for another program (job.owner, its process) ends when that program has gone, so none is left running.
  if (job.owner) {
    const watch = setInterval(() => {
      if (ended) return clearInterval(watch);
      if (alive(job.owner)) return undefined;
      clearInterval(watch);
      say({ event: 'end', code: 'CANCELLED', exit: 6, reason: 'The program that started this run has gone.' });
      return end(6);
    }, every);
    watch.unref?.();
  }
  // What the run's profile is to hold before the window asks for it: the pronunciation list (S32).
  onJob?.(job);
  const win = windows.open({ app: 'video', query: { render: JSON.stringify(job) } });
  const contents = win?.webContents;
  if (!contents) {
    say({ event: 'end', code: 'FAILED', exit: 1, reason: 'The Video window could not be opened.' });
    end(1);
    return;
  }
  contents.on('console-message', (e, _level, text) => {
    // Electron hands the words either on the event or as the third argument, by version.
    const line = renderLine(typeof e?.message === 'string' ? e.message : text);
    if (!line) return;
    say(line);
    if (line.event === 'end') end(Number.isInteger(line.exit) ? line.exit : 1);
  });
  contents.on('render-process-gone', (_e, details) => {
    say({ event: 'end', code: 'FAILED', exit: 1, reason: `The Video window stopped: ${details?.reason || 'unknown'}.` });
    end(1);
  });
  contents.on('did-fail-load', (_e, codeNo, description) => {
    say({ event: 'end', code: 'FAILED', exit: 1, reason: `The Video window did not load: ${description || codeNo}.` });
    end(1);
  });
}
