// The words of tools/video-render.mjs made into a job (S15, S33, B97), kept
// apart from the launcher so they can be checked on any system: every path
// made whole from the folder the command was run in, and what is wrong with
// the command said in plain words, with the exit code 2 (BAD_INPUT).

import fs from 'node:fs';
import path from 'node:path';
import { cleanPronunciations, pronunciationsFromText } from '@rutba/office-shell/speech-text';
import { parseFocus } from '@rutba/studio/reshape';
import { scriptLines, castVoice } from '@rutba/studio/spoken';

export const EXIT = Object.freeze({ DONE: 0, FAILED: 1, BAD_INPUT: 2, STALLED: 3, NO_ENCODER: 4, NO_PICTURE: 5, CANCELLED: 6 });

export const USAGE = `Render a Rutba Video project from the command line, with no window.

  node tools/video-render.mjs <project.rvid> [what to make] [options]

What to make (one or more):
  --export <film.mp4>        the film, as Export makes it; its figures go beside it
                             as <film>.figures.json, and its chapters as <film>.chapters.txt
  --frames <t1,t2,...>       stills at these times, in seconds, into --out-dir
  --cover <t>                a cover picture at this time, beside the film (<film>.cover.jpg)
  --cuts <which>             several cuts in one Export, with --export: each cut is written beside
                             the film named, as <film> (<cut>).mp4, with its chapters, figures and,
                             with --cover, its own cover. <which> is one of:
                               project   the cuts the project keeps (Export's Several cuts),
                                         or the usual ones when it keeps none
                               usual     the usual cuts: silent, with each voice, tall, and
                                         a short first minute, tall
                               <names>   some of those, by name, as "Silent,Tall"
                             Each cut has its own size, sound and length, so --preset, --from
                             and --to are not given with it. A cut that fails is said, the rest
                             go on, and the run ends as failed (1).
  --speak <lines.json>       each line spoken to a wav of its own, into --out-dir (no project needed);
                             or a script (.txt), a line a line, "Name: words" naming who says it

Options:
  --out-dir <folder>         where stills and spoken lines go (made if it is not there)
  --voice <id or name>       the voice for lines that name none (else the first voice added)
  --speaker <Name=voice>     the voice a script's speaker is read in; give one for each speaker
  --pronunciations <file>    the pronunciation list, as Voices and languages exports it (.txt)
  --format png|jpg           the stills' kind (png); --cover-to <file> names the cover
  --preset <id>              project, youtube, compact, small, social-wide, social-square, vertical, email;
                             vertical is the tall 9:16 version, laid out again from a wide project
  --focus <x[,y]>            where a picture filling the frame is cropped round in another shape,
                             across then down, 0 to 1 or a percent (0.8 or 80%); a clip's own wins
  --quality high|medium|low  for the project's own size (high)
  --from <s> --to <s>        only this stretch of the project
  --office <Rutba Office.exe>  a built copy to render with, not this source tree
  --quiet-limit <s>          end as stalled when Office says nothing this long (360)
  --verbose                  pass on Office's own messages, on the error stream

Every path may be relative to the folder the command is run in.
Exit codes: 0 done, 1 failed, 2 bad input, 3 stalled, 4 no encoder, 5 no picture, 6 cancelled.
`;

export function bad(reason) {
  return Object.assign(new Error(reason), { code: 'BAD_INPUT' });
}

const seconds = (v, what) => {
  const n = Number(v);
  if (v === undefined || v === '' || !Number.isFinite(n) || n < 0) throw bad(`${what} must be a number of seconds, not "${v ?? ''}".`);
  return n;
};

/**
 * The command's words as a job, every path made whole from `cwd` (B97).
 * Throws a BAD_INPUT error that says what is wrong.
 */
export function parseArgs(argv, cwd = process.cwd()) {
  const opts = { verbose: false, help: false };
  const loose = [];
  const takes = new Set(['--export', '--frames', '--cover', '--cover-to', '--speak', '--out-dir', '--format', '--preset', '--quality', '--from', '--to', '--office', '--quiet-limit', '--voice', '--pronunciations', '--focus', '--cuts']);
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    const eq = /^(--[a-z-]+)=(.*)$/.exec(a);
    const name = eq ? eq[1] : a;
    if (name === '--help' || name === '-h') opts.help = true;
    else if (name === '--verbose') opts.verbose = true;
    else if (name === '--speaker') {
      // One for each speaker, so it may come again.
      const value = eq ? eq[2] : argv[++i];
      if (value === undefined || (!eq && value.startsWith('--'))) throw bad('--speaker needs a value: Name=voice.');
      const at = value.indexOf('=');
      const who = at > 0 ? value.slice(0, at).trim() : '';
      const voice = at > 0 ? value.slice(at + 1).trim() : '';
      if (!who || !voice) throw bad(`--speaker is a name and a voice, as Amira=Zira: not "${value}".`);
      (opts.speakers ||= {})[who] = voice;
    }
    else if (takes.has(name)) {
      const value = eq ? eq[2] : argv[++i];
      if (value === undefined || (!eq && value.startsWith('--'))) throw bad(`${name} needs a value.`);
      opts[name.slice(2)] = value;
    } else if (a.startsWith('--')) throw bad(`${a} is not an option this command knows. Run it with --help to see them.`);
    else loose.push(a);
  }
  if (opts.help) return { help: true };
  if (loose.length > 1) throw bad(`One project at a time: ${loose.join(', ')}.`);
  const whole = (p) => path.resolve(cwd, p);
  const job = {};
  if (loose[0]) job.project = whole(loose[0]);
  if (opts.preset) job.preset = opts.preset;
  if (opts.focus !== undefined) {
    const focus = parseFocus(opts.focus);
    if (!focus) throw bad(`--focus is a point across and down, each 0 to 1 or a percent, as 0.8 or 80%,30%: not "${opts.focus}".`);
    job.focus = focus;
  }
  if (opts.quality) {
    if (!['high', 'medium', 'low'].includes(opts.quality)) throw bad('--quality is high, medium or low.');
    job.quality = opts.quality;
  }
  if (opts.from !== undefined || opts.to !== undefined) {
    job.range = { from: opts.from !== undefined ? seconds(opts.from, '--from') : 0 };
    if (opts.to !== undefined) job.range.to = seconds(opts.to, '--to');
    if (job.range.to !== undefined && job.range.to <= job.range.from) throw bad('--to must come after --from.');
  }
  if (opts.export) job.export = { to: whole(opts.export) };
  if (opts.cuts !== undefined) {
    if (!job.export) throw bad('--cuts are written beside the film: give --export too.');
    if (opts.preset || opts.from !== undefined || opts.to !== undefined) throw bad('Each cut has its own size and length: leave out --preset, --from and --to with --cuts.');
    if (opts['cover-to']) throw bad('With --cuts each cover goes beside its own cut: leave out --cover-to.');
    const which = opts.cuts.trim();
    if (!which) throw bad('--cuts is project, usual, or the names of some cuts, as "Silent,Tall".');
    if (/^(project|usual)$/i.test(which)) job.cuts = { from: which.toLowerCase() };
    else {
      const names = which.split(',').map((s) => s.trim()).filter(Boolean);
      if (!names.length) throw bad('--cuts is project, usual, or the names of some cuts, as "Silent,Tall".');
      job.cuts = { from: 'project', names };
    }
  }
  const outDir = opts['out-dir'] ? whole(opts['out-dir']) : null;
  if (opts.frames) {
    const times = opts.frames.split(',').map((s) => s.trim()).filter(Boolean).map((s) => seconds(s, 'Each of --frames'));
    if (!times.length) throw bad('--frames needs at least one time.');
    if (!outDir) throw bad('--frames needs --out-dir, the folder the stills go in.');
    const kind = (opts.format || 'png').toLowerCase().replace('jpeg', 'jpg');
    if (!['png', 'jpg'].includes(kind)) throw bad('--format is png or jpg.');
    job.frames = { times, dir: outDir, kind };
  }
  if (opts.cover !== undefined) {
    job.cover = { at: seconds(opts.cover, '--cover') };
    if (opts['cover-to']) job.cover.to = whole(opts['cover-to']);
    else if (!job.export) throw bad('--cover goes beside the film: give --export, or name the picture with --cover-to.');
  }
  if (opts.speak) {
    if (!outDir) throw bad('--speak needs --out-dir, the folder the wav files go in.');
    job.speak = { file: whole(opts.speak), dir: outDir };
    if (opts.voice) job.speak.voice = opts.voice;
    if (opts.speakers) job.speak.speakers = opts.speakers;
    if (opts.pronunciations) job.speak.pronunciationsFile = whole(opts.pronunciations);
  } else if (opts.voice || opts.pronunciations || opts.speakers) {
    throw bad('--voice, --speaker and --pronunciations are for --speak.');
  }
  if (!job.export && !job.frames && !job.cover && !job.speak) throw bad('Nothing to make: give --export, --frames, --cover or --speak. Run with --help to see how.');
  if ((job.export || job.frames || job.cover) && !job.project) throw bad('Name the project (.rvid) to render.');
  if (job.focus && !job.project) throw bad('--focus is for a project: give --export, --frames or --cover.');
  const run = {
    office: opts.office ? whole(opts.office) : null,
    quietMs: opts['quiet-limit'] !== undefined ? Math.max(30, seconds(opts['quiet-limit'], '--quiet-limit')) * 1000 : 360000,
    verbose: opts.verbose,
  };
  return { job, run };
}

/**
 * The lines to speak, read and checked (S33): a JSON list of
 * { text, voice?, name?, speaker? }, or { lines: [...], voice?, speakers? }
 * with a voice for all and one for each speaker; or a script (S34), plain
 * text a line a line, where "Name: words" names who says the line and the
 * lines after it. A line with a speaker is read in that speaker's voice:
 * the one `speakers` (the command's --speaker) gives, then the file's,
 * then the line's own, then the voice for all.
 */
export function readSpeakList(file, read = (p) => fs.readFileSync(p, 'utf8'), { voice: given = null, speakers: cast = null } = {}) {
  let list;
  let text;
  try {
    text = read(file).replace(/^\uFEFF/, '');
  } catch (err) {
    throw bad(`The lines to speak could not be read from ${file}: ${err.message}`);
  }
  const looksJson = /\.json$/i.test(file) || /^\s*[[{]/.test(text);
  if (looksJson) {
    try {
      list = JSON.parse(text);
    } catch (err) {
      throw bad(`The lines to speak could not be read from ${file}: ${err.message}`);
    }
  } else {
    list = { lines: scriptLines(text) };
    if (!list.lines.length) throw bad(`${file} holds no lines to speak.`);
  }
  const voice = (Array.isArray(list) ? null : list?.voice) || given || null;
  const fileCast = !Array.isArray(list) && list?.speakers && typeof list.speakers === 'object' ? list.speakers : null;
  const speakerVoice = (who) => castVoice(cast, who) || castVoice(fileCast, who);
  const lines = Array.isArray(list) ? list : list?.lines;
  if (!Array.isArray(lines) || !lines.length) throw bad(`${file} holds no lines: a list of { "text": "...", "voice": "..." }.`);
  const names = new Set();
  return lines.map((l, i) => {
    const line = typeof l === 'string' ? { text: l } : l;
    if (!line || typeof line.text !== 'string' || !line.text.trim()) throw bad(`Line ${i + 1} has no text.`);
    const name = String(line.name || `line-${String(i + 1).padStart(3, '0')}`).replace(/\.wav$/i, '');
    if (/[\\/:*?"<>|]/.test(name)) throw bad(`Line ${i + 1}'s name "${name}" cannot be a file's name.`);
    if (names.has(name.toLowerCase())) throw bad(`Two lines are named "${name}".`);
    names.add(name.toLowerCase());
    const speed = line.speed === undefined ? null : Number(line.speed);
    // The speeds Video's Spoken lines offer go from 0.75 to 2.
    if (speed !== null && !(speed >= 0.75 && speed <= 2)) throw bad(`Line ${i + 1}'s speed is ${line.speed}: it goes from 0.75 to 2.`);
    const speaker = typeof line.speaker === 'string' && line.speaker.trim() ? line.speaker.trim() : null;
    const own = speaker ? speakerVoice(speaker) : null;
    return { text: line.text, voice: own || line.voice || voice || null, name, ...(speaker ? { speaker } : {}), ...(speed !== null ? { speed } : {}) };
  });
}

/**
 * The pronunciation list (S32) from a file: the plain text Voices and
 * languages exports, or a JSON list of { word, say, matchCase }.
 */
export function readPronunciations(file, read = (p) => fs.readFileSync(p, 'utf8')) {
  let text;
  try {
    text = read(file);
  } catch (err) {
    throw bad(`The pronunciation list could not be read from ${file}: ${err.message}`);
  }
  const s = String(text).replace(/^\uFEFF/, '');
  let list;
  if (/^\s*\[/.test(s)) {
    try {
      list = JSON.parse(s);
    } catch (err) {
      throw bad(`The pronunciation list in ${file} is not a list: ${err.message}`);
    }
  } else {
    list = pronunciationsFromText(s);
  }
  return cleanPronunciations(list);
}

/** Folders the job writes into, made before Office starts. */
export function foldersFor(job) {
  const dirs = new Set();
  if (job.export) dirs.add(path.dirname(job.export.to));
  if (job.frames) dirs.add(job.frames.dir);
  if (job.cover?.to) dirs.add(path.dirname(job.cover.to));
  if (job.speak) dirs.add(job.speak.dir);
  return [...dirs];
}

/** One whole line of what Office printed: the event, if it is one of the run's. */
export function eventOf(line) {
  const s = line.trim();
  if (!s.startsWith('{')) return null;
  try {
    const o = JSON.parse(s);
    return o && typeof o.event === 'string' ? o : null;
  } catch {
    return null;
  }
}
