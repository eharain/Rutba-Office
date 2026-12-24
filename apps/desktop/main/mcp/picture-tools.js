// The picture tools: find pictures in the folders the person gave the AI
// tools, copy a set smaller into a new folder, lay a set out as a sheet of
// small copies in a PDF (those three are Pictures'), and make a changed copy
// of one picture: resized, cropped, turned, or in another format (Image's).
//
// The pixels are never worked here. Each tool asks its app's service, which
// the core hands over when that app is installed (make-tools.js): this file
// imports no app's code, and says plainly when the app is not there. What is
// done here is what is AI Tools' own to decide: which folders may be read,
// where a new file may be made, that nothing is written over, that nothing in
// a Locker folder is found, counted or read (locker-marks.js), and how much
// is taken on in one go, so that a long set ends with a clear answer and the
// rest is asked for again.

import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { withinFolders } from './access.js';
import { lockerWatch, isLockerName } from './locker-marks.js';

const text = (t) => ({ content: [{ type: 'text', text: String(t) }] });
const refusal = (t) => ({ content: [{ type: 'text', text: String(t) }], isError: true });

/** The endings a file is taken for a picture by, when pictures are looked for. */
export const PICTURE_ENDINGS = new Set(['.jpg', '.jpeg', '.jpe', '.jfif', '.png', '.bmp', '.tif', '.tiff', '.gif', '.webp', '.heic', '.heif', '.avif']);

/**
 * How much one call takes on. `walk`: the files with a picture's ending
 * looked at, and how deep below the folder; `shown`: the pictures listed;
 * `set`: the pictures copied or laid out in one call; `words`: the pictures
 * whose words are read. The times, in milliseconds: how long folders are
 * walked, facts read and words read; how long new copies are started
 * (`startMs`: those begun are finished), and the longest one picture may take.
 */
export const PICTURE_LIMITS = Object.freeze({
  walk: 5000, depth: 8, shown: 50, shownMost: 200, set: 500, words: 40,
  walkMs: 15000, describeMs: 25000, wordsMs: 40000, startMs: 30000, jobMs: 90000, atOnce: 4,
});

export const DETAILS = ['none', 'camera', 'all'];
const NO_PICTURES = 'Pictures is not installed on this computer. Add it in Rutba Office with Add or remove apps.';
const NO_IMAGE = 'Image is not installed on this computer. Add it in Rutba Office with Add or remove apps.';
const NO_WORDS = 'Finding pictures by the words in them needs Text recognition, which is not installed on this computer. Add it in Rutba Office with Add or remove apps. Nothing was looked for.';

const FORMAT_NAMES = { jpeg: 'JPEG', png: 'PNG', tiff: 'TIFF', bmp: 'BMP', gif: 'GIF', webp: 'WebP', heic: 'HEIC', heif: 'HEIF', avif: 'AVIF', psd: 'Photoshop', ico: 'icon' };
const formatName = (f) => FORMAT_NAMES[f] || String(f || 'picture').toUpperCase();
const sizeOf = (bytes) => (bytes >= 1048576 ? `${(bytes / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`);
const count = (n, one, many) => `${n} ${n === 1 ? one : many}`;
const some = (names, most = 8) => (names.length > most ? `${names.slice(0, most).join(', ')} and ${names.length - most} more` : names.join(', '));

/** Said when a copy's details name a person: that goes with the camera's details, and the person should know. */
const PERSON_KEPT = 'Those details hold a person\'s name (who took the photo, who owns the camera, or its copyright line), and the name is in the copy.';

/** What became of the camera's details, in words: from what the original held and what the copy holds. */
export function detailsLine(had, kept, format, asked) {
  if (!had?.camera && !had?.place) return 'The original held no camera details.';
  if (asked === 'none') return `The camera's details were left out of the copy${had.place ? ', and so was the place the photo was taken' : ''}.`;
  if (!kept?.camera) return `A ${formatName(format)} picture holds no camera details, so none are in the copy.`;
  const small = ` The small picture inside the details is not carried.${kept.person ? ` ${PERSON_KEPT}` : ''}`;
  if (kept.place) return `The camera's details are in the copy, with the place the photo was taken.${small}`;
  return `The camera's details are in the copy${had.place ? '; the place the photo was taken was left out' : ''}.${small}`;
}

function detailsOf(given) {
  const details = given === undefined || given === null ? 'none' : String(given);
  if (!DETAILS.includes(details)) throw new Error('details is none (the camera\'s details are left out of the copy), camera (they are kept, without the place) or all (they are kept, with the place).');
  return details;
}

/** A whole number within bounds, or a refusal that names it. */
function whole(value, name, least, most) {
  const n = Number(value);
  if (!Number.isInteger(n) || n < least || n > most) throw new Error(`${name} is a whole number from ${least} to ${most}.`);
  return n;
}

function qualityOf(given) {
  return given === undefined || given === null ? 85 : whole(given, 'quality', 1, 100);
}

/** A day, or a day and a time, as the pictures' own dates are written: for comparing as words. */
function dayOf(given, name, end) {
  if (given === undefined || given === null || given === '') return null;
  const m = /^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2})(?::(\d{2}))?)?$/.exec(String(given).trim());
  if (!m) throw new Error(`${name} is a day written as 2026-10-27, or a day and a time as 2026-10-27T09:15.`);
  if (m[2]) return `${m[1]}T${m[2]}:${m[3] || (end ? '59' : '00')}`;
  return `${m[1]}T${end ? '23:59:59' : '00:00:00'}`;
}

/**
 * Whether the pattern fits the whole name: * is any run of characters, ? is
 * one. Only the last * passed is ever gone back to, so a pattern of many
 * takes no longer than the two lengths multiplied.
 */
function fits(pattern, name) {
  let p = 0;
  let n = 0;
  let star = -1;
  let from = 0;
  while (n < name.length) {
    if (pattern[p] === '*') {
      star = p++;
      from = n;
    } else if (p < pattern.length && (pattern[p] === '?' || pattern[p] === name[n])) {
      p++;
      n++;
    } else if (star >= 0) {
      p = star + 1;
      n = ++from;
    } else return false;
  }
  while (pattern[p] === '*') p++;
  return p === pattern.length;
}

/** Whether a file's name fits: every word given is in it, or the pattern with * and ? fits the whole name. */
function nameTest(given) {
  const raw = String(given ?? '').trim().toLowerCase();
  if (!raw) return () => true;
  if (/[*?]/.test(raw)) return (name) => fits(raw, name.toLowerCase());
  const words = raw.split(/\s+/);
  return (name) => words.every((w) => name.toLowerCase().includes(w));
}

/** Where the file really is, its links followed. */
function realOf(file) {
  try {
    return fs.realpathSync.native(file);
  } catch {
    return file;
  }
}

/** A picture named to be read: inside the folders, and not in a Locker folder (said before it is looked for). */
function sourceOf(folders, watch, given) {
  const file = withinFolders(folders, given);
  if (watch.holds(file) || watch.holds(realOf(file))) throw new Error(`${path.basename(file)} is in a Locker folder, and the picture tools read nothing there.`);
  return file;
}

function folderOf(folders, watch, given) {
  const dir = withinFolders(folders, given);
  if (watch.within(dir) || watch.within(realOf(dir))) throw new Error(`${path.basename(dir)} is a Locker folder, and the picture tools read nothing there.`);
  return dir;
}

/** The pictures directly in a folder, by name. */
async function picturesIn(dir) {
  let entries;
  try {
    entries = await fsp.readdir(dir, { withFileTypes: true });
  } catch {
    throw new Error(`${path.basename(dir)} is not a folder that can be read.`);
  }
  return entries.filter((e) => e.isFile() && !isLockerName(e.name) && PICTURE_ENDINGS.has(path.extname(e.name).toLowerCase())).map((e) => path.join(dir, e.name)).sort((a, b) => a.localeCompare(b));
}

/**
 * The files with a picture's ending below the folders, breadth first. A
 * Locker folder is never entered, and nothing in one is counted; nor is a
 * folder reached through a link, or one whose name begins with a dot.
 */
async function walk(roots, watch, fits, limits, until) {
  const files = [];
  const seen = new Set();
  const queue = roots.map((r) => [r, 0]);
  let cut = null;
  while (queue.length && !cut) {
    const [dir, depth] = queue.shift();
    const key = process.platform === 'win32' ? dir.toLowerCase() : dir;
    if (seen.has(key)) continue;
    seen.add(key);
    if (watch.within(dir)) continue;
    let entries = [];
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const e of entries) {
      if (isLockerName(e.name)) continue;
      const full = path.join(dir, e.name);
      if (e.isDirectory()) {
        if (depth < limits.depth && !/^[.$]/.test(e.name)) queue.push([full, depth + 1]);
      } else if (e.isFile() && PICTURE_ENDINGS.has(path.extname(e.name).toLowerCase()) && fits(e.name)) {
        if (files.length >= limits.walk) {
          cut = 'most';
          break;
        }
        files.push(full);
      }
    }
    if (!cut && Date.now() > until) cut = 'time';
  }
  return { files, cut };
}

/** Work through `items`, a few at a time, starting none after `until`: answers those not started. */
async function inTurn(items, atOnce, until, work) {
  let next = 0;
  const run = async () => {
    while (next < items.length && Date.now() <= until) {
      const i = next++;
      await work(items[i], i);
    }
  };
  await Promise.all(Array.from({ length: Math.min(atOnce, items.length) }, run));
  return items.slice(next);
}

/** Make a folder for new files, answering how to take away what was made if nothing comes to be in it. */
function folderFor(dir) {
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

const stopAfter = (ms) => AbortSignal.timeout(ms);
const whyOf = (err) => String(err?.message || 'The picture could not be read.');

/** The name a copy is saved under: the original's, with the ending of the format it is saved in. */
function copyName(file, format) {
  const ext = path.extname(file).toLowerCase();
  const base = path.basename(file, path.extname(file));
  if (format === 'jpeg') return `${base}.jpg`;
  if (format === 'png') return `${base}.png`;
  if (['.jpg', '.jpeg', '.png', '.bmp', '.tif', '.tiff'].includes(ext)) return `${base}${ext}`;
  return `${base}.jpg`;
}

/**
 * The handlers. `pictures()` and `image()` answer each app's service, or
 * null when the app is not installed; `ocr` reads the words in a picture
 * (`available()`, `recognize({ image, languages })`).
 */
export function pictureHandlers({ pictures = async () => null, image = async () => null, ocr = null, limits: given = null } = {}) {
  const limits = { ...PICTURE_LIMITS, ...(given || {}) };

  /** The set a call names: a list of pictures, or every picture directly in a folder. */
  async function setOf({ pictures: list, folder }, folders, watch, most, what) {
    if ((list === undefined || list === null) === (folder === undefined || folder === null)) throw new Error('Name the pictures, or the folder they are in: one of the two.');
    let files;
    if (folder !== undefined && folder !== null) files = await picturesIn(folderOf(folders, watch, folder));
    else {
      if (!Array.isArray(list) || !list.length) throw new Error('Name at least one picture.');
      if (list.length > most) throw new Error(`${list.length} pictures were named, and ${what} ${most} at most in one call. Nothing was made. Ask again with part of the set: by date, by name or by folder.`);
      files = list.map((p) => sourceOf(folders, watch, p));
    }
    if (!files.length) throw new Error('There are no pictures in that folder.');
    if (files.length > most) throw new Error(`That folder holds ${files.length} pictures, and ${what} ${most} at most in one call. Nothing was made. Ask again with part of the set, named one by one.`);
    return files;
  }

  /** One changed copy, asked of Image: the same for the four tools that make one. */
  async function changed(args, folders, made, change) {
    const service = await image();
    if (!service) return refusal(NO_IMAGE);
    const watch = lockerWatch();
    const from = sourceOf(folders, watch, args.path);
    const details = detailsOf(args.details);
    const quality = qualityOf(args.quality);
    const to = made(args.to, service.endings);
    if (watch.within(path.dirname(to))) throw new Error('The picture tools make nothing in a Locker folder.');
    const undo = folderFor(path.dirname(to));
    let out;
    try {
      out = await service.change({ from, to, ...change, quality, details }, { signal: stopAfter(limits.jobMs) });
    } catch (err) {
      undo();
      throw new Error(`${whyOf(err)} Nothing was made.`);
    }
    return text([
      `Made ${to}: ${formatName(out.format)}, ${out.width} by ${out.height} pixels, ${sizeOf(out.bytes)}.`,
      `From ${path.basename(from)}: ${formatName(out.from.format)}, ${out.from.width} by ${out.from.height} pixels as it stands upright. The original is as it was.`,
      detailsLine(out.had, out.kept, out.format, details),
    ].join('\n'));
  }

  return {
    find_pictures: async ({ folder, name, from_day: from, to_day: to, words, languages, limit }, folders) => {
      const service = await pictures();
      if (!service) return refusal(NO_PICTURES);
      const watch = lockerWatch();
      const roots = folder ? [folderOf(folders, watch, folder)] : folders;
      const first = dayOf(from, 'from_day', false);
      const last = dayOf(to, 'to_day', true);
      if (first && last && first > last) throw new Error('from_day is later than to_day.');
      const show = limit === undefined || limit === null ? limits.shown : whole(limit, 'limit', 1, limits.shownMost);
      const terms = String(words ?? '').toLowerCase().split(/\s+/).filter(Boolean);
      if (terms.length && !(ocr && (await ocr.available?.()))) return refusal(NO_WORDS);

      const found = await walk(roots, watch, nameTest(name), limits, Date.now() + limits.walkMs);
      const facts = await service.describe(found.files, { signal: stopAfter(limits.describeMs) });
      let list = [];
      let unread = 0;
      for (let i = 0; i < found.files.length; i++) {
        const f = facts[i];
        if (!f || f.error) continue;
        if (f.unread) unread++;
        else if ((!first || f.taken >= first) && (!last || f.taken <= last)) list.push({ file: found.files[i], ...f });
      }
      list.sort((a, b) => (a.taken < b.taken ? 1 : a.taken > b.taken ? -1 : a.file.localeCompare(b.file)));

      const notes = [];
      if (terms.length) {
        const tried = list.slice(0, limits.words);
        const hits = new Set();
        let read = 0;
        let failed = 0;
        const until = Date.now() + limits.wordsMs;
        const left = await inTurn(tried, 2, until, async (p) => {
          try {
            const png = await service.forReading(p.file, { signal: stopAfter(limits.jobMs) });
            const got = await ocr.recognize({ image: png, languages: Array.isArray(languages) && languages.length ? languages : ['eng'] });
            const seen = String(got?.text || '').toLowerCase();
            read++;
            if (terms.every((t) => seen.includes(t))) hits.add(p.file);
          } catch {
            failed++;
          }
        });
        const beyond = list.length - tried.length + left.length;
        list = list.filter((p) => hits.has(p.file));
        notes.push(`The words were read in ${count(read, 'picture', 'pictures')}, the newest first.`);
        if (failed) notes.push(`${count(failed, 'picture', 'pictures')} could not be read for words.`);
        if (beyond) notes.push(`${count(beyond, 'more picture fits', 'more pictures fit')} the rest of what was asked and ${beyond === 1 ? 'was' : 'were'} not read for words: one call reads ${limits.words} at most, for a limited time. Narrow it by date, name or folder and ask again.`);
      }
      if (found.cut === 'most') notes.push(`Only the first ${limits.walk} files with a picture's ending were looked at. Name a folder or part of a name to look closer.`);
      if (found.cut === 'time') notes.push('The folders took too long to look through, so not all of them were. Name a folder to look closer.');
      if (unread) notes.push(`${count(unread, 'file was', 'files were')} not looked into before the time ran out. Name a folder or part of a name and ask again.`);

      if (!list.length) return text(['No pictures were found.', ...notes].join('\n'));
      const lines = list.slice(0, show).map((p) => [
        p.file,
        formatName(p.format),
        p.width && p.height ? `${p.width} by ${p.height}` : 'size not read',
        sizeOf(p.bytes),
        `${p.takenFrom === 'picture' ? 'taken' : 'file dated'} ${p.taken.replace('T', ' ').slice(0, 16)}`,
        ...(p.place ? ['holds a place'] : []),
      ].join('\t'));
      const head = list.length > show ? `${list.length} pictures were found; the newest ${show} are listed.` : `${count(list.length, 'picture was', 'pictures were')} found, the newest first.`;
      return text([head, ...lines, ...notes].join('\n'));
    },

    copy_pictures_resized: async (args, folders, made) => {
      const service = await pictures();
      if (!service) return refusal(NO_PICTURES);
      const watch = lockerWatch();
      const longest = whole(args.longest_side, 'longest_side', 16, 20000);
      const details = detailsOf(args.details);
      const quality = qualityOf(args.quality);
      const format = args.format === undefined || args.format === null ? 'same' : String(args.format);
      if (!['same', 'jpeg', 'png'].includes(format)) throw new Error('format is same (each copy in its original\'s format, or JPEG when that cannot be written), jpeg or png.');
      const files = await setOf(args, folders, watch, limits.set, 'a set is copied');
      if (!String(args.to_folder ?? '').trim()) throw new Error('Name the folder for the copies.');
      // The folder is checked with a name no file has: inside the folders, and one where new files may be made.
      const dir = path.dirname(made(path.join(String(args.to_folder), `rutba-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}.jpg`), ['.jpg']));
      if (watch.within(dir)) throw new Error('The picture tools make nothing in a Locker folder.');

      const names = new Set();
      const there = [];
      const todo = [];
      for (const file of files) {
        let out = copyName(file, format);
        for (let n = 2; names.has(out.toLowerCase()); n++) out = `${path.basename(out, path.extname(out))} (${n})${path.extname(out)}`.replace(/ \(\d+\) \((\d+)\)\./, ' ($1).');
        names.add(out.toLowerCase());
        const target = path.join(dir, out);
        if (fs.existsSync(target)) there.push(out);
        else todo.push({ file, target, out });
      }
      const undo = todo.length ? folderFor(dir) : () => {};
      const done = [];
      const failed = [];
      const tally = { camera: 0, place: 0, keptCamera: 0, keptPlace: 0, keptPerson: 0 };
      const left = await inTurn(todo, limits.atOnce, Date.now() + limits.startMs, async (item, at) => {
        try {
          const out = await service.copy({ from: item.file, to: item.target, longest, quality, details }, { signal: stopAfter(limits.jobMs) });
          done.push(item.out);
          if (out.had?.camera) tally.camera++;
          if (out.had?.place) tally.place++;
          if (out.kept?.camera) tally.keptCamera++;
          if (out.kept?.place) tally.keptPlace++;
          if (out.kept?.person) tally.keptPerson++;
        } catch (err) {
          if (err?.code === 'EEXIST') there.push(item.out);
          else failed.push([at, `${path.basename(item.file)} (${whyOf(err)})`]);
        }
      });
      if (!done.length) undo();
      // Named in the order they were given, whichever was done first.
      failed.sort((a, b) => a[0] - b[0]);

      const lines = [];
      if (done.length) lines.push(`Copied ${count(done.length, 'picture', 'pictures')} into ${dir}, each inside ${longest} pixels on its longer side and upright. The originals are as they were.`);
      else lines.push('No picture was copied.');
      if (done.length) {
        if (!tally.camera && !tally.place) lines.push('None of the originals held camera details.');
        else if (details === 'none') lines.push(`${count(tally.camera, 'original', 'originals')} held camera details${tally.place ? `, ${tally.place} of them the place the photo was taken` : ''}: none of it is in the copies.`);
        else lines.push(`${count(tally.camera, 'original', 'originals')} held camera details, which are in ${tally.keptCamera === tally.camera ? 'the copies' : `${tally.keptCamera} of the copies (a format that holds none has none)`}. ${tally.place ? (details === 'all' ? `The place the photo was taken is in ${count(tally.keptPlace, 'copy', 'copies')}.` : `The place the photo was taken, held by ${tally.place}, was left out.`) : 'None held a place.'} The small picture inside the details is not carried.${tally.keptPerson ? ` The details of ${count(tally.keptPerson, 'copy', 'copies')} hold a person's name (who took the photo, who owns the camera, or its copyright line), and the name is in ${tally.keptPerson === 1 ? 'that copy' : 'those copies'}.` : ''}`);
      }
      if (there.length) lines.push(`${count(there.length, 'copy was', 'copies were')} already there and left as ${there.length === 1 ? 'it is' : 'they are'}, since nothing is written over: ${some(there)}.`);
      if (failed.length) lines.push(`${count(failed.length, 'picture', 'pictures')} could not be copied: ${some(failed.map((f) => f[1]))}.`);
      if (left.length) lines.push(`${count(left.length, 'picture is', 'pictures are')} still to do: one call works for a limited time. Ask again with the same pictures and folder, and the rest are copied; those already there are left as they are.`);
      return done.length || there.length ? text(lines.join('\n')) : refusal(lines.join('\n'));
    },

    make_contact_sheet: async (args, folders, made) => {
      const service = await pictures();
      if (!service) return refusal(NO_PICTURES);
      const watch = lockerWatch();
      const files = await setOf(args, folders, watch, Math.min(limits.set, service.most?.sheet || 120), 'a sheet shows');
      const to = made(args.to, ['.pdf']);
      if (watch.within(path.dirname(to))) throw new Error('The picture tools make nothing in a Locker folder.');
      const title = String(args.title ?? '').replace(/\s+/g, ' ').trim().slice(0, 200);
      let sheet;
      try {
        sheet = await service.contactSheet({ pictures: files.map((file) => ({ file, caption: path.basename(file) })), title }, { signal: stopAfter(limits.jobMs) });
      } catch (err) {
        throw new Error(`${whyOf(err)} Nothing was made.`);
      }
      if (!sheet.shown) return refusal(`None of the pictures could be read, so no sheet was made: ${some(sheet.unread.map((u) => `${path.basename(u.file)} (${u.why})`), 4)}.`);
      const undo = folderFor(path.dirname(to));
      try {
        fs.writeFileSync(to, sheet.bytes, { flag: 'wx' });
      } catch (err) {
        undo();
        if (err.code === 'EEXIST') throw new Error(`${path.basename(to)} appeared meanwhile, and the AI tools never overwrite a file. Nothing was written. Choose another name.`);
        throw err;
      }
      const lines = [`Made ${to}: ${count(sheet.shown, 'picture', 'pictures')} on ${count(sheet.pages, 'page', 'pages')}, each with its file name. The pictures themselves are as they were.`];
      if (sheet.unread.length) lines.push(`${count(sheet.unread.length, 'picture', 'pictures')} could not be read and ${sheet.unread.length === 1 ? 'stands' : 'stand'} as an empty frame: ${some(sheet.unread.map((u) => `${path.basename(u.file)} (${u.why})`), 6)}.`);
      return text(lines.join('\n'));
    },

    resize_picture: async (args, folders, made) => {
      const given = ['width', 'height', 'longest_side'].filter((k) => args[k] !== undefined && args[k] !== null);
      if (!given.length) throw new Error('Give the new width, the new height, both, or longest_side.');
      if (given.includes('longest_side') && given.length > 1) throw new Error('Give longest_side alone, or width and height.');
      const size = given.includes('longest_side')
        ? { longest: whole(args.longest_side, 'longest_side', 1, 20000) }
        : { ...(given.includes('width') ? { width: whole(args.width, 'width', 1, 20000) } : {}), ...(given.includes('height') ? { height: whole(args.height, 'height', 1, 20000) } : {}) };
      return changed(args, folders, made, { size });
    },

    crop_picture: async (args, folders, made) => changed(args, folders, made, {
      crop: { x: whole(args.x, 'x', 0, 65535), y: whole(args.y, 'y', 0, 65535), width: whole(args.width, 'width', 1, 65535), height: whole(args.height, 'height', 1, 65535) },
    }),

    turn_picture: async (args, folders, made) => {
      const turn = Number(args.turn);
      if (![90, 180, 270].includes(turn)) throw new Error('turn is 90, 180 or 270: degrees clockwise.');
      return changed(args, folders, made, { turn });
    },

    convert_picture: async (args, folders, made) => changed(args, folders, made, {}),
  };
}
