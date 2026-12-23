// How the AI tools know a Locker folder, so that nothing in one is found,
// counted, read, made or changed by a tool that names a file (access.js
// resolveIn) or walks a folder: also when the Locker folder lies inside a
// folder the person gave the tools, and whether it stands locked or open at
// the time.
//
// A Locker folder carries its own marks on the disk: its key file and its
// rules file at its top, and the names the Locker gives its own things. The
// names are written out here and not imported: the Locker is not AI Tools'
// code, and the program an AI app starts loads none of it. A test holds
// these names to the Locker's own (tests/mcp-pictures.test.js).

import fs from 'node:fs';
import path from 'node:path';

/** The files at the top of a Locker folder: its keys and its rules. */
export const LOCKER_MARKS = ['.rutbalocker-keys', '.rutbalocker'];

/** A name that is the Locker's own: its marks, its folders of plain and old copies, a locked file and a file half written. */
export const isLockerName = (name) => LOCKER_MARKS.includes(name) || name === '.rutba-open' || name === '.rlocker-old' || name.endsWith('.rlock') || name.endsWith('.rlock.d') || /^\.rl-[0-9a-f]{24}\.part$/.test(name);

/**
 * Asked of one call's folders: `within(dir)` is whether the folder is a
 * Locker folder, lies inside one, or is one of the Locker's own. Each folder
 * is looked at once, and so is each folder above it, up to the top of the drive.
 */
export function lockerWatch() {
  const known = new Map();
  const marked = (dir) => LOCKER_MARKS.some((m) => {
    try {
      return fs.existsSync(path.join(dir, m));
    } catch {
      return false;
    }
  });
  function within(dir) {
    const full = path.resolve(dir);
    if (known.has(full)) return known.get(full);
    const up = path.dirname(full);
    const is = isLockerName(path.basename(full)) || marked(full) || (up !== full && within(up));
    known.set(full, is);
    return is;
  }
  return { within, holds: (file) => isLockerName(path.basename(file)) || within(path.dirname(file)) };
}
