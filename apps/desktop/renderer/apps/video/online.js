// What Video does another way when it is open in a browser tab.
//
// There is no folder beside the project to put a made file in, and a file
// larger than My files takes stays on the person's computer. So what Video
// makes for itself (a frozen frame, a sound effect, a starter's pictures) and
// every file added from the computer is held in the page, and goes into My
// files, beside the project, when the project is saved.

import { sourceList } from '@rutba/studio/rvid';

const page = () => globalThis.rutbaOffice;

/** The largest file My files takes, in bytes. */
export const fileLimit = () => page().limits.file;

/** A made file held in this page, under a path of its own. */
export const holdMade = (name, bytes, type) => page().pathOf(new File([bytes], name, { type }));

/** A file's bytes, wherever online it is. */
export const readBlob = (path, options) => page().blobOf(path, options);

/** The path of a new file called `name`, in the folder `beside` is in. */
export const newBeside = (beside, name) => page().newBeside(beside, name);

/** A file held in this page, put into My files beside `beside`. Answers its path there. */
export const keepBeside = (at, beside) => page().keepBeside(at, beside);

const nameOf = (path) => String(path).split('/').pop();
const isHeld = (path) => String(path).startsWith('/local/');

/**
 * What a project names that is only in this page, put into My files beside
 * `target`, one at a time, `moved(from, to)` after each. One that is larger
 * than My files takes, or could not be sent, stays where it is. Answers the
 * names of those.
 */
export async function keepSources(doc, target, moved, { keep = keepBeside, read = readBlob, limit = fileLimit() } = {}) {
  const stayed = [];
  const named = new Set(sourceList(doc).map((s) => s.url));
  if (doc.intro?.brand?.logo?.url) named.add(doc.intro.brand.logo.url);
  for (const at of named) {
    if (!isHeld(at)) continue;
    try {
      if ((await read(at)).size > limit) stayed.push(nameOf(at));
      else moved(at, await keep(at, target));
    } catch {
      stayed.push(nameOf(at));
    }
  }
  return stayed;
}
