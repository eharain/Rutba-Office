// Export goes on from its last finished part (S30). Our own export is made
// in parts (@rutba/media/export PART_SECONDS); one that stalls or is
// stopped after a part keeps its scratch file and where that part ends, for
// as long as Rutba Office runs. The next go that makes the same film, the
// same project with the same choices, cuts the file back to the part and
// goes on from there. An encoder that writes another stream (the
// processor's after the graphics card's) cannot go on from it, and the film
// starts again from the beginning in a new file.

// The export that stalled or was stopped part way: { key, docKey, temp, part, of }.
let unfinished = null;

/** A short fingerprint of a value: the same film has the same one. */
export function exportKey(value) {
  let text;
  try { text = JSON.stringify(value); } catch { return null; }
  if (text === undefined) return null;
  // FNV-1a, two lanes, so two projects never share one by chance.
  let a = 0x811c9dc5;
  let b = 0x01000193;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    a = Math.imul(a ^ c, 0x01000193) >>> 0;
    b = Math.imul(b ^ c, 0x5bd1e995) >>> 0;
  }
  return `${text.length.toString(36)}-${a.toString(36)}-${b.toString(36)}`;
}

/** The export of this project that stopped part way, if any: { at, of } in seconds of film. */
export function unfinishedExport(doc) {
  if (!unfinished || unfinished.docKey !== exportKey(doc)) return null;
  return { at: unfinished.part.seconds, of: unfinished.of };
}

/** The part kept for `key`, or null; any other part is let go of, its file with it. */
async function takeUnfinished(shell, key) {
  const left = unfinished;
  if (!left) return null;
  if (key && left.key === key && typeof shell.fs.cut === 'function') return left;
  unfinished = null;
  await shell.fs.dropTemp({ path: left.temp }).catch(() => {});
  return null;
}

/** Let go of the part kept, its scratch file with it: the next export starts from the beginning. */
export async function forgetUnfinished(shell) {
  await takeUnfinished(shell, null);
}

/**
 * One pass of an export into a scratch file, going on from the part kept
 * for `key` where there is one. `encode({ sink, resume, onPart })` makes
 * the film (encodeMovie). `was` is a scratch file of an earlier pass, let
 * go of now. `onResume({ at, of })` is said when it goes on from a part, and
 * `onResume(null)` when the encoder could not and the film starts again.
 * Answers { movie, temp }: the film, and the scratch file holding it. On a
 * stall or a stop after a part, the file is kept to go on from and the
 * error is thrown; with no part made, the file is let go of.
 */
export async function passFromParts(shell, { key, docKey, of, encode, was = null, onResume = null }) {
  const left = await takeUnfinished(shell, key);
  if (was && was !== left?.temp) await shell.fs.dropTemp({ path: was }).catch(() => {});
  let temp = null;
  let part = null;
  if (left) {
    try {
      // What was written after the part is cut away first.
      await shell.fs.cut({ path: left.temp, size: left.part.size });
      temp = left.temp;
      part = left.part;
    } catch {
      await forgetUnfinished(shell);
    }
  }
  if (!part) temp = (await shell.fs.temp({ ext: '.mp4' })).path;
  let last = part;
  const go = (resume) => {
    const file = temp;
    const sink = {
      write: (bytes) => shell.fs.append({ path: file, bytes }),
      patch: (offset, bytes) => shell.fs.patch({ path: file, offset, bytes }),
    };
    return encode({ sink, resume, onPart: (p) => { last = p; } });
  };
  let movie;
  try {
    if (part) onResume?.({ at: part.seconds, of });
    try {
      movie = await go(part);
    } catch (err) {
      if (err?.code !== 'NOT_SAME_ENCODER') throw err;
      // This encoder writes another stream than the part's: the film from the beginning, in a new file.
      unfinished = null;
      await shell.fs.dropTemp({ path: temp }).catch(() => {});
      temp = (await shell.fs.temp({ ext: '.mp4' })).path;
      last = null;
      onResume?.(null);
      movie = await go(null);
    }
  } catch (err) {
    // Stalled or stopped after a part was made: the file and the part are kept for the next go.
    if (last) unfinished = { key, docKey, temp, part: last, of };
    else await shell.fs.dropTemp({ path: temp }).catch(() => {});
    throw err;
  }
  if (unfinished?.temp === temp) unfinished = null;
  return { movie, temp };
}
