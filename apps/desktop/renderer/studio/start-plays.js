// Whether a recording that has just been written opens at all (B265): its first
// pieces, as the recorder gave them, are opened the way a player would. Only the
// start is tried, whatever the length: damage further on is not seen here.

/** How much of the start is kept to be tried: the head of the file and its first pictures. */
export const START_BYTES = 4 * 1024 * 1024;
/** A computer too busy to answer in this long has not said that the file is bad. */
const WITHIN_MS = 5000;

/**
 * True when a player opens it, false when a player says it cannot, null when nobody can tell:
 * a kind this computer has no player for, or no answer in time.
 * @param {Blob[]} pieces
 * @param {string} type as the recorder names it
 * @returns {Promise<boolean | null>}
 */
export async function startPlays(pieces, type, within = WITHIN_MS) {
  if (typeof document === 'undefined' || !pieces.length) return null;
  const el = document.createElement(type.startsWith('audio/') ? 'audio' : 'video');
  if (!el.canPlayType(type)) return null;
  const url = URL.createObjectURL(new Blob(pieces, { type }));
  let timer;
  try {
    return await new Promise((resolve) => {
      timer = setTimeout(() => resolve(null), within);
      el.onloadedmetadata = () => resolve(true);
      el.onerror = () => resolve(false);
      el.muted = true;
      el.preload = 'metadata';
      el.src = url;
    });
  } finally {
    clearTimeout(timer);
    el.onloadedmetadata = null;
    el.onerror = null;
    el.removeAttribute('src');
    el.load();
    URL.revokeObjectURL(url);
  }
}
