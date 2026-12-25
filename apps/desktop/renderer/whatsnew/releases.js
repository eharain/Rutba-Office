// Which releases What's new can step through, and in what order. Pure: the
// build writes the list with it (build/bundle.js), the dialog steps by it, and
// the engine tests read it without a window.

/** A version read into its numbers, or null: 2.30.0, and a development build's 2.31.0-dev. */
function read(version) {
  const m = /^(\d+)\.(\d+)\.(\d+)(-.+)?$/.exec(String(version ?? ''));
  return m ? { at: [Number(m[1]), Number(m[2]), Number(m[3])], early: Boolean(m[4]) } : null;
}

/** Below 0 when `a` came before `b`: by number, so 2.4.0 is before 2.28.0; a development build is before its release. */
export function compareVersions(a, b) {
  const [x, y] = [read(a), read(b)];
  if (!x || !y) return 0;
  for (let i = 0; i < 3; i++) if (x.at[i] !== y.at[i]) return x.at[i] - y.at[i];
  return Number(y.early) - Number(x.early);
}

/**
 * The releases there are notes of, oldest first, from the names in
 * docs/releases, up to the version installed. A translation of a release's
 * notes (v2.25.0.ur.md) is not a release of its own.
 * @param {string[]} names
 * @param {string} installed
 */
export function releasesIn(names, installed) {
  return names
    .map((name) => /^v(\d+\.\d+\.\d+)\.md$/.exec(name)?.[1])
    .filter((v) => v && compareVersions(v, installed) <= 0)
    .sort(compareVersions);
}

/**
 * The releases either side of the one on show, null at an end. The installed
 * version is the last, whether or not it has notes; the one on show need not
 * have any either.
 * @param {string[]} versions the releases with notes, oldest first
 * @param {string} at the version on show
 * @param {string} installed
 */
export function neighbours(versions, at, installed) {
  if (!read(at)) return { previous: null, next: null };
  const before = (v, other) => Math.sign(compareVersions(v, other)) === -1;
  const all = [...versions.filter((v) => before(v, installed)), installed];
  return {
    previous: all.filter((v) => before(v, at)).at(-1) ?? null,
    next: all.find((v) => compareVersions(v, at) > 0) ?? null,
  };
}
