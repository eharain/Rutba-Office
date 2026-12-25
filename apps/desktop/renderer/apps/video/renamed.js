// A file renamed inside Office while a Video window holds it: a recording named
// from the end card of Recorder or Live Broadcast, or a recent file from the
// start page. The project kept the old path, and its clip was a missing file
// the next time (B218). Everything that says the old path says the new one.

/** The same path, whichever way its slashes lean. */
export const samePath = (a, b) => typeof a === 'string' && typeof b === 'string' && a.replace(/\//g, '\\') === b.replace(/\//g, '\\');

// Words a person wrote, which may say anything.
const WORDS = new Set(['text', 'name', 'label', 'title']);

/** `value` with `from` as `to`, in its values and in its keys (a project's sources go by path); the same object when it is not in there. */
export function withRenamed(value, from, to) {
  if (samePath(value, from)) return to;
  if (Array.isArray(value)) {
    const next = value.map((v) => withRenamed(v, from, to));
    return next.some((v, i) => v !== value[i]) ? next : value;
  }
  if (!value || Object.getPrototypeOf(value) !== Object.prototype) return value;
  let changed = false;
  const next = {};
  for (const [k, v] of Object.entries(value)) {
    const key = samePath(k, from) ? to : k;
    const kept = WORDS.has(k) && typeof v === 'string' ? v : withRenamed(v, from, to);
    if (key !== k || kept !== v) changed = true;
    next[key] = kept;
  }
  return changed ? next : value;
}

/** A map by path, or by path and decoder (`path#1`), with the entries of `from` under `to`, in their places. */
export function renameKeys(map, from, to) {
  const moved = [...map].map(([key, v]) => {
    const [, path, decoder] = /^(.*?)(#\d+)?$/s.exec(key);
    return samePath(path, from) ? [`${to}${decoder || ''}`, v] : [key, v];
  });
  map.clear();
  for (const [key, v] of moved) map.set(key, v);
}
