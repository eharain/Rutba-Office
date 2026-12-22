// What crosses between the page and the server.
//
// A call's arguments and its answer are what Electron would have copied from
// one process to the other: plain values with pictures' bytes, dates and the
// odd table in them. They go as one parcel: the length of a JSON tree, the
// tree, then the bytes it points into. The browser and the server read the
// same file.
//
// Nothing is made from a name in a parcel: a tag outside the five below is
// refused, and `__proto__` is never a key.

export const PARCEL = 'application/x-rutba-parcel';
const TAG = '\u0001';
/** A tree deeper than this is refused rather than walked. */
const DEEPEST = 400;

const ARRAYS = { Uint8ClampedArray, Int8Array, Uint16Array, Int16Array, Uint32Array, Int32Array, Float32Array, Float64Array };
const bad = (message) => Object.assign(new Error(message), { code: 'bad-request' });

/** A value as a parcel. `text` sees every string on its way out, a key's too, and answers what goes in its place. */
export function pack(value, { text = null } = {}) {
  const parts = [];
  const say = text || ((s) => s);
  const walk = (v, depth) => {
    if (depth > DEEPEST) throw bad('That goes too deep to send.');
    if (typeof v === 'string') return say(v);
    if (typeof v === 'number') return Number.isFinite(v) && !Object.is(v, -0) ? v : { [TAG]: 'n', v: Object.is(v, -0) ? '-0' : String(v) };
    if (v === null || typeof v === 'boolean') return v;
    if (v === undefined || typeof v === 'function' || typeof v === 'symbol') return { [TAG]: 'u' };
    if (typeof v === 'bigint') return { [TAG]: 'n', v: `${v}n` };
    if (ArrayBuffer.isView(v) || v instanceof ArrayBuffer) {
      const bytes = v instanceof ArrayBuffer ? new Uint8Array(v) : new Uint8Array(v.buffer, v.byteOffset, v.byteLength);
      const kind = Object.keys(ARRAYS).find((k) => v instanceof ARRAYS[k]);
      parts.push(bytes);
      return { [TAG]: 'b', i: parts.length - 1, ...(kind ? { k: kind } : {}) };
    }
    if (v instanceof Date) return { [TAG]: 'd', v: Number.isNaN(v.getTime()) ? null : v.getTime() };
    if (v instanceof Map) return { [TAG]: 'm', v: [...v].map(([k, x]) => [walk(k, depth + 1), walk(x, depth + 1)]) };
    if (v instanceof Set) return { [TAG]: 's', v: [...v].map((x) => walk(x, depth + 1)) };
    if (Array.isArray(v)) return v.map((x) => walk(x, depth + 1));
    const out = {};
    for (const key of Object.keys(v)) {
      if (key === '__proto__' || key === TAG || v[key] === undefined || typeof v[key] === 'function') continue;
      out[say(key)] = walk(v[key], depth + 1);
    }
    return out;
  };
  const tree = walk(value, 0);
  const head = new TextEncoder().encode(JSON.stringify({ v: tree, parts: parts.map((p) => p.byteLength) }));
  const out = new Uint8Array(4 + head.length + parts.reduce((n, p) => n + p.byteLength, 0));
  new DataView(out.buffer).setUint32(0, head.length, true);
  out.set(head, 4);
  let at = 4 + head.length;
  for (const p of parts) {
    out.set(p, at);
    at += p.byteLength;
  }
  return out;
}

/** The value a parcel holds. Throws, with the code `bad-request`, for anything that is not one. */
export function unpack(bytes) {
  const all = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (all.byteLength < 4) throw bad('That is not a parcel.');
  const length = new DataView(all.buffer, all.byteOffset, 4).getUint32(0, true);
  if (4 + length > all.byteLength) throw bad('That parcel is cut short.');
  let head;
  try {
    head = JSON.parse(new TextDecoder().decode(all.subarray(4, 4 + length)));
  } catch {
    throw bad('That parcel cannot be read.');
  }
  if (!head || !Array.isArray(head.parts)) throw bad('That parcel cannot be read.');
  const parts = [];
  let at = 4 + length;
  for (const size of head.parts) {
    if (!Number.isInteger(size) || size < 0 || at + size > all.byteLength) throw bad('That parcel is cut short.');
    // A copy: what is read from a parcel never holds the rest of it.
    parts.push(all.slice(at, at + size));
    at += size;
  }
  if (at !== all.byteLength) throw bad('That parcel is longer than it says.');
  const walk = (v, depth) => {
    if (depth > DEEPEST) throw bad('That goes too deep to read.');
    if (v === null || typeof v !== 'object') return v;
    if (Array.isArray(v)) return v.map((x) => walk(x, depth + 1));
    if (Object.hasOwn(v, TAG)) return tagged(v, depth);
    const out = {};
    for (const key of Object.keys(v)) if (key !== '__proto__') out[key] = walk(v[key], depth + 1);
    return out;
  };
  const list = (v) => (Array.isArray(v) ? v : (() => { throw bad('That parcel cannot be read.'); })());
  const tagged = (v, depth) => {
    switch (v[TAG]) {
      case 'u': return undefined;
      case 'n': return String(v.v).endsWith('n') ? big(v.v) : Number(v.v);
      case 'd': return new Date(v.v ?? NaN);
      case 'm': return new Map(list(v.v).map((e) => [walk(list(e)[0], depth + 1), walk(e[1], depth + 1)]));
      case 's': return new Set(list(v.v).map((x) => walk(x, depth + 1)));
      case 'b': {
        const part = parts[v.i];
        if (!part) throw bad('That parcel cannot be read.');
        if (!v.k) return part;
        const Kind = Object.hasOwn(ARRAYS, v.k) ? ARRAYS[v.k] : null;
        if (!Kind || part.byteLength % Kind.BYTES_PER_ELEMENT) throw bad('That parcel cannot be read.');
        return new Kind(part.buffer, 0, part.byteLength / Kind.BYTES_PER_ELEMENT);
      }
      default: throw bad('That parcel cannot be read.');
    }
  };
  const big = (s) => {
    if (!/^-?\d{1,400}n$/.test(String(s))) throw bad('That parcel cannot be read.');
    return BigInt(String(s).slice(0, -1));
  };
  return walk(head.v, 0);
}
