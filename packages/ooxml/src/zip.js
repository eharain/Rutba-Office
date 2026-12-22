/**
 * ZIP layer, written for PRESERVATION rather than for convenience.
 *
 * Fidelity starts here and most implementations lose it here. A library that
 * decompresses everything on read and recompresses everything on write has
 * already changed every byte of a file it was only asked to edit one cell of.
 * Then a customer opens it in Excel, something subtle is different, and nobody
 * can tell you which layer did it.
 *
 * So every entry keeps BOTH forms:
 *   - `stored`  the original compressed bytes, method, CRC and sizes
 *   - `raw`     lazily decompressed, only if something asks for it
 *
 * An entry nobody modified is written back from `stored`, verbatim. That is what
 * makes "we preserve what we do not understand" a guarantee rather than a hope:
 * charts, pivot caches, conditional formatting, VML, embedded objects and OLE
 * survive because their bytes are never regenerated.
 *
 * Entry ORDER is preserved too. It carries no semantics in the spec, but some
 * consumers are order-sensitive in practice, and preserving it costs nothing.
 */
import zlib from 'node:zlib';

const LOCAL_SIG = 0x04034b50;
const CENTRAL_SIG = 0x02014b50;
const EOCD_SIG = 0x06054b50;
const EOCD64_LOCATOR_SIG = 0x07064b50;
const EOCD64_SIG = 0x06064b50;

/**
 * Table-based CRC-32 in plain JS. This used to live inside the feature test
 * below, constructed only on Node versions lacking `zlib.crc32` — which made it
 * unreachable for testing on versions that have it. It is now built
 * unconditionally (256 words, once per process) and exported, because it is the
 * implementation a browser runs and its answers must be provably identical to
 * zlib's.
 */
const crc32Js = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[i] = c >>> 0;
  }
  return (buf) => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) c = table[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
})();

const crc32 = typeof zlib.crc32 === 'function' ? (buf) => zlib.crc32(buf) >>> 0 : crc32Js;

/**
 * What one entry may unpack to: a gigabyte, or four times what it holds if that
 * is more, for a large video stored in a presentation. Deflate reaches a
 * thousand to one, so a file of a megabyte could ask for more than the computer has.
 */
export function inflateLimit(compressedLength) {
  return Math.max(1024 * 1024 * 1024, compressedLength * 4);
}

/**
 * A narrower limit for this whole process: `total` bytes a file may say it unpacks to, `part` bytes for
 * one entry, and how many `parts` it may hold. Then an entry may not unpack to more than the file's own
 * directory says either, so the sums checked when a file is read are the sums that hold. Null, as on the
 * desktop, is no narrower limit. A server that opens other people's files sets one.
 */
let budget = null;

export function setZipBudget(limits) {
  budget = limits ? { total: Infinity, part: Infinity, parts: Infinity, ...limits } : null;
}

const tooBig = (name) => new Error(`${name} unpacks to more than this program can hold, so it was not opened.`);

/** Raw deflate, within that limit. Past it, a sentence and not a library's error. */
export function inflateRaw(compressed, name = 'A part of this file', limit = inflateLimit(compressed.length)) {
  try {
    return zlib.inflateRawSync(compressed, { maxOutputLength: limit });
  } catch (err) {
    if (err?.code === 'ERR_BUFFER_TOO_LARGE') throw tooBig(name);
    throw err;
  }
}

export class ZipEntry {
  constructor({ name, method, crc, compressedSize, uncompressedSize, compressed, dosTime, dosDate, flags, externalAttrs, comment }) {
    this.name = name;
    this.method = method;
    this.crc = crc;
    this.compressedSize = compressedSize;
    this.uncompressedSize = uncompressedSize;
    this.dosTime = dosTime;
    this.dosDate = dosDate;
    this.flags = flags;
    this.externalAttrs = externalAttrs;
    this.comment = comment;
    /** original compressed bytes — the thing we write back when untouched */
    this.compressed = compressed;
    this._raw = null;
    this._map = null;
    this.modified = false;
  }

  /** Decompressed bytes. Decompressing does NOT mark the entry modified. */
  get data() {
    if (this._raw === null) {
      this._raw = this.method === 8 ? inflateRaw(this.compressed, this.name, budget ? Math.max(1, Math.min(this.uncompressedSize, budget.part)) : undefined) : Buffer.from(this.compressed);
      this._mapped();
    }
    return this._raw;
  }

  /**
   * Read through `fn`: the bytes, once inflated, are what `fn` makes of
   * them, and the entry is still unchanged, so it writes its original bytes
   * (a Strict part read as Transitional, strict.js). Mapped now when the
   * bytes are already inflated, else when they are.
   */
  mapRead(fn) {
    this._map = fn;
    if (this._raw !== null) this._mapped();
  }

  _mapped() {
    const fn = this._map;
    if (!fn) return;
    this._map = null;
    this._raw = fn(this._raw);
  }

  /** Replacing the bytes is the only thing that marks an entry modified. */
  set data(buf) {
    const bytes = Buffer.isBuffer(buf) ? buf : Buffer.from(buf);
    this._map = null;
    this._raw = bytes;
    this.modified = true;
    this.uncompressedSize = bytes.length;
    this.crc = crc32(bytes);
  }

  /** Bytes to write: the untouched original, or a fresh compression. */
  serialize() {
    if (!this.modified) {
      return { method: this.method, payload: this.compressed, crc: this.crc, uncompressedSize: this.uncompressedSize };
    }
    // Recompress with the method the entry already used, so an edited part does
    // not silently change storage strategy relative to its siblings.
    if (this.method === 0) {
      return { method: 0, payload: this._raw, crc: this.crc, uncompressedSize: this._raw.length };
    }
    // Level 6, zlib's default: level 9 took 7.8 s for a 34 MB sheet part where
    // 6 takes 0.8 s, for a file about 8% larger. Saving runs on the main
    // thread, so the slower level froze every window for the difference.
    // A part deflated ahead, off the thread (`precompressEntries`), is used
    // as it is, while it is still the part's bytes.
    const deflated = this._deflatedFor === this._raw && this._deflated ? this._deflated : zlib.deflateRawSync(this._raw, { level: 6 });
    return { method: 8, payload: deflated, crc: this.crc, uncompressedSize: this._raw.length };
  }
}

const deflateRawAsync = (raw) => new Promise((resolve, reject) => {
  zlib.deflateRaw(raw, { level: 6 }, (err, out) => (err ? reject(err) : resolve(out)));
});

/**
 * Deflate every changed part on Node's thread pool, ahead of the write, so
 * the write that follows only assembles the archive: a save of a large
 * workbook spent most of its time compressing on the main thread, holding
 * every window. Each result is kept with the bytes it was made from, and
 * used only while they are still the part's.
 */
export async function precompressEntries(entries) {
  if (typeof zlib?.deflateRaw !== 'function') return;
  await Promise.all(entries.map(async (entry) => {
    if (!entry.modified || entry.method === 0 || !entry._raw) return;
    if (entry._deflatedFor === entry._raw && entry._deflated) return;
    const raw = entry._raw;
    const out = await deflateRawAsync(raw);
    entry._deflated = out;
    entry._deflatedFor = raw;
  }));
}

/**
 * Inflate raw-deflate bytes WITHOUT `node:zlib`, via the WHATWG
 * `DecompressionStream('deflate-raw')` — a global in every modern browser and
 * in Node >= 18. Raw deflate has exactly one decoding, so the output is
 * byte-for-byte what `zlib.inflateRawSync` produces; only the shape of the API
 * differs (async, Uint8Array chunks).
 */
export async function inflateRawStream(compressed) {
  const ds = new DecompressionStream('deflate-raw');
  // Copy before writing: entry payloads are subarrays of the whole archive
  // buffer, and a stream implementation is allowed to detach what it is handed.
  const chunk = new Uint8Array(compressed.byteLength);
  chunk.set(compressed);
  const writer = ds.writable.getWriter();
  const writing = writer.write(chunk).then(() => writer.close());
  writing.catch(() => {}); // corrupt input surfaces via the read loop, not as an unhandled rejection
  const reader = ds.readable.getReader();
  const chunks = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.length;
  }
  await writing;
  if (chunks.length === 1) return chunks[0];
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) { out.set(c, offset); offset += c.length; }
  return out;
}

const hasZlibInflate = typeof zlib?.inflateRawSync === 'function';
/** Whether a part can be inflated where it is asked for; without, only `inflateEntries` can. */
export const canInflateSync = hasZlibInflate;

/**
 * Downstream code calls `.toString('utf8')` and friends on entry data, so on a
 * host that has Buffer the stream inflater's output is re-viewed as one
 * (zero-copy). On a host without Buffer the Uint8Array passes through — those
 * call sites are the Buffer audit's problem, not this function's.
 */
const asHostBytes = (u8) => (typeof Buffer === 'undefined' ? u8 : Buffer.from(u8.buffer, u8.byteOffset, u8.byteLength));

/**
 * Pre-inflate every deflated entry so that everything DOWNSTREAM of an async
 * read stays synchronous and untouched: once `_raw` is populated, the lazy
 * `data` getter never reaches for zlib. Populating the cache is a read, not an
 * edit — `modified` stays false and untouched entries still round-trip from
 * their original compressed bytes.
 *
 * @param {ZipEntry[]} entries
 * @param {{inflate?: 'stream'}} [options] internal — `'stream'` forces the
 *   DecompressionStream path even where zlib exists, which is how tests
 *   exercise the browser path on Node. Default: zlib when present (fast,
 *   byte-identical), the stream otherwise.
 */
export async function inflateEntries(entries, { inflate } = {}) {
  const useStream = inflate === 'stream' || !hasZlibInflate;
  await Promise.all(entries.map(async (entry) => {
    if (entry.method !== 8 || entry._raw !== null) return;
    entry._raw = useStream
      ? asHostBytes(await inflateRawStream(entry.compressed))
      : inflateRaw(entry.compressed, entry.name);
    entry._mapped();
  }));
}

/** Locate the end-of-central-directory, tolerating a trailing comment. */
function findEocd(buf) {
  const min = Math.max(0, buf.length - 22 - 0xffff);
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) === EOCD_SIG) return i;
  }
  throw new Error('not a zip archive: no end-of-central-directory record');
}

/**
 * A record a damaged archive points at, checked before it is read: one that
 * runs past the end of the file is refused in a sentence rather than read
 * into a RangeError from deep in Buffer.
 */
function within(buf, at, length, what) {
  if (!Number.isSafeInteger(at) || !Number.isSafeInteger(length) || at < 0 || length < 0 || at + length > buf.length) {
    throw new Error(`not a complete zip archive: ${what} points past the end of the file`);
  }
}

/**
 * @param {Buffer} buf
 * @returns {{entries: ZipEntry[], comment: Buffer}}
 */
export function readZip(buf) {
  const eocd = findEocd(buf);
  let count = buf.readUInt16LE(eocd + 10);
  let cdOffset = buf.readUInt32LE(eocd + 16);
  const commentLen = buf.readUInt16LE(eocd + 20);
  const comment = buf.subarray(eocd + 22, eocd + 22 + commentLen);

  // ZIP64: a real-world large workbook can exceed the 32-bit fields.
  if (count === 0xffff || cdOffset === 0xffffffff) {
    for (let i = eocd - 20; i >= 0; i--) {
      if (buf.readUInt32LE(i) === EOCD64_LOCATOR_SIG) {
        within(buf, i, 20, 'the zip64 locator');
        const z64 = Number(buf.readBigUInt64LE(i + 8));
        within(buf, z64, 56, 'the zip64 directory');
        if (buf.readUInt32LE(z64) !== EOCD64_SIG) throw new Error('malformed zip64 end-of-central-directory');
        count = Number(buf.readBigUInt64LE(z64 + 32));
        cdOffset = Number(buf.readBigUInt64LE(z64 + 48));
        break;
      }
    }
  }

  if (budget && count > budget.parts) throw new Error('This file has more parts than this program can hold, so it was not opened.');
  const entries = [];
  let total = 0;
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    within(buf, p, 46, `the directory's entry ${i + 1}`);
    if (buf.readUInt32LE(p) !== CENTRAL_SIG) throw new Error('malformed central directory at entry ' + i);
    const flags = buf.readUInt16LE(p + 8);
    const method = buf.readUInt16LE(p + 10);
    const dosTime = buf.readUInt16LE(p + 12);
    const dosDate = buf.readUInt16LE(p + 14);
    const crc = buf.readUInt32LE(p + 16);
    let compressedSize = buf.readUInt32LE(p + 20);
    let uncompressedSize = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLength = buf.readUInt16LE(p + 32);
    const externalAttrs = buf.readUInt32LE(p + 38);
    let localOffset = buf.readUInt32LE(p + 42);
    within(buf, p + 46, nameLen + extraLen + commentLength, `the directory's entry ${i + 1}`);
    const name = buf.toString('utf8', p + 46, p + 46 + nameLen);
    const extra = buf.subarray(p + 46 + nameLen, p + 46 + nameLen + extraLen);

    // ZIP64 extended information extra field
    if (uncompressedSize === 0xffffffff || compressedSize === 0xffffffff || localOffset === 0xffffffff) {
      let e = 0;
      while (e + 4 <= extra.length) {
        const headerId = extra.readUInt16LE(e);
        const size = extra.readUInt16LE(e + 2);
        if (headerId === 0x0001) {
          let o = e + 4;
          within(extra, o, ((uncompressedSize === 0xffffffff) + (compressedSize === 0xffffffff) + (localOffset === 0xffffffff)) * 8, `the zip64 sizes of ${name}`);
          if (uncompressedSize === 0xffffffff) { uncompressedSize = Number(extra.readBigUInt64LE(o)); o += 8; }
          if (compressedSize === 0xffffffff) { compressedSize = Number(extra.readBigUInt64LE(o)); o += 8; }
          if (localOffset === 0xffffffff) { localOffset = Number(extra.readBigUInt64LE(o)); o += 8; }
          break;
        }
        e += 4 + size;
      }
    }

    if (budget) {
      total += uncompressedSize;
      if (uncompressedSize > budget.part) throw tooBig(name);
      if (total > budget.total) throw tooBig('This file');
    }

    // The local header's name/extra lengths can differ from the central ones.
    within(buf, localOffset, 30, `the entry ${name}`);
    if (buf.readUInt32LE(localOffset) !== LOCAL_SIG) throw new Error('malformed local header for ' + name);
    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    within(buf, dataStart, compressedSize, `the entry ${name}`);

    entries.push(new ZipEntry({
      name, method, crc, compressedSize, uncompressedSize, flags, dosTime, dosDate, externalAttrs,
      comment: buf.subarray(p + 46 + nameLen + extraLen, p + 46 + nameLen + extraLen + commentLength),
      compressed: buf.subarray(dataStart, dataStart + compressedSize),
    }));
    p += 46 + nameLen + extraLen + commentLength;
  }
  return { entries, comment };
}

/**
 * @param {ZipEntry[]} entries in the order they should appear
 * @param {Buffer} [archiveComment]
 */
export function writeZip(entries, archiveComment = Buffer.alloc(0)) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.name, 'utf8');
    const { method, payload, crc, uncompressedSize } = entry.serialize();
    // Data descriptors would move the sizes after the payload; we always write
    // them in the header, so clear the flag rather than lie about it.
    const flags = (entry.flags ?? 0) & ~0x0008;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(LOCAL_SIG, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(entry.dosTime ?? 0, 10);
    local.writeUInt16LE(entry.dosDate ?? 0x2821, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(payload.length, 18);
    local.writeUInt32LE(uncompressedSize, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);
    locals.push(local, nameBuf, payload);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(CENTRAL_SIG, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(entry.dosTime ?? 0, 12);
    central.writeUInt16LE(entry.dosDate ?? 0x2821, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(payload.length, 20);
    central.writeUInt32LE(uncompressedSize, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(entry.externalAttrs ?? 0, 38);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBuf);

    offset += local.length + nameBuf.length + payload.length;
  }

  const centralBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22 + archiveComment.length);
  eocd.writeUInt32LE(EOCD_SIG, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(archiveComment.length, 20);
  archiveComment.copy(eocd, 22);
  return Buffer.concat([...locals, centralBuf, eocd]);
}

export { crc32, crc32Js };
