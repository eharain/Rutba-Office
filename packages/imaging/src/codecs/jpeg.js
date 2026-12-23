// JPEG (ITU T.81, JFIF): read and written here, for work done away from a
// window, where there is no Chromium to draw a photo.
//
// Read: baseline, extended sequential and progressive pictures with Huffman
// coding at 8 bits a sample; grey, YCbCr, RGB, CMYK and YCCK; any sampling;
// restart marks. A picture can be read at a half, a quarter or an eighth of
// its size straight from its coefficients, which is how a large photo is made
// small without first being held whole. Arithmetic coding, lossless JPEG and
// 12 bits a sample are refused in a sentence. A file that ends before its
// pixels do, or whose codes run past a block, is refused as damaged; nothing
// is guessed.
//
// Written: baseline, YCbCr, with the standard tables, colour at half
// resolution below quality 90.

import { bad, asBytes, checkSize, rgbaOf } from './bytes.js';

/** The natural place of each coefficient, in the order a file gives them. */
const ZIGZAG = (() => {
  const out = new Uint8Array(64);
  let x = 0;
  let y = 0;
  for (let i = 0; i < 64; i++) {
    out[i] = y * 8 + x;
    if ((x + y) % 2 === 0) {
      if (x === 7) y++;
      else if (y === 0) x++;
      else { x++; y--; }
    } else if (y === 7) x++;
    else if (x === 0) y++;
    else { x--; y++; }
  }
  return out;
})();

/** T[n][x * n + u]: one dimension of the inverse transform to n samples from the lowest n coefficients. */
const TABLES = {};
for (const n of [1, 2, 4, 8]) {
  const t = new Float32Array(n * n);
  for (let x = 0; x < n; x++) {
    for (let u = 0; u < n; u++) t[x * n + u] = 0.5 * (u === 0 ? Math.SQRT1_2 : 1) * Math.cos(((2 * x + 1) * u * Math.PI) / (2 * n));
  }
  TABLES[n] = t;
}

/** The cosines of the fast transform: cos(k * pi / 16). */
const K1 = Math.cos(Math.PI / 16);
const K2 = Math.cos((2 * Math.PI) / 16);
const K3 = Math.cos((3 * Math.PI) / 16);
const K5 = Math.cos((5 * Math.PI) / 16);
const K6 = Math.cos((6 * Math.PI) / 16);
const K7 = Math.cos((7 * Math.PI) / 16);
/** What each coefficient is weighed by in one dimension: a half, and a root of a half more for the first. */
const WEIGHT = [0.5 * Math.SQRT1_2, 0.5, 0.5, 0.5, 0.5, 0.5, 0.5, 0.5];

const SOF_NAMES = { 0xc3: 'lossless', 0xc5: 'differential', 0xc6: 'differential', 0xc7: 'lossless', 0xc9: 'arithmetic', 0xca: 'arithmetic', 0xcb: 'lossless', 0xcd: 'arithmetic', 0xce: 'arithmetic', 0xcf: 'lossless' };

/** The most passes a progressive picture is read through. */
const MAX_SCANS = 200;

export function isJpeg(b) {
  return b.length >= 4 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff;
}

const damaged = (why) => bad(`This JPEG picture is damaged: ${why}.`);

/** The frame header: found without decoding anything. */
function readFrame(b, limits) {
  if (!isJpeg(b)) bad('This is not a JPEG picture.');
  let p = 2;
  while (p + 4 <= b.length) {
    if (b[p] !== 0xff) { p++; continue; }
    const marker = b[p + 1];
    if (marker === 0xff) { p++; continue; }
    if (marker === 0x00 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) { p += 2; continue; }
    if (marker === 0xd9) break;
    const len = (b[p + 2] << 8) | b[p + 3];
    if (len < 2) damaged('a part of it has no length');
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      if (SOF_NAMES[marker]) bad(`This JPEG picture is saved as ${SOF_NAMES[marker]} JPEG, which Rutba Office does not read here.`);
      if (p + 2 + len > b.length || len < 8) damaged('its header is cut short');
      const precision = b[p + 4];
      const height = (b[p + 5] << 8) | b[p + 6];
      const width = (b[p + 7] << 8) | b[p + 8];
      const count = b[p + 9];
      if (precision !== 8) bad(`This JPEG picture has ${precision} bits a sample; Rutba Office reads 8 here.`);
      if (!width || !height) damaged('it gives no size');
      if (count !== 1 && count !== 3 && count !== 4) damaged(`it says it has ${count} colour parts`);
      if (len < 8 + count * 3) damaged('its header is cut short');
      checkSize(width, height, limits, 'JPEG');
      return { at: p, marker, width, height, count, progressive: marker === 0xc2 };
    }
    p += 2 + len;
  }
  return damaged('it has no picture in it');
}

/** Size and kind, from the header only. */
export function jpegInfo(bytes, { limits } = {}) {
  const f = readFrame(asBytes(bytes), limits);
  return { format: 'jpeg', width: f.width, height: f.height, channels: f.count, progressive: f.progressive };
}

/** The colour profile a JPEG carries (its APP2 parts, in order), or null. */
export function jpegProfileParts(bytes) {
  const b = asBytes(bytes);
  const parts = [];
  if (!isJpeg(b)) return null;
  let p = 2;
  while (p + 4 <= b.length && b[p] === 0xff) {
    const marker = b[p + 1];
    if (marker === 0xda || marker === 0xd9) break;
    const len = (b[p + 2] << 8) | b[p + 3];
    if (len < 2 || p + 2 + len > b.length) break;
    if (marker === 0xe2 && len > 16 && String.fromCharCode(...b.subarray(p + 4, p + 15)) === 'ICC_PROFILE') parts.push(b.slice(p, p + 2 + len));
    p += 2 + len;
  }
  return parts.length ? parts : null;
}

/**
 * The colours a carried profile is for, as the profile names them ("RGB ",
 * "CMYK", "GRAY"), or null where the parts do not say. The name stands at
 * bytes 16 to 19 of the profile, which begins in the part numbered 1.
 */
export function jpegProfileSpace(parts) {
  const first = (parts || []).find((x) => x.length >= 38 && x[16] === 1);
  return first ? String.fromCharCode(...first.subarray(34, 38)) : null;
}

/** A JPEG with those APP2 parts put in after its first parts (JFIF, EXIF). */
export function jpegWithProfileParts(bytes, parts) {
  const b = asBytes(bytes);
  if (!parts?.length || !isJpeg(b)) return b;
  let p = 2;
  while (p + 4 <= b.length && b[p] === 0xff && (b[p + 1] === 0xe0 || b[p + 1] === 0xe1)) p += 2 + ((b[p + 2] << 8) | b[p + 3]);
  const extra = parts.reduce((n, x) => n + x.length, 0);
  const out = new Uint8Array(b.length + extra);
  out.set(b.subarray(0, p), 0);
  let o = p;
  for (const x of parts) { out.set(x, o); o += x.length; }
  out.set(b.subarray(p), o);
  return out;
}

/** A Huffman table as a file gives it, made ready to read codes with. */
function huffmanTable(counts, symbols) {
  // Codes of up to nine bits are answered from one look; longer ones bit by bit.
  const look = new Uint16Array(512);
  const maxcode = new Int32Array(18).fill(-1);
  const valptr = new Int32Array(17);
  const mincode = new Int32Array(17);
  let code = 0;
  let k = 0;
  for (let len = 1; len <= 16; len++) {
    valptr[len] = k;
    mincode[len] = code;
    for (let i = 0; i < counts[len - 1]; i++, k++, code++) {
      if (len <= 9) {
        const first = code << (9 - len);
        const n = 1 << (9 - len);
        for (let j = 0; j < n; j++) look[first + j] = (len << 8) | symbols[k];
      }
    }
    maxcode[len] = counts[len - 1] ? code - 1 : -1;
    if (code > (1 << len)) damaged('one of its code tables is not a code');
    code <<= 1;
  }
  maxcode[17] = 0x7fffffff;
  return { look, maxcode, valptr, mincode, symbols };
}

/**
 * A JPEG's pixels.
 *
 * @param {Uint8Array} bytes
 * @param {object} [opts]
 * @param {object} [opts.limits] the size it is held to
 * @param {number} [opts.fit] when given, the picture may come at a half, a
 *   quarter or an eighth of its size, never with its longer side under this
 * @returns {{ width, height, rgba: Uint8Array, fullWidth, fullHeight, channels }}
 */
export function decodeJpeg(bytes, { limits, fit = 0 } = {}) {
  const b = asBytes(bytes);
  const head = readFrame(b, limits);
  // How much smaller to read it: 8 samples a block is whole size.
  let n = 8;
  if (fit > 0) while (n > 1 && Math.max(head.width, head.height) * (n / 2) >= fit * 8) n /= 2;

  const quant = [null, null, null, null];
  const dcTables = [null, null, null, null];
  const acTables = [null, null, null, null];
  let frame = null;
  let restart = 0;
  let adobe = -1;
  let scans = 0;
  let finished = false;

  /* ── the bits of a scan ─────────────────────────────────────────────── */
  let pos = 0;
  let bitBuf = 0;
  let bitCnt = 0;
  let ended = false; // a marker or the end of the file was met while filling

  const fill = () => {
    while (bitCnt <= 24) {
      let byte = 0;
      if (!ended) {
        if (pos >= b.length) ended = true;
        else {
          byte = b[pos];
          if (byte === 0xff) {
            const next = pos + 1 < b.length ? b[pos + 1] : 0xd9;
            if (next === 0) pos += 2;
            else { ended = true; byte = 0; }
          } else pos++;
        }
      }
      bitBuf |= byte << (24 - bitCnt);
      bitCnt += 8;
      if (ended) unreal += 8;
    }
  };
  // Past the end of a scan the reader is fed zeros (`unreal` of the bits it
  // holds). A picture that uses any of them was cut short.
  let unreal = 0;
  let past = false;
  const take = (count) => {
    if (bitCnt < count) fill();
    const v = bitBuf >>> (32 - count);
    bitBuf <<= count;
    bitCnt -= count;
    if (unreal > bitCnt) past = true;
    return v;
  };
  const bit = () => {
    if (bitCnt < 1) fill();
    const v = bitBuf >>> 31;
    bitBuf <<= 1;
    bitCnt--;
    if (unreal > bitCnt) past = true;
    return v;
  };
  const symbol = (t) => {
    if (bitCnt < 16) fill();
    const e = t.look[bitBuf >>> 23];
    if (e) {
      const len = e >> 8;
      bitBuf <<= len;
      bitCnt -= len;
      if (unreal > bitCnt) past = true;
      return e & 0xff;
    }
    let code = bitBuf >>> 23;
    bitBuf <<= 9;
    bitCnt -= 9;
    if (unreal > bitCnt) past = true;
    for (let len = 10; len <= 16; len++) {
      code = (code << 1) | bit();
      if (t.maxcode[len] >= 0 && code <= t.maxcode[len] && code >= t.mincode[len]) return t.symbols[t.valptr[len] + code - t.mincode[len]];
    }
    return damaged('a code in it is not in its tables');
  };
  const extend = (s) => {
    const v = take(s);
    return v < (1 << (s - 1)) ? v - (1 << s) + 1 : v;
  };
  const startBits = (at) => { pos = at; bitBuf = 0; bitCnt = 0; ended = false; unreal = 0; past = false; };
  /** Leave the scan's bits: the place of the next marker. */
  const leaveBits = () => {
    // Whole bytes read ahead but not used are given back only when no marker stopped the reader.
    if (!ended) pos -= bitCnt >> 3;
    bitBuf = 0;
    bitCnt = 0;
    while (pos < b.length && !(b[pos] === 0xff && pos + 1 < b.length && b[pos + 1] !== 0 && b[pos + 1] !== 0xff)) {
      if (b[pos] === 0xff && pos + 1 < b.length && b[pos + 1] === 0xff) { pos++; continue; }
      pos++;
    }
  };

  /* ── a block's samples from its coefficients ────────────────────────── */
  const t = TABLES[n];
  const work = new Float32Array(64);
  const tmp = new Float64Array(64);
  /** Whole size: the eight samples of each line from its even and its odd coefficients, apart. */
  const whole = (coef, at, q, plane, stride, px, py) => {
    for (let u = 0; u < 8; u++) {
      const a0 = coef[at + u] * q[u];
      const c1 = coef[at + 8 + u];
      const c2 = coef[at + 16 + u];
      const c3 = coef[at + 24 + u];
      const c4 = coef[at + 32 + u];
      const c5 = coef[at + 40 + u];
      const c6 = coef[at + 48 + u];
      const c7 = coef[at + 56 + u];
      if ((c1 | c2 | c3 | c4 | c5 | c6 | c7) === 0) {
        tmp[u] = a0; tmp[8 + u] = a0; tmp[16 + u] = a0; tmp[24 + u] = a0;
        tmp[32 + u] = a0; tmp[40 + u] = a0; tmp[48 + u] = a0; tmp[56 + u] = a0;
        continue;
      }
      const a1 = c1 * q[8 + u];
      const a2 = c2 * q[16 + u];
      const a3 = c3 * q[24 + u];
      const a4 = c4 * q[32 + u] * Math.SQRT1_2;
      const a5 = c5 * q[40 + u];
      const a6 = c6 * q[48 + u];
      const a7 = c7 * q[56 + u];
      const p = a0 + a4;
      const qq = a0 - a4;
      const r = K2 * a2 + K6 * a6;
      const s = K6 * a2 - K2 * a6;
      const e0 = p + r;
      const e3 = p - r;
      const e1 = qq + s;
      const e2 = qq - s;
      const o0 = a1 * K1 + a3 * K3 + a5 * K5 + a7 * K7;
      const o1 = a1 * K3 - a3 * K7 - a5 * K1 - a7 * K5;
      const o2 = a1 * K5 - a3 * K1 + a5 * K7 + a7 * K3;
      const o3 = a1 * K7 - a3 * K5 + a5 * K3 - a7 * K1;
      tmp[u] = e0 + o0; tmp[56 + u] = e0 - o0;
      tmp[8 + u] = e1 + o1; tmp[48 + u] = e1 - o1;
      tmp[16 + u] = e2 + o2; tmp[40 + u] = e2 - o2;
      tmp[24 + u] = e3 + o3; tmp[32 + u] = e3 - o3;
    }
    for (let y = 0; y < 8; y++) {
      const i = y * 8;
      const row = (py + y) * stride + px;
      const a0 = tmp[i] * WEIGHT[0] + 128.5;
      const a1 = tmp[i + 1] * 0.5;
      const a2 = tmp[i + 2] * 0.5;
      const a3 = tmp[i + 3] * 0.5;
      const a4 = tmp[i + 4] * 0.5 * Math.SQRT1_2;
      const a5 = tmp[i + 5] * 0.5;
      const a6 = tmp[i + 6] * 0.5;
      const a7 = tmp[i + 7] * 0.5;
      const p = a0 + a4;
      const qq = a0 - a4;
      const r = K2 * a2 + K6 * a6;
      const s = K6 * a2 - K2 * a6;
      const e0 = p + r;
      const e3 = p - r;
      const e1 = qq + s;
      const e2 = qq - s;
      const o0 = a1 * K1 + a3 * K3 + a5 * K5 + a7 * K7;
      const o1 = a1 * K3 - a3 * K7 - a5 * K1 - a7 * K5;
      const o2 = a1 * K5 - a3 * K1 + a5 * K7 + a7 * K3;
      const o3 = a1 * K7 - a3 * K5 + a5 * K3 - a7 * K1;
      // The half added above and the fraction dropped here round each to the nearest whole number, a half
      // upwards, as libjpeg does. The clamped array then only holds it to 0..255: left to round by itself
      // it would round a second time, and every sample would lie half a level high.
      plane[row] = (e0 + o0) | 0; plane[row + 7] = (e0 - o0) | 0;
      plane[row + 1] = (e1 + o1) | 0; plane[row + 6] = (e1 - o1) | 0;
      plane[row + 2] = (e2 + o2) | 0; plane[row + 5] = (e2 - o2) | 0;
      plane[row + 3] = (e3 + o3) | 0; plane[row + 4] = (e3 - o3) | 0;
    }
  };
  const toSamples = (coef, at, c, px, py) => {
    const plane = c.plane;
    const stride = c.stride;
    if (n === 8) { whole(coef, at, c.qs, plane, stride, px, py); return; }
    const q = c.q;
    if (n === 1) {
      plane[py * stride + px] = ((coef[at] * q[0]) / 8 + 128.5) | 0;
      return;
    }
    // Columns first: each column of coefficients to n samples.
    for (let u = 0; u < n; u++) {
      for (let v = 0; v < n; v++) work[v] = coef[at + v * 8 + u] * q[v * 8 + u];
      for (let y = 0; y < n; y++) {
        let s = 0;
        for (let v = 0; v < n; v++) s += t[y * n + v] * work[v];
        tmp[y * n + u] = s;
      }
    }
    // Then rows.
    for (let y = 0; y < n; y++) {
      const row = (py + y) * stride + px;
      for (let x = 0; x < n; x++) {
        let s = 0;
        for (let u = 0; u < n; u++) s += t[x * n + u] * tmp[y * n + u];
        plane[row + x] = (s + 128.5) | 0;
      }
    }
  };

  /* ── one scan ────────────────────────────────────────────────────────── */
  const readScan = (parts, ss, se, ah, al) => {
    const progressive = frame.progressive;
    let eobrun = 0;
    const block = new Int16Array(64);
    for (const c of parts) c.pred = 0;

    const baseline = (c, coef, at) => {
      const s0 = symbol(c.dc);
      if (s0 > 11) damaged('a value in it is out of range');
      c.pred += s0 ? extend(s0) : 0;
      coef[at] = c.pred;
      let k = 1;
      while (k < 64) {
        const rs = symbol(c.ac);
        const s = rs & 15;
        const r = rs >> 4;
        if (s === 0) {
          if (r < 15) break;
          k += 16;
          continue;
        }
        k += r;
        if (k > 63) damaged('a block of it runs past its end');
        coef[at + ZIGZAG[k]] = extend(s);
        k++;
      }
    };
    const dcFirst = (c, coef, at) => {
      const s0 = symbol(c.dc);
      if (s0 > 11) damaged('a value in it is out of range');
      c.pred += s0 ? extend(s0) : 0;
      coef[at] = c.pred * (1 << al);
    };
    const dcRefine = (c, coef, at) => {
      if (bit()) coef[at] |= 1 << al;
    };
    const acFirst = (c, coef, at) => {
      if (eobrun > 0) { eobrun--; return; }
      let k = ss;
      while (k <= se) {
        const rs = symbol(c.ac);
        const s = rs & 15;
        const r = rs >> 4;
        if (s === 0) {
          if (r < 15) {
            eobrun = (1 << r) - 1 + (r ? take(r) : 0);
            break;
          }
          k += 16;
          continue;
        }
        k += r;
        if (k > 63) damaged('a block of it runs past its end');
        coef[at + ZIGZAG[k]] = extend(s) * (1 << al);
        k++;
      }
    };
    const acRefine = (c, coef, at) => {
      const p1 = 1 << al;
      const m1 = -1 << al;
      let k = ss;
      if (eobrun <= 0) {
        for (; k <= se; k++) {
          const rs = symbol(c.ac);
          let s = rs & 15;
          let r = rs >> 4;
          if (s) {
            if (s !== 1) damaged('a value in it is out of range');
            s = bit() ? p1 : m1;
          } else if (r !== 15) {
            eobrun = 1 << r;
            if (r) eobrun += take(r);
            break;
          }
          while (k <= se) {
            const z = at + ZIGZAG[k];
            if (coef[z] !== 0) {
              if (bit() && (coef[z] & p1) === 0) coef[z] += coef[z] >= 0 ? p1 : m1;
            } else if (--r < 0) break;
            k++;
          }
          if (s && k <= se) coef[at + ZIGZAG[k]] = s;
        }
      }
      if (eobrun > 0) {
        for (; k <= se; k++) {
          const z = at + ZIGZAG[k];
          if (coef[z] !== 0 && bit() && (coef[z] & p1) === 0) coef[z] += coef[z] >= 0 ? p1 : m1;
        }
        eobrun--;
      }
    };
    const one = !progressive ? baseline : ss === 0 ? (ah === 0 ? dcFirst : dcRefine) : (ah === 0 ? acFirst : acRefine);

    const doBlock = (c, row, col) => {
      if (progressive) {
        one(c, c.coefs, (row * c.blocksWide + col) * 64);
      } else {
        block.fill(0);
        one(c, block, 0);
        toSamples(block, 0, c, col * n, row * n);
      }
    };

    const single = parts.length === 1;
    const c0 = parts[0];
    const across = single ? c0.across : frame.mcusWide;
    const down = single ? c0.down : frame.mcusHigh;
    const total = across * down;
    let mcu = 0;
    let rst = 0;
    while (mcu < total) {
      const until = restart ? Math.min(total, mcu + restart) : total;
      for (; mcu < until; mcu++) {
        const my = (mcu / across) | 0;
        const mx = mcu - my * across;
        if (single) doBlock(c0, my, mx);
        else {
          for (const c of parts) {
            for (let v = 0; v < c.v; v++) for (let h = 0; h < c.h; h++) doBlock(c, my * c.v + v, mx * c.h + h);
          }
        }
      }
      if (mcu < total) {
        // A restart mark: the bits start again at a whole byte, the running values at nought.
        if (past) damaged('it ends before its pixels do');
        if (!ended) pos -= bitCnt >> 3;
        bitBuf = 0;
        bitCnt = 0;
        ended = false;
        unreal = 0;
        while (pos < b.length && b[pos] === 0xff && b[pos + 1] === 0xff) pos++;
        if (!(b[pos] === 0xff && b[pos + 1] === 0xd0 + (rst & 7))) damaged('a part of its pixels is missing');
        pos += 2;
        rst++;
        for (const c of parts) c.pred = 0;
        eobrun = 0;
      }
    }
    if (past) damaged('it ends before its pixels do');
  };

  /* ── the file's parts in order ───────────────────────────────────────── */
  let p = 2;
  while (!finished) {
    if (p + 2 > b.length) break;
    if (b[p] !== 0xff) { p++; continue; }
    const marker = b[p + 1];
    if (marker === 0xff) { p++; continue; }
    if (marker === 0x00 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) { p += 2; continue; }
    if (marker === 0xd9) break;
    if (p + 4 > b.length) break;
    const len = (b[p + 2] << 8) | b[p + 3];
    if (len < 2 || p + 2 + len > b.length) damaged('a part of it is cut short');
    const at = p + 4;
    const end = p + 2 + len;
    if (marker === 0xdb) {
      let q = at;
      while (q < end) {
        const wide = b[q] >> 4;
        const id = b[q] & 15;
        q++;
        if (id > 3 || wide > 1 || q + 64 * (wide + 1) > end) damaged('one of its tables is not right');
        const table = new Float32Array(64);
        for (let i = 0; i < 64; i++) {
          table[ZIGZAG[i]] = wide ? (b[q] << 8) | b[q + 1] : b[q];
          q += wide + 1;
        }
        quant[id] = table;
      }
    } else if (marker === 0xc4) {
      let q = at;
      while (q < end) {
        const cls = b[q] >> 4;
        const id = b[q] & 15;
        q++;
        if (cls > 1 || id > 3 || q + 16 > end) damaged('one of its tables is not right');
        const counts = b.subarray(q, q + 16);
        let total = 0;
        for (let i = 0; i < 16; i++) total += counts[i];
        q += 16;
        if (total > 256 || q + total > end) damaged('one of its tables is not right');
        const table = huffmanTable(counts, b.subarray(q, q + total));
        q += total;
        (cls ? acTables : dcTables)[id] = table;
      }
    } else if (marker === 0xdd) {
      if (len < 4) damaged('a part of it is cut short');
      restart = (b[at] << 8) | b[at + 1];
    } else if (marker === 0xee) {
      if (len >= 14 && String.fromCharCode(...b.subarray(at, at + 5)) === 'Adobe') adobe = b[at + 11];
    } else if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
      if (frame) damaged('it has two pictures in one');
      const count = head.count;
      const comps = [];
      let hmax = 1;
      let vmax = 1;
      for (let i = 0; i < count; i++) {
        const o = at + 6 + i * 3;
        const h = b[o + 1] >> 4;
        const v = b[o + 1] & 15;
        const tq = b[o + 2];
        if (h < 1 || h > 4 || v < 1 || v > 4 || tq > 3) damaged('its header is not right');
        comps.push({ id: b[o], h, v, tq });
        hmax = Math.max(hmax, h);
        vmax = Math.max(vmax, v);
      }
      const mcusWide = Math.ceil(head.width / (8 * hmax));
      const mcusHigh = Math.ceil(head.height / (8 * vmax));
      frame = { progressive: marker === 0xc2, comps, hmax, vmax, mcusWide, mcusHigh };
      for (const c of comps) {
        c.across = Math.ceil(Math.ceil((head.width * c.h) / hmax) / 8);
        c.down = Math.ceil(Math.ceil((head.height * c.v) / vmax) / 8);
        c.blocksWide = mcusWide * c.h;
        c.blocksHigh = mcusHigh * c.v;
        c.stride = c.blocksWide * n;
        c.plane = new Uint8ClampedArray(c.stride * c.blocksHigh * n).fill(128);
        c.coefs = frame.progressive ? new Int16Array(c.blocksWide * c.blocksHigh * 64) : null;
        c.seen = false;
      }
    } else if (marker === 0xda) {
      if (!frame) damaged('its pixels come before its header');
      if (++scans > MAX_SCANS) bad('This JPEG picture has more passes than Rutba Office reads.');
      const count = b[at];
      if (count < 1 || count > 4 || len < 6 + count * 2) damaged('a part of it is cut short');
      const parts = [];
      for (let i = 0; i < count; i++) {
        const id = b[at + 1 + i * 2];
        const tables = b[at + 2 + i * 2];
        const c = frame.comps.find((x) => x.id === id);
        if (!c || parts.includes(c)) damaged('its pixels name a colour part it does not have');
        c.dc = dcTables[tables >> 4];
        c.ac = acTables[tables & 15];
        parts.push(c);
      }
      const o = at + 1 + count * 2;
      const ss = b[o];
      const se = b[o + 1];
      const ah = b[o + 2] >> 4;
      const al = b[o + 2] & 15;
      if (frame.progressive) {
        if (ss > se || se > 63 || al > 13 || (ss === 0 && se !== 0) || (ss > 0 && count !== 1)) damaged('one of its passes is not right');
      }
      const needDc = !frame.progressive || (ss === 0 && ah === 0);
      const needAc = !frame.progressive || ss > 0;
      for (const c of parts) {
        if ((needDc && !c.dc) || (needAc && !c.ac)) damaged('its pixels use a table it does not have');
        c.q = quant[c.tq];
        if (!c.q) damaged('its pixels use a table it does not have');
        // For whole size: the table with the first dimension's weights in it.
        c.qs = Float64Array.from(c.q, (v, i) => v * WEIGHT[i >> 3]);
        c.seen = true;
      }
      startBits(end);
      readScan(parts, ss, se, ah, al);
      leaveBits();
      p = pos;
      continue;
    }
    p = end;
  }
  if (!frame || !frame.comps.every((c) => c.seen)) damaged('it ends before its pixels do');

  // A progressive picture's samples, once every pass is in.
  if (frame.progressive) {
    for (const c of frame.comps) {
      for (let row = 0; row < c.blocksHigh; row++) {
        for (let col = 0; col < c.blocksWide; col++) toSamples(c.coefs, (row * c.blocksWide + col) * 64, c, col * n, row * n);
      }
      c.coefs = null;
    }
  }

  /* ── colour ──────────────────────────────────────────────────────────── */
  const width = Math.ceil((head.width * n) / 8);
  const height = Math.ceil((head.height * n) / 8);
  const rgba = rgbaOf(width, height);
  const comps = frame.comps;
  const maps = comps.map((c) => {
    const xs = new Uint32Array(width);
    for (let x = 0; x < width; x++) xs[x] = Math.min(c.stride - 1, Math.floor((x * c.h) / frame.hmax));
    return xs;
  });
  const rowOf = (c, y) => Math.min(c.blocksHigh * n - 1, Math.floor((y * c.v) / frame.vmax)) * c.stride;
  /**
   * A part kept at half the width, half the height or both is enlarged
   * smoothly, a row of the picture at a time, as libjpeg does it (its
   * "fancy upsampling", a triangle filter). A sample stands at the middle
   * of the two or four pixels it was averaged from, so each pixel is three
   * parts the sample it lies in and one part the next one on its side, both
   * ways. At an edge of the picture the nearest sample is used again; what
   * the padded plane holds past the picture's own samples is never read.
   * Other samplings are read as they stand, each sample repeated.
   */
  const enlarger = (c) => {
    const wide = frame.hmax === 2 * c.h;
    const high = frame.vmax === 2 * c.v;
    if (!(wide || high) || !(wide || frame.hmax === c.h) || !(high || frame.vmax === c.v)) return null;
    // The samples that are the picture's own, by libjpeg's count.
    const cw = Math.max(1, Math.min(c.stride, Math.ceil((head.width * c.h * n) / (frame.hmax * 8))));
    const ch = Math.max(1, Math.min(c.blocksHigh * n, Math.ceil((head.height * c.v * n) / (frame.vmax * 8))));
    const plane = c.plane;
    const stride = c.stride;
    const row = new Uint8Array(width + 2);
    // Across: the samples that pixels of the picture lie in. The last of them has no neighbour beyond it.
    const cols = wide ? Math.min(cw, (width + 1) >> 1) : Math.min(cw, width);
    const fill = (y) => {
      // Down the picture: the row of samples this row lies in, and the one beside it on the nearer side.
      const near = Math.min(ch - 1, high ? y >> 1 : y) * stride;
      if (!high) {
        // Half the width: quarters, three parts of the sample a pixel lies in and one of its neighbour.
        let last = plane[near];
        let here = last;
        let x = 0;
        for (let j = 1; j < cols; j++, x += 2) {
          const next = plane[near + j];
          row[x] = (3 * here + last + 1) >> 2;
          row[x + 1] = (3 * here + next + 2) >> 2;
          last = here;
          here = next;
        }
        row[x] = (3 * here + last + 1) >> 2;
        row[x + 1] = here;
        return;
      }
      const far = (y & 1 ? Math.min(ch - 1, (y >> 1) + 1) : Math.max(0, Math.min(ch - 1, y >> 1) - 1)) * stride;
      if (!wide) {
        // Half the height: the same quarters, down the picture.
        const bias = y & 1 ? 2 : 1;
        for (let x = 0; x < cols; x++) row[x] = (3 * plane[near + x] + plane[far + x] + bias) >> 2;
        for (let x = cols; x < width; x++) row[x] = row[cols - 1];
        return;
      }
      // Both ways: sixteenths, nine parts, three, three and one.
      let last = 3 * plane[near] + plane[far];
      let here = last;
      let x = 0;
      for (let j = 1; j < cols; j++, x += 2) {
        const next = 3 * plane[near + j] + plane[far + j];
        row[x] = (3 * here + last + 8) >> 4;
        row[x + 1] = (3 * here + next + 7) >> 4;
        last = here;
        here = next;
      }
      row[x] = (3 * here + last + 8) >> 4;
      row[x + 1] = (4 * here + 7) >> 4;
    };
    return { row, fill };
  };
  const clamp = (v) => (v < 0 ? 0 : v > 255 ? 255 : v);
  const ids = comps.map((c) => c.id).join(',');
  if (comps.length === 1) {
    const c = comps[0];
    for (let y = 0, o = 0; y < height; y++) {
      const r = rowOf(c, y);
      for (let x = 0; x < width; x++, o += 4) {
        const v = c.plane[r + maps[0][x]];
        rgba[o] = v; rgba[o + 1] = v; rgba[o + 2] = v;
      }
    }
  } else {
    // Three parts are YCbCr unless the file says RGB; four are CMYK, or YCCK when it says so.
    const ycc = comps.length === 3 ? !(adobe === 0 || ids === '82,71,66') : adobe === 2;
    const four = comps.length === 4;
    // A part enlarged smoothly is read from its row, pixel for pixel; any other from its plane, by the map.
    const large = comps.map(enlarger);
    const straight = large.some(Boolean) ? Uint32Array.from({ length: width }, (_, x) => x) : null;
    const from = (i) => (large[i] ? large[i].row : comps[i].plane);
    const by = (i) => (large[i] ? straight : maps[i]);
    const at = (i, y) => {
      if (!large[i]) return rowOf(comps[i], y);
      large[i].fill(y);
      return 0;
    };
    const p0 = from(0);
    const p1 = from(1);
    const p2 = from(2);
    const p3 = four ? from(3) : null;
    const m0 = by(0);
    const m1 = by(1);
    const m2 = by(2);
    const m3 = four ? by(3) : null;
    const out = new Uint8ClampedArray(rgba.buffer);
    for (let y = 0, o = 0; y < height; y++) {
      const r0 = at(0, y);
      const r1 = at(1, y);
      const r2 = at(2, y);
      const r3 = four ? at(3, y) : 0;
      for (let x = 0; x < width; x++, o += 4) {
        let r = p0[r0 + m0[x]];
        let g = p1[r1 + m1[x]];
        let bl = p2[r2 + m2[x]];
        if (ycc) {
          const cb = g - 128;
          const cr = bl - 128;
          const yy = r;
          // Sixteen bits of fraction, a half added to round.
          r = yy + ((91881 * cr + 32768) >> 16);
          g = yy - ((22554 * cb + 46802 * cr + 32768) >> 16);
          bl = yy + ((116130 * cb + 32768) >> 16);
        }
        if (four) {
          // Adobe keeps its inks the other way up: 255 is no ink.
          const k = p3[r3 + m3[x]];
          r = (clamp(r) * k) / 255;
          g = (clamp(g) * k) / 255;
          bl = (clamp(bl) * k) / 255;
        }
        out[o] = r; out[o + 1] = g; out[o + 2] = bl;
      }
    }
  }
  return { width, height, rgba, fullWidth: head.width, fullHeight: head.height, channels: comps.length };
}

/* ── writing ───────────────────────────────────────────────────────────── */

const STD_LUMA = [16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56, 14, 17, 22, 29, 51, 87, 80, 62,
  18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113, 92, 49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99];
const STD_CHROMA = [17, 18, 24, 47, 99, 99, 99, 99, 18, 21, 26, 66, 99, 99, 99, 99, 24, 26, 56, 99, 99, 99, 99, 99, 47, 66, 99, 99, 99, 99, 99, 99,
  ...new Array(32).fill(99)];

/** The standard tables of the specification's annex K: how many codes of each length, and their symbols in order. */
export const STD_TABLES = Object.freeze({
  dcLuma: { counts: [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0], symbols: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] },
  dcChroma: { counts: [0, 3, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0], symbols: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] },
  acLuma: {
    counts: [0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 0x7d],
    symbols: [0x01, 0x02, 0x03, 0x00, 0x04, 0x11, 0x05, 0x12, 0x21, 0x31, 0x41, 0x06, 0x13, 0x51, 0x61, 0x07, 0x22, 0x71, 0x14, 0x32, 0x81, 0x91, 0xa1, 0x08,
      0x23, 0x42, 0xb1, 0xc1, 0x15, 0x52, 0xd1, 0xf0, 0x24, 0x33, 0x62, 0x72, 0x82, 0x09, 0x0a, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x25, 0x26, 0x27, 0x28,
      0x29, 0x2a, 0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58, 0x59,
      0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x83, 0x84, 0x85, 0x86, 0x87, 0x88, 0x89,
      0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5, 0xb6,
      0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda, 0xe1, 0xe2,
      0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf1, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9, 0xfa],
  },
  acChroma: {
    counts: [0, 2, 1, 2, 4, 4, 3, 4, 7, 5, 4, 4, 0, 1, 2, 0x77],
    symbols: [0x00, 0x01, 0x02, 0x03, 0x11, 0x04, 0x05, 0x21, 0x31, 0x06, 0x12, 0x41, 0x51, 0x07, 0x61, 0x71, 0x13, 0x22, 0x32, 0x81, 0x08, 0x14, 0x42, 0x91,
      0xa1, 0xb1, 0xc1, 0x09, 0x23, 0x33, 0x52, 0xf0, 0x15, 0x62, 0x72, 0xd1, 0x0a, 0x16, 0x24, 0x34, 0xe1, 0x25, 0xf1, 0x17, 0x18, 0x19, 0x1a, 0x26,
      0x27, 0x28, 0x29, 0x2a, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58,
      0x59, 0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x82, 0x83, 0x84, 0x85, 0x86, 0x87,
      0x88, 0x89, 0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4,
      0xb5, 0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda,
      0xe2, 0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9, 0xfa],
  },
});

/** symbol -> its code and length. */
function codesOf({ counts, symbols }) {
  const code = new Uint16Array(256);
  const size = new Uint8Array(256);
  let c = 0;
  let k = 0;
  for (let len = 1; len <= 16; len++) {
    for (let i = 0; i < counts[len - 1]; i++, k++, c++) {
      code[symbols[k]] = c;
      size[symbols[k]] = len;
    }
    c <<= 1;
  }
  return { code, size };
}

const quantFor = (base, quality) => {
  const q = Math.max(1, Math.min(100, Math.round(quality)));
  const scale = q < 50 ? 5000 / q : 200 - 2 * q;
  return base.map((v) => Math.max(1, Math.min(255, Math.floor((v * scale + 50) / 100))));
};

/**
 * Pixels as a baseline JPEG. A see-through picture is put on white: JPEG
 * has no see-through.
 *
 * @param {Uint8Array} rgba
 * @param {number} width
 * @param {number} height
 * @param {{ quality?: number }} [opts] 1 to 100, 85 when not given
 */
export function encodeJpeg(rgba, width, height, { quality = 85 } = {}) {
  if (!(width > 0 && height > 0 && width <= 65535 && height <= 65535)) bad(`A JPEG picture is at most 65535 pixels a side; this one is ${width} × ${height}.`);
  const half = quality < 90; // colour at half resolution each way
  const qLuma = quantFor(STD_LUMA, quality);
  const qChroma = quantFor(STD_CHROMA, quality);
  const dcL = codesOf(STD_TABLES.dcLuma);
  const dcC = codesOf(STD_TABLES.dcChroma);
  const acL = codesOf(STD_TABLES.acLuma);
  const acC = codesOf(STD_TABLES.acChroma);

  let out = new Uint8Array(Math.max(4096, Math.floor(width * height * 0.6) + 2048));
  let o = 0;
  const room = (more) => {
    if (o + more <= out.length) return;
    const bigger = new Uint8Array(Math.max(out.length * 2, o + more));
    bigger.set(out.subarray(0, o));
    out = bigger;
  };
  const put = (...v) => { room(v.length); for (const x of v) out[o++] = x; };
  const segment = (marker, body) => { put(0xff, marker, (body.length + 2) >> 8, (body.length + 2) & 255); room(body.length); out.set(body, o); o += body.length; };

  put(0xff, 0xd8);
  segment(0xe0, [0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0]);
  const dqt = (id, q) => segment(0xdb, [id, ...Array.from(ZIGZAG, (z) => q[z])]);
  dqt(0, qLuma);
  dqt(1, qChroma);
  segment(0xc0, [8, height >> 8, height & 255, width >> 8, width & 255, 3, 1, half ? 0x22 : 0x11, 0, 2, 0x11, 1, 3, 0x11, 1]);
  const dht = (id, tb) => segment(0xc4, [id, ...tb.counts, ...tb.symbols]);
  dht(0x00, STD_TABLES.dcLuma);
  dht(0x10, STD_TABLES.acLuma);
  dht(0x01, STD_TABLES.dcChroma);
  dht(0x11, STD_TABLES.acChroma);
  segment(0xda, [3, 1, 0x00, 2, 0x11, 3, 0x11, 0, 63, 0]);

  let acc = 0;
  let accBits = 0;
  const bits = (value, count) => {
    acc = (acc << count) | (value & ((1 << count) - 1));
    accBits += count;
    while (accBits >= 8) {
      const byte = (acc >>> (accBits - 8)) & 255;
      if (o + 2 > out.length) room(4096);
      out[o++] = byte;
      if (byte === 0xff) out[o++] = 0;
      accBits -= 8;
    }
    acc &= (1 << accBits) - 1;
  };

  const f = new Float64Array(64);
  const zz = new Int32Array(64);
  const scaleOf = (q) => Float64Array.from(ZIGZAG, (z) => (WEIGHT[z >> 3] * WEIGHT[z & 7]) / q[z]);
  const mulLuma = scaleOf(qLuma);
  const mulChroma = scaleOf(qChroma);
  /** One dimension forward, in place: eight samples at `at`, `step` apart. */
  const forward = (at, step) => {
    const x0 = f[at];
    const x1 = f[at + step];
    const x2 = f[at + 2 * step];
    const x3 = f[at + 3 * step];
    const x4 = f[at + 4 * step];
    const x5 = f[at + 5 * step];
    const x6 = f[at + 6 * step];
    const x7 = f[at + 7 * step];
    const s0 = x0 + x7;
    const s1 = x1 + x6;
    const s2 = x2 + x5;
    const s3 = x3 + x4;
    const d0 = x0 - x7;
    const d1 = x1 - x6;
    const d2 = x2 - x5;
    const d3 = x3 - x4;
    f[at] = s0 + s1 + s2 + s3;
    f[at + 4 * step] = Math.SQRT1_2 * (s0 - s1 - s2 + s3);
    f[at + 2 * step] = K2 * (s0 - s3) + K6 * (s1 - s2);
    f[at + 6 * step] = K6 * (s0 - s3) - K2 * (s1 - s2);
    f[at + step] = d0 * K1 + d1 * K3 + d2 * K5 + d3 * K7;
    f[at + 3 * step] = d0 * K3 - d1 * K7 - d2 * K1 - d3 * K5;
    f[at + 5 * step] = d0 * K5 - d1 * K1 + d2 * K7 + d3 * K3;
    f[at + 7 * step] = d0 * K7 - d1 * K5 + d2 * K3 - d3 * K1;
  };
  const writeBlock = (mul, dc, ac, pred) => {
    for (let y = 0; y < 64; y += 8) forward(y, 1);
    for (let u = 0; u < 8; u++) forward(u, 8);
    for (let i = 0; i < 64; i++) {
      const v = Math.round(f[ZIGZAG[i]] * mul[i]);
      zz[i] = i && (v > 1023 || v < -1023) ? (v > 0 ? 1023 : -1023) : v;
    }
    const diff = zz[0] - pred;
    let a = Math.abs(diff);
    let s = 0;
    while (a) { s++; a >>= 1; }
    bits(dc.code[s], dc.size[s]);
    if (s) bits(diff < 0 ? diff + (1 << s) - 1 : diff, s);
    let run = 0;
    let last = 63;
    while (last > 0 && zz[last] === 0) last--;
    for (let k = 1; k <= last; k++) {
      const v = zz[k];
      if (v === 0) { run++; continue; }
      while (run > 15) { bits(ac.code[0xf0], ac.size[0xf0]); run -= 16; }
      let m = Math.abs(v);
      let n = 0;
      while (m) { n++; m >>= 1; }
      const sym = (run << 4) | n;
      bits(ac.code[sym], ac.size[sym]);
      bits(v < 0 ? v + (1 << n) - 1 : v, n);
      run = 0;
    }
    if (last < 63) bits(ac.code[0], ac.size[0]);
    return zz[0];
  };

  // The three planes, on white where the picture is see-through.
  const step = half ? 16 : 8;
  const mw = Math.ceil(width / step);
  const mh = Math.ceil(height / step);
  const Y = new Float32Array(step * step);
  const Cb = new Float32Array(step * step);
  const Cr = new Float32Array(step * step);
  let pY = 0;
  let pCb = 0;
  let pCr = 0;
  for (let my = 0; my < mh; my++) {
    for (let mx = 0; mx < mw; mx++) {
      for (let y = 0; y < step; y++) {
        const sy = Math.min(height - 1, my * step + y);
        for (let x = 0; x < step; x++) {
          const sx = Math.min(width - 1, mx * step + x);
          const i = (sy * width + sx) * 4;
          let r = rgba[i];
          let g = rgba[i + 1];
          let bl = rgba[i + 2];
          if (rgba[i + 3] !== 255) {
            const al = rgba[i + 3] / 255;
            r = r * al + 255 * (1 - al);
            g = g * al + 255 * (1 - al);
            bl = bl * al + 255 * (1 - al);
          }
          const j = y * step + x;
          Y[j] = 0.299 * r + 0.587 * g + 0.114 * bl - 128;
          Cb[j] = -0.168736 * r - 0.331264 * g + 0.5 * bl;
          Cr[j] = 0.5 * r - 0.418688 * g - 0.081312 * bl;
        }
      }
      if (half) {
        for (let by = 0; by < 2; by++) {
          for (let bx = 0; bx < 2; bx++) {
            for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) f[y * 8 + x] = Y[(by * 8 + y) * 16 + bx * 8 + x];
            pY = writeBlock(mulLuma, dcL, acL, pY);
          }
        }
        for (const [plane, which] of [[Cb, 0], [Cr, 1]]) {
          for (let y = 0; y < 8; y++) {
            for (let x = 0; x < 8; x++) {
              const j = y * 2 * 16 + x * 2;
              f[y * 8 + x] = (plane[j] + plane[j + 1] + plane[j + 16] + plane[j + 17]) / 4;
            }
          }
          if (which === 0) pCb = writeBlock(mulChroma, dcC, acC, pCb);
          else pCr = writeBlock(mulChroma, dcC, acC, pCr);
        }
      } else {
        f.set(Y);
        pY = writeBlock(mulLuma, dcL, acL, pY);
        f.set(Cb);
        pCb = writeBlock(mulChroma, dcC, acC, pCb);
        f.set(Cr);
        pCr = writeBlock(mulChroma, dcC, acC, pCr);
      }
    }
  }
  if (accBits) bits(0x7f, 8 - accBits);
  put(0xff, 0xd9);
  return out.slice(0, o);
}
