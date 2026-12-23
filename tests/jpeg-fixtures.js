// JPEG files written for the tests from a set of coefficients, by a writer
// that shares nothing with the reader under test: the same coefficients as a
// baseline file and as a progressive one (several passes, runs of empty
// blocks, each value sent in parts) must come out as the same pixels.

/** The order a file gives a block's coefficients in, as the specification prints it. */
export const ORDER = [
  0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5,
  12, 19, 26, 33, 40, 48, 41, 34, 27, 20, 13, 6, 7, 14, 21, 28,
  35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51,
  58, 59, 52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
];

/** A small steady source of numbers, so that a failing test fails the same way twice. */
export function numbers(seed = 1) {
  let s = seed >>> 0;
  return () => {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0;
    return s / 4294967296;
  };
}

/** A code table holding every symbol: 100 codes of 8 bits, 100 of 9, 56 of 10. */
const COUNTS = [0, 0, 0, 0, 0, 0, 0, 100, 100, 56, 0, 0, 0, 0, 0, 0];
const SYMBOLS = Array.from({ length: 256 }, (_, i) => (i * 7 + 3) & 255); // every value once, in no order
const CODES = (() => {
  const code = new Array(256);
  const size = new Array(256);
  let c = 0;
  let k = 0;
  for (let len = 1; len <= 16; len++) {
    for (let i = 0; i < COUNTS[len - 1]; i++, k++, c++) { code[SYMBOLS[k]] = c; size[SYMBOLS[k]] = len; }
    c <<= 1;
  }
  return { code, size };
})();

const bitsOf = (v) => { let n = 0; while (v) { n++; v >>= 1; } return n; };

/**
 * The frame's shape: for each part how many blocks it has across and down,
 * its own and with the padding a file sent in whole units carries.
 */
export function shape(width, height, sampling) {
  const hmax = Math.max(...sampling.map((s) => s[0]));
  const vmax = Math.max(...sampling.map((s) => s[1]));
  const mcusWide = Math.ceil(width / (8 * hmax));
  const mcusHigh = Math.ceil(height / (8 * vmax));
  return {
    width, height, hmax, vmax, mcusWide, mcusHigh,
    comps: sampling.map(([h, v], i) => ({
      id: i + 1, h, v,
      across: Math.ceil(Math.ceil((width * h) / hmax) / 8),
      down: Math.ceil(Math.ceil((height * v) / vmax) / 8),
      blocksWide: mcusWide * h,
      blocksHigh: mcusHigh * v,
    })),
  };
}

/**
 * Coefficients for a picture of that shape, natural order, 64 a block:
 * busy blocks, empty ones in runs, long gaps inside a block. The padding
 * blocks carry a first value only, as a progressive file can send no more.
 */
export function coefficients(frame, seed = 7) {
  const next = numbers(seed);
  return frame.comps.map((c) => {
    const coefs = new Int16Array(c.blocksWide * c.blocksHigh * 64);
    for (let row = 0; row < c.blocksHigh; row++) {
      for (let col = 0; col < c.blocksWide; col++) {
        const at = (row * c.blocksWide + col) * 64;
        coefs[at] = Math.round((next() - 0.5) * 300);
        if (row >= c.down || col >= c.across) continue;
        const kind = next();
        if (kind < 0.3) continue; // nothing but the first value
        for (let k = 1; k < 64; k++) {
          const often = kind < 0.5 ? 0.04 : 0.5 / (1 + k / 6);
          if (next() < often) coefs[at + ORDER[k]] = Math.round((next() - 0.5) * (kind < 0.5 ? 9 : 90 / (1 + k / 10))) || 1;
        }
        if (next() < 0.2) coefs[at + ORDER[60]] = next() < 0.5 ? -3 : 2; // a late one after a long gap
      }
    }
    return coefs;
  });
}

function writer() {
  const out = [];
  let acc = 0;
  let n = 0;
  const bits = (value, count) => {
    for (let i = count - 1; i >= 0; i--) {
      acc = (acc << 1) | ((value >> i) & 1);
      if (++n === 8) {
        out.push(acc);
        if (acc === 0xff) out.push(0);
        acc = 0;
        n = 0;
      }
    }
  };
  return {
    out,
    bits,
    symbol: (s) => bits(CODES.code[s], CODES.size[s]),
    /** Up to a whole byte, with ones. */
    flush: () => { while (n) bits(1, 1); },
    bytes: (...v) => out.push(...v),
    segment: (marker, body) => out.push(0xff, marker, (body.length + 2) >> 8, (body.length + 2) & 255, ...body),
  };
}

const signed = (v, s) => (v < 0 ? v + (1 << s) - 1 : v);

/**
 * @param {object} frame from `shape`
 * @param {Int16Array[]} coefs from `coefficients`
 * @param {object} [opts]
 * @param {boolean} [opts.progressive]
 * @param {number} [opts.restart] units between restart marks, 0 for none
 * @param {number[]} [opts.quant] 64 values, natural order
 */
export function writeJpeg(frame, coefs, { progressive = false, restart = 0, quant = null, adobe = null, ids = null } = {}) {
  const w = writer();
  const q = quant || Array.from({ length: 64 }, (_, i) => 1 + ((i * 3) % 5));
  const comps = frame.comps.map((c, i) => ({ ...c, id: ids ? ids[i] : c.id, coefs: coefs[i] }));
  w.bytes(0xff, 0xd8);
  if (adobe !== null) w.segment(0xee, [0x41, 0x64, 0x6f, 0x62, 0x65, 0, 100, 0, 0, 0, 0, adobe]);
  w.segment(0xdb, [0, ...ORDER.map((z) => q[z])]);
  w.segment(progressive ? 0xc2 : 0xc0, [8, frame.height >> 8, frame.height & 255, frame.width >> 8, frame.width & 255, comps.length,
    ...comps.flatMap((c) => [c.id, (c.h << 4) | c.v, 0])]);
  w.segment(0xc4, [0x00, ...COUNTS, ...SYMBOLS, 0x10, ...COUNTS, ...SYMBOLS]);
  if (restart) w.segment(0xdd, [restart >> 8, restart & 255]);

  const scan = (parts, ss, se, ah, al) => {
    w.segment(0xda, [parts.length, ...parts.flatMap((c) => [c.id, 0x00]), ss, se, (ah << 4) | al]);
    let eobrun = 0;
    let held = []; // the correcting bits waiting behind a run of ended blocks
    const pred = new Map(parts.map((c) => [c, 0]));
    const endRun = () => {
      if (eobrun > 0) {
        const nb = bitsOf(eobrun) - 1;
        w.symbol(nb << 4);
        if (nb) w.bits(eobrun & ((1 << nb) - 1), nb);
        eobrun = 0;
      }
      for (const b of held) w.bits(b, 1);
      held = [];
    };
    const block = (c, row, col) => {
      const at = (row * c.blocksWide + col) * 64;
      const co = c.coefs;
      if (!progressive || (ss === 0 && ah === 0)) {
        const v = progressive ? co[at] >> al : co[at];
        const diff = v - pred.get(c);
        pred.set(c, v);
        const s = bitsOf(Math.abs(diff));
        w.symbol(s);
        if (s) w.bits(signed(diff, s), s);
        if (progressive) return;
      } else if (ss === 0) {
        w.bits((co[at] >> al) & 1, 1);
        return;
      }
      const from = progressive ? ss : 1;
      const to = progressive ? se : 63;
      if (progressive && ah > 0) {
        // Each value's next bit: a new value is sent as one; one already there is corrected.
        const mags = [];
        let last = -1;
        for (let k = from; k <= to; k++) {
          mags[k] = Math.abs(co[at + ORDER[k]]) >> al;
          if (mags[k] === 1) last = k;
        }
        let r = 0;
        let mine = [];
        for (let k = from; k <= to; k++) {
          const m = mags[k];
          if (m === 0) { r++; continue; }
          while (r > 15 && k <= last) {
            endRun();
            w.symbol(0xf0);
            r -= 16;
            for (const b of mine) w.bits(b, 1);
            mine = [];
          }
          if (m > 1) { mine.push(m & 1); continue; }
          endRun();
          w.symbol((r << 4) | 1);
          w.bits(co[at + ORDER[k]] < 0 ? 0 : 1, 1);
          for (const b of mine) w.bits(b, 1);
          mine = [];
          r = 0;
        }
        if (r > 0 || mine.length) {
          eobrun++;
          held.push(...mine);
          if (eobrun === 0x7fff) endRun();
        }
        return;
      }
      let r = 0;
      for (let k = from; k <= to; k++) {
        const raw = co[at + ORDER[k]];
        const m = progressive ? Math.abs(raw) >> al : Math.abs(raw);
        if (m === 0) { r++; continue; }
        endRun();
        while (r > 15) { w.symbol(0xf0); r -= 16; }
        const s = bitsOf(m);
        w.symbol((r << 4) | s);
        w.bits(signed(raw < 0 ? -m : m, s), s);
        r = 0;
      }
      if (r > 0) {
        if (progressive) { eobrun++; if (eobrun === 0x7fff) endRun(); } else w.symbol(0x00);
      }
    };
    const single = parts.length === 1;
    const across = single ? parts[0].across : frame.mcusWide;
    const down = single ? parts[0].down : frame.mcusHigh;
    const total = across * down;
    for (let unit = 0, mark = 0; unit < total; unit++) {
      if (restart && unit && unit % restart === 0) {
        endRun();
        w.flush();
        w.bytes(0xff, 0xd0 + (mark++ & 7));
        for (const c of parts) pred.set(c, 0);
      }
      const my = Math.floor(unit / across);
      const mx = unit - my * across;
      if (single) block(parts[0], my, mx);
      else for (const c of parts) for (let v = 0; v < c.v; v++) for (let h = 0; h < c.h; h++) block(c, my * c.v + v, mx * c.h + h);
    }
    endRun();
    w.flush();
  };

  if (!progressive) scan(comps, 0, 63, 0, 0);
  else {
    const [y, ...colour] = comps;
    scan(comps, 0, 0, 0, 1);
    scan([y], 1, 5, 0, 2);
    for (const c of colour) scan([c], 1, 63, 0, 1);
    scan([y], 6, 63, 0, 2);
    scan([y], 1, 63, 2, 1);
    scan(comps, 0, 0, 1, 0);
    for (const c of colour) scan([c], 1, 63, 1, 0);
    scan([y], 1, 63, 1, 0);
  }
  w.bytes(0xff, 0xd9);
  return Uint8Array.from(w.out);
}

/** The samples of one block by the specification's own sum, slowly. */
export function slowBlock(coefs, at, q) {
  const out = new Float64Array(64);
  for (let y = 0; y < 8; y++) {
    for (let x = 0; x < 8; x++) {
      let s = 0;
      for (let v = 0; v < 8; v++) {
        for (let u = 0; u < 8; u++) {
          s += (u ? 1 : Math.SQRT1_2) * (v ? 1 : Math.SQRT1_2) * coefs[at + v * 8 + u] * q[v * 8 + u]
            * Math.cos(((2 * x + 1) * u * Math.PI) / 16) * Math.cos(((2 * y + 1) * v * Math.PI) / 16);
        }
      }
      out[y * 8 + x] = Math.max(0, Math.min(255, Math.round(s / 4 + 128)));
    }
  }
  return out;
}
