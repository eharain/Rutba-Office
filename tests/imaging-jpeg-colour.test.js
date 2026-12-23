// Colour kept at half size in a JPEG (half the width, half the height, or
// both) is enlarged smoothly when the picture is read, as libjpeg enlarges
// it: a sample stands at the middle of the pixels it was averaged from, and
// a pixel is three parts the sample it lies in and one part the next one on
// its side. These tests hold the weights, where the samples stand, the edges
// of the picture, odd sizes, and how near a smooth picture comes back.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { decodeJpeg, encodeJpeg } from '../packages/imaging/src/codecs/jpeg.js';
import { shape, writeJpeg } from './jpeg-fixtures.js';

const ONES = new Array(64).fill(1);
const COS = Array.from({ length: 8 }, (_, x) => Array.from({ length: 8 }, (_, u) => Math.cos(((2 * x + 1) * u * Math.PI) / 16)));

/** A part's coefficients for the samples `sample(x, y)` gives over its whole plane, padding and all, by the specification's own sum. */
function coefficientsOf(c, sample) {
  const coefs = new Int16Array(c.blocksWide * c.blocksHigh * 64);
  const block = new Float64Array(64);
  for (let row = 0; row < c.blocksHigh; row++) {
    for (let col = 0; col < c.blocksWide; col++) {
      for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) block[y * 8 + x] = sample(col * 8 + x, row * 8 + y) - 128;
      const at = (row * c.blocksWide + col) * 64;
      for (let v = 0; v < 8; v++) {
        for (let u = 0; u < 8; u++) {
          let s = 0;
          for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) s += block[y * 8 + x] * COS[x][u] * COS[y][v];
          coefs[at + v * 8 + u] = Math.round((s * (u ? 1 : Math.SQRT1_2) * (v ? 1 : Math.SQRT1_2)) / 4);
        }
      }
    }
  }
  return coefs;
}

/**
 * A file of three parts kept as red, green and blue (no colour sums between
 * them and the pixels), each part's samples given by `samples[i](x, y)`.
 */
function fileOf(width, height, sampling, samples) {
  const frame = shape(width, height, sampling);
  return writeJpeg(frame, frame.comps.map((c, i) => coefficientsOf(c, samples[i])), { quant: ONES, adobe: 0 });
}

/**
 * What a pixel of a part kept at half size should be, from the part's own
 * samples: libjpeg's sums, written out sample by sample. `wide` and `high`
 * say which way it was halved; `cw` and `ch` are how many samples are the
 * picture's own.
 */
function enlarged(sample, cw, ch, wide, high, x, y) {
  const j = wide ? x >> 1 : x;
  const i = high ? y >> 1 : y;
  const beside = Math.max(0, Math.min(cw - 1, x & 1 ? j + 1 : j - 1));
  const under = Math.max(0, Math.min(ch - 1, y & 1 ? i + 1 : i - 1));
  if (wide && high) return (9 * sample(j, i) + 3 * sample(beside, i) + 3 * sample(j, under) + sample(beside, under) + (x & 1 ? 7 : 8)) >> 4;
  if (wide) return (3 * sample(j, i) + sample(beside, i) + (x & 1 ? 2 : 1)) >> 2;
  return (3 * sample(j, i) + sample(j, under) + (y & 1 ? 2 : 1)) >> 2;
}

const pixel = (d, x, y) => [...d.rgba.subarray((y * d.width + x) * 4, (y * d.width + x) * 4 + 3)];

test('colour at half size is enlarged by three parts and one, each sample at the middle of its pixels', () => {
  // Flat blocks come back exactly, so the sums can be held to the number. Green is four blocks, 40 and 200 over 120 and 16.
  const quarter = (x, y) => (y < 8 ? (x < 8 ? 40 : 200) : (x < 8 ? 120 : 16));
  const full = () => 77;

  // Half the width: a 32 by 16 picture, the green and blue parts 16 by 16.
  let d = decodeJpeg(fileOf(32, 16, [[2, 1], [1, 1], [1, 1]], [full, quarter, () => 9]));
  assert.deepEqual(pixel(d, 0, 0), [77, 40, 9]);
  assert.deepEqual(pixel(d, 14, 3), [77, 40, 9]);
  assert.deepEqual(pixel(d, 15, 3), [77, (3 * 40 + 200 + 2) >> 2, 9], 'the last pixel of a sample leans to the next sample');
  assert.deepEqual(pixel(d, 16, 3), [77, (3 * 200 + 40 + 1) >> 2, 9], 'the first pixel of a sample leans to the one before');
  assert.deepEqual(pixel(d, 17, 3), [77, 200, 9]);
  assert.deepEqual(pixel(d, 15, 7), [77, 80, 9], 'rows are not mixed when only the width was halved');
  assert.deepEqual(pixel(d, 15, 8), [77, (3 * 120 + 16 + 2) >> 2, 9]);

  // Half the height: 16 by 32.
  d = decodeJpeg(fileOf(16, 32, [[1, 2], [1, 1], [1, 1]], [full, quarter, () => 9]));
  assert.deepEqual(pixel(d, 3, 14), [77, 40, 9]);
  assert.deepEqual(pixel(d, 3, 15), [77, (3 * 40 + 120 + 2) >> 2, 9]);
  assert.deepEqual(pixel(d, 3, 16), [77, (3 * 120 + 40 + 1) >> 2, 9]);
  assert.deepEqual(pixel(d, 3, 17), [77, 120, 9]);
  assert.deepEqual(pixel(d, 7, 15), [77, 60, 9], 'columns are not mixed when only the height was halved');
  assert.deepEqual(pixel(d, 8, 15), [77, (3 * 200 + 16 + 2) >> 2, 9]);

  // Both: 32 by 32, in sixteenths.
  d = decodeJpeg(fileOf(32, 32, [[2, 2], [1, 1], [1, 1]], [full, quarter, () => 9]));
  assert.deepEqual(pixel(d, 0, 0), [77, 40, 9]);
  assert.deepEqual(pixel(d, 15, 3), [77, (12 * 40 + 4 * 200 + 7) >> 4, 9]);
  assert.deepEqual(pixel(d, 16, 3), [77, (12 * 200 + 4 * 40 + 8) >> 4, 9]);
  assert.deepEqual(pixel(d, 3, 15), [77, (12 * 40 + 4 * 120 + 8) >> 4, 9]);
  assert.deepEqual(pixel(d, 15, 15), [77, (9 * 40 + 3 * 200 + 3 * 120 + 16 + 7) >> 4, 9], 'nine, three, three and one where four samples meet');
  assert.deepEqual(pixel(d, 16, 16), [77, (9 * 16 + 3 * 120 + 3 * 200 + 40 + 8) >> 4, 9]);
  assert.deepEqual(pixel(d, 31, 31), [77, 16, 9]);
});

test('the edges of the picture and odd sizes: the nearest sample again, never the padding', () => {
  // Samples that change at every step, so a sample taken from the wrong place shows. Past the picture's own
  // samples the plane holds a value far from any of them, as a file may: none of it must reach a pixel.
  const SIZES = [[1, 1], [2, 3], [3, 2], [5, 7], [16, 16], [17, 13], [31, 9], [33, 17], [18, 34]];
  const KINDS = [['half the width', [2, 1]], ['half the height', [1, 2]], ['half each way', [2, 2]]];
  for (const [what, [h, v]] of KINDS) {
    const wide = h === 2;
    const high = v === 2;
    for (const [width, height] of SIZES) {
      const cw = wide ? Math.ceil(width / 2) : width;
      const ch = high ? Math.ceil(height / 2) : height;
      const own = (seed) => (x, y) => 30 + ((x * 37 + y * 53 + seed * 11) % 7) * 20;
      const padded = (seed) => (x, y) => (x < cw && y < ch ? own(seed)(x, y) : 250);
      const d = decodeJpeg(fileOf(width, height, [[h, v], [1, 1], [1, 1]], [() => 128, padded(1), padded(2)]));
      assert.equal(d.width, width);
      assert.equal(d.height, height);
      let worst = 0;
      let sum = 0;
      for (let y = 0; y < height; y++) {
        for (let x = 0; x < width; x++) {
          const got = pixel(d, x, y);
          for (const [part, seed] of [[1, 1], [2, 2]]) {
            const want = enlarged(own(seed), cw, ch, wide, high, x, y);
            const off = Math.abs(got[part] - want);
            sum += off;
            if (off > worst) worst = off;
          }
        }
      }
      // The samples come back within one of what was written (whole coefficients), so a pixel within two.
      // A sample from the wrong place, or from the padding, would be out by ten or more.
      assert.ok(worst <= 2, `${what}, ${width} by ${height}: a pixel is ${worst} from libjpeg's sum`);
      assert.ok(sum / (width * height * 2) < 0.75, `${what}, ${width} by ${height}: ${sum / (width * height * 2)} apart on average`);
    }
  }
});

test('a sampling that is not a half is read as it stands, each sample repeated', () => {
  // A quarter of the width: every sample covers four pixels.
  const d = decodeJpeg(fileOf(32, 8, [[4, 1], [1, 1], [1, 1]], [() => 128, (x) => (x < 4 ? 40 : 200), () => 9]));
  assert.deepEqual(pixel(d, 15, 0), [128, 40, 9]);
  assert.deepEqual(pixel(d, 16, 0), [128, 200, 9]);
});

/** How near two pictures are, in decibels: the higher the nearer. */
function nearness(a, b) {
  let sum = 0;
  let count = 0;
  for (let i = 0; i < a.length; i += 4) {
    for (let c = 0; c < 3; c++) { sum += (a[i + c] - b[i + c]) ** 2; count++; }
  }
  return 10 * Math.log10((255 * 255) / (sum / count));
}

test('a smooth picture with its colour at half size comes back near the picture', () => {
  // Colour that changes smoothly, as sky and skin do: where repeating each colour sample shows as steps.
  const width = 320;
  const height = 240;
  const colour = (x, y) => [128 + 100 * Math.sin(x / 19 + y / 31), 128 + 100 * Math.cos(y / 17 - x / 43), 128 + 100 * Math.sin((x + y) / 23)].map(Math.round);
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) rgba.set([...colour(x, y), 255], (y * width + x) * 4);
  }

  // Each kind of half by itself, in a file that loses nothing else (every coefficient kept whole): the colour
  // parts hold the mean of the two or four pixels a sample stands for. Measured 50.3, 50.3 and 50.5 dB, which is
  // about what whole numbers allow. With each sample repeated the same files gave 45.6, 44.2 and 42.4 dB.
  const parts = (x, y) => {
    const [r, g, b] = colour(Math.min(width - 1, x), Math.min(height - 1, y));
    return [0.299 * r + 0.587 * g + 0.114 * b, 128 - 0.168736 * r - 0.331264 * g + 0.5 * b, 128 + 0.5 * r - 0.418688 * g - 0.081312 * b];
  };
  for (const [what, h, v] of [['half the width', 2, 1], ['half the height', 1, 2], ['half each way', 2, 2]]) {
    const frame = shape(width, height, [[h, v], [1, 1], [1, 1]]);
    const mean = (k) => (x, y) => {
      let sum = 0;
      for (let dy = 0; dy < v; dy++) for (let dx = 0; dx < h; dx++) sum += parts(x * h + dx, y * v + dy)[k];
      return sum / (h * v);
    };
    const file = writeJpeg(frame, [coefficientsOf(frame.comps[0], (x, y) => parts(x, y)[0]), coefficientsOf(frame.comps[1], mean(1)), coefficientsOf(frame.comps[2], mean(2))], { quant: ONES });
    const db = nearness(rgba, decodeJpeg(file).rgba);
    assert.ok(db > 49.5, `${what}: ${db.toFixed(1)} dB`);
  }

  // And as the tools write a copy: quality 85, colour at half size each way. Measured 44.8 dB, where the same
  // picture written with its colour at whole size (quality 90) comes back at 47.1. With each sample repeated
  // it was 40.4 dB.
  const db = nearness(rgba, decodeJpeg(encodeJpeg(rgba, width, height, { quality: 85 })).rgba);
  assert.ok(db > 44, `${db.toFixed(1)} dB`);
});
