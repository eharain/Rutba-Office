// JPEG read and written without a window: what a photo's pixels are, at
// whole size and smaller, from a baseline file and from a progressive one,
// and a sentence, never a wait, for a file that is damaged or too large.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { decodeJpeg, encodeJpeg, jpegInfo, isJpeg, jpegProfileParts, jpegWithProfileParts, STD_TABLES } from '../packages/imaging/src/codecs/jpeg.js';
import { PictureError } from '../packages/imaging/src/codecs/bytes.js';
import { shape, coefficients, writeJpeg, slowBlock, numbers, ORDER } from './jpeg-fixtures.js';

const QUANT = Array.from({ length: 64 }, (_, i) => 1 + ((i * 3) % 5));

function picture(w, h) {
  const rgba = new Uint8Array(w * h * 4);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4;
      rgba[i] = 128 + 90 * Math.sin(x / 11);
      rgba[i + 1] = 128 + 90 * Math.cos(y / 13);
      rgba[i + 2] = 128 + 100 * Math.sin((x + y) / 14);
      rgba[i + 3] = 255;
    }
  }
  return rgba;
}

/** The mean and the worst difference of the colour of two pictures. */
function apart(a, b) {
  let sum = 0;
  let worst = 0;
  for (let i = 0; i < a.length; i += 4) {
    for (let c = 0; c < 3; c++) {
      const d = Math.abs(a[i + c] - b[i + c]);
      sum += d;
      if (d > worst) worst = d;
    }
  }
  return { mean: sum / ((a.length / 4) * 3), worst };
}

test('a block comes out as the specification sums it', () => {
  // One grey block of chosen coefficients, against the plain sum.
  const frame = shape(8, 8, [[1, 1]]);
  for (const seed of [1, 2, 3, 4, 5]) {
    const coefs = coefficients(frame, seed);
    const got = decodeJpeg(writeJpeg(frame, coefs, { quant: QUANT }));
    const want = slowBlock(coefs[0], 0, QUANT);
    for (let i = 0; i < 64; i++) {
      assert.ok(Math.abs(got.rgba[i * 4] - want[i]) <= 1, `seed ${seed}, sample ${i}: ${got.rgba[i * 4]} for ${want[i]}`);
      assert.equal(got.rgba[i * 4 + 3], 255);
    }
  }
});

test('a sample is the nearest whole number to the sum, at every size a picture is read at', () => {
  // Blocks of chosen coefficients against the plain sum: the same number, not one near it, and not higher on the whole.
  const frame = shape(8, 8, [[1, 1]]);
  let over = 0;
  let count = 0;
  for (let seed = 1; seed <= 40; seed++) {
    const coefs = coefficients(frame, seed);
    const got = decodeJpeg(writeJpeg(frame, coefs, { quant: QUANT }));
    for (let y = 0; y < 8; y++) {
      for (let x = 0; x < 8; x++) {
        let s = 0;
        for (let v = 0; v < 8; v++) {
          for (let u = 0; u < 8; u++) {
            s += (u ? 1 : Math.SQRT1_2) * (v ? 1 : Math.SQRT1_2) * coefs[0][v * 8 + u] * QUANT[v * 8 + u]
              * Math.cos(((2 * x + 1) * u * Math.PI) / 16) * Math.cos(((2 * y + 1) * v * Math.PI) / 16);
          }
        }
        const exact = s / 4 + 128;
        if (exact < 0.5 || exact > 254.5) continue;
        const read = got.rgba[(y * 8 + x) * 4];
        over += read - exact;
        count++;
        // A half goes upwards, as libjpeg rounds; a sum within a hair of a half may fall either way.
        if (Math.abs(exact - Math.floor(exact) - 0.5) > 1e-6) assert.equal(read, Math.floor(exact + 0.5), `seed ${seed}, ${x},${y}: ${read} for ${exact}`);
      }
    }
  }
  assert.ok(Math.abs(over / count) < 0.1, `the samples lie ${over / count} above the sums on the whole`);

  // A flat picture a quarter of a level above or below a whole number, read whole and at a half, a quarter and an eighth.
  const flat = shape(64, 64, [[1, 1]]);
  for (const [first, want] of [[2, 128], [6, 129], [-2, 128], [-6, 127]]) {
    const coefs = [new Int16Array(64 * 64)];
    for (let i = 0; i < 64; i++) coefs[0][i * 64] = first;
    const file = writeJpeg(flat, coefs, { quant: new Array(64).fill(1) });
    for (const fit of [0, 32, 16, 8]) {
      const d = decodeJpeg(file, fit ? { fit } : {});
      assert.equal(d.width, fit || 64);
      assert.ok(d.rgba.every((v, i) => (i % 4 === 3 ? v === 255 : v === want)), `${128 + first / 8} read at ${d.width} pixels is ${d.rgba[0]}`);
    }
  }
});

test('a picture written and read again is the picture', () => {
  for (const [w, h] of [[64, 48], [203, 131], [17, 9], [1, 1], [8, 33]]) {
    const rgba = picture(w, h);
    for (const quality of [60, 85, 95]) {
      const bytes = encodeJpeg(rgba, w, h, { quality });
      assert.ok(isJpeg(bytes));
      assert.deepEqual(jpegInfo(bytes), { format: 'jpeg', width: w, height: h, channels: 3, progressive: false });
      const back = decodeJpeg(bytes);
      assert.equal(back.width, w);
      assert.equal(back.height, h);
      const d = apart(rgba, back.rgba);
      assert.ok(d.mean < (quality < 90 ? 4 : 2), `${w} × ${h} at ${quality}: mean ${d.mean}`);
    }
  }
  // Better quality is a larger file and a closer picture.
  const rgba = picture(160, 120);
  const low = encodeJpeg(rgba, 160, 120, { quality: 30 });
  const high = encodeJpeg(rgba, 160, 120, { quality: 95 });
  assert.ok(high.length > low.length);
  assert.ok(apart(rgba, decodeJpeg(high).rgba).mean < apart(rgba, decodeJpeg(low).rgba).mean);
});

test('a see-through picture is written on white', () => {
  const rgba = new Uint8Array(16 * 16 * 4); // all clear
  const back = decodeJpeg(encodeJpeg(rgba, 16, 16));
  assert.ok(back.rgba[0] > 250 && back.rgba[1] > 250 && back.rgba[2] > 250);
});

test('the standard tables hold every code a block can need', () => {
  for (const name of ['acLuma', 'acChroma']) {
    const { counts, symbols } = STD_TABLES[name];
    assert.equal(counts.reduce((a, b) => a + b), 162);
    const have = new Set(symbols);
    assert.equal(have.size, 162);
    assert.ok(have.has(0x00) && have.has(0xf0));
    for (let run = 0; run < 16; run++) for (let size = 1; size <= 10; size++) assert.ok(have.has((run << 4) | size), `${name} ${run}/${size}`);
  }
  for (const name of ['dcLuma', 'dcChroma']) assert.equal(STD_TABLES[name].counts.reduce((a, b) => a + b), 12);
});

test('a progressive file gives the pixels of the same picture sent in one pass', () => {
  for (const [w, h, sampling] of [[37, 29, [[2, 2], [1, 1], [1, 1]]], [64, 16, [[1, 1], [1, 1], [1, 1]]], [50, 70, [[2, 1], [1, 1], [1, 1]]], [23, 41, [[1, 1]]], [40, 40, [[1, 2], [1, 1], [1, 1]]]]) {
    const frame = shape(w, h, sampling);
    for (const seed of [11, 12]) {
      const coefs = coefficients(frame, seed);
      const plain = decodeJpeg(writeJpeg(frame, coefs));
      const passes = writeJpeg(frame, coefs, { progressive: true });
      assert.equal(jpegInfo(passes).progressive, true);
      const got = decodeJpeg(passes);
      assert.equal(got.width, w);
      assert.equal(got.height, h);
      assert.deepEqual(Buffer.from(got.rgba), Buffer.from(plain.rgba), `${w} × ${h}, seed ${seed}`);
      // And with restart marks in both.
      for (const restart of [1, 3]) {
        assert.deepEqual(Buffer.from(decodeJpeg(writeJpeg(frame, coefs, { restart })).rgba), Buffer.from(plain.rgba));
        assert.deepEqual(Buffer.from(decodeJpeg(writeJpeg(frame, coefs, { progressive: true, restart })).rgba), Buffer.from(plain.rgba));
      }
    }
  }
});

test('colour is read as the file says it is kept', () => {
  // One block of flat colour: the first value of each part is all there is.
  const flat = (values, opts, sampling = values.map(() => [1, 1])) => {
    const frame = shape(8, 8, sampling);
    const coefs = values.map((v) => { const c = new Int16Array(64); c[0] = (v - 128) * 8; return c; });
    const d = decodeJpeg(writeJpeg(frame, coefs, { quant: new Array(64).fill(1), ...opts }));
    return [...d.rgba.slice(0, 3)];
  };
  assert.deepEqual(flat([200]), [200, 200, 200]);
  // YCbCr: grey when the colour parts are at their middle; red when Cr is high.
  assert.deepEqual(flat([90, 128, 128]), [90, 90, 90]);
  const red = flat([76, 85, 255]);
  assert.ok(red[0] > 250 && red[1] < 6 && red[2] < 6, String(red));
  // RGB when Adobe says there is no transform, or the parts are named R, G and B.
  assert.deepEqual(flat([10, 200, 30], { adobe: 0 }), [10, 200, 30]);
  assert.deepEqual(flat([10, 200, 30], { ids: [82, 71, 66] }), [10, 200, 30]);
  // Four inks, kept the other way up: no ink at all is white, full black is black.
  assert.deepEqual(flat([255, 255, 255, 255], { adobe: 0 }), [255, 255, 255]);
  assert.deepEqual(flat([255, 255, 255, 0], { adobe: 0 }), [0, 0, 0]);
  assert.deepEqual(flat([0, 255, 255, 255], { adobe: 0 }), [0, 255, 255]);
  // YCCK: the first three are turned to inks first.
  assert.deepEqual(flat([255, 128, 128, 255], { adobe: 2 }), [255, 255, 255]);
});

test('a picture can be read smaller than it is', () => {
  const w = 320;
  const h = 200;
  const rgba = picture(w, h);
  const bytes = encodeJpeg(rgba, w, h, { quality: 92 });
  const whole = decodeJpeg(bytes);
  for (const [fit, by] of [[1000, 1], [320, 1], [319, 1], [160, 2], [100, 2], [80, 4], [40, 8], [1, 8]]) {
    const small = decodeJpeg(bytes, { fit });
    assert.equal(small.width, Math.ceil(w / by), `fit ${fit}`);
    assert.equal(small.height, Math.ceil(h / by));
    assert.equal(small.fullWidth, w);
    assert.equal(small.fullHeight, h);
    // Each of its pixels is near the mean of the pixels it stands for.
    let worst = 0;
    for (let y = 0; y < small.height; y++) {
      for (let x = 0; x < small.width; x++) {
        for (let c = 0; c < 3; c++) {
          let sum = 0;
          let n = 0;
          for (let yy = y * by; yy < Math.min(h, (y + 1) * by); yy++) {
            for (let xx = x * by; xx < Math.min(w, (x + 1) * by); xx++) { sum += whole.rgba[(yy * w + xx) * 4 + c]; n++; }
          }
          worst = Math.max(worst, Math.abs(sum / n - small.rgba[(y * small.width + x) * 4 + c]));
        }
      }
    }
    assert.ok(worst <= 12, `fit ${fit}: ${worst} apart`);
  }
  // The same from a progressive file.
  const frame = shape(96, 80, [[2, 2], [1, 1], [1, 1]]);
  const coefs = coefficients(frame, 5);
  assert.deepEqual(
    Buffer.from(decodeJpeg(writeJpeg(frame, coefs, { progressive: true }), { fit: 40 }).rgba),
    Buffer.from(decodeJpeg(writeJpeg(frame, coefs), { fit: 40 }).rgba),
  );
});

test('a photograph from a camera application is read', () => {
  // The one JPEG the repository keeps: written by another program.
  const bytes = fs.readFileSync(new URL('../docs/media/video-thumbnail.jpg', import.meta.url));
  const info = jpegInfo(bytes);
  assert.equal(info.width, 1280);
  assert.equal(info.height, 720);
  const d = decodeJpeg(bytes);
  assert.equal(d.rgba.length, 1280 * 720 * 4);
  const seen = new Set();
  for (let i = 0; i < d.rgba.length; i += 4 * 997) seen.add((d.rgba[i] << 16) | (d.rgba[i + 1] << 8) | d.rgba[i + 2]);
  assert.ok(seen.size > 50, 'a picture, not one colour');
  // Written again and read again it is still that picture.
  const again = decodeJpeg(encodeJpeg(d.rgba, d.width, d.height, { quality: 90 }));
  assert.ok(apart(d.rgba, again.rgba).mean < 3);
});

test('a damaged file is refused in a sentence, and never waited on', () => {
  const frame = shape(48, 40, [[2, 2], [1, 1], [1, 1]]);
  const coefs = coefficients(frame, 3);
  const files = [writeJpeg(frame, coefs), writeJpeg(frame, coefs, { progressive: true }), writeJpeg(frame, coefs, { restart: 2 }), encodeJpeg(picture(48, 40), 48, 40)];
  const refused = (bytes, why) => {
    try {
      decodeJpeg(bytes);
    } catch (e) {
      assert.ok(e instanceof PictureError, `${why}: ${e?.stack || e}`);
      assert.match(e.message, /^This (is not a )?JPEG picture/);
      return true;
    }
    return false;
  };
  for (const file of files) {
    // Cut short anywhere: before the pixels end it is damaged, and says so.
    for (const keep of [2, 3, 10, 100, Math.floor(file.length / 2), file.length - 12]) {
      assert.ok(refused(file.subarray(0, keep), `cut at ${keep}`), `cut at ${keep} of ${file.length} was read as whole`);
    }
    // Any byte changed: read or refused, never an error of the program's own.
    const next = numbers(99);
    const started = Date.now();
    for (let i = 0; i < 400; i++) {
      const copy = file.slice();
      const n = 1 + Math.floor(next() * 3);
      for (let j = 0; j < n; j++) copy[Math.floor(next() * copy.length)] = Math.floor(next() * 256);
      refused(copy, `change ${i}`);
    }
    assert.ok(Date.now() - started < 20000);
  }
  assert.throws(() => decodeJpeg(new Uint8Array([1, 2, 3, 4])), /This is not a JPEG picture/);
  assert.throws(() => decodeJpeg(new Uint8Array([0xff, 0xd8, 0xff, 0xd9])), PictureError);
});

test('a picture too large is refused from its header, before anything is held', () => {
  const frame = shape(16, 16, [[1, 1]]);
  const file = writeJpeg(frame, coefficients(frame, 1));
  // The header's size written as 60000 × 60000.
  const at = file.findIndex((v, i) => v === 0xff && file[i + 1] === 0xc0);
  const huge = file.slice();
  huge.set([0xea, 0x60, 0xea, 0x60], at + 5);
  const started = Date.now();
  assert.throws(() => decodeJpeg(huge), (e) => e instanceof PictureError && /larger than/.test(e.message));
  assert.throws(() => jpegInfo(huge), PictureError);
  assert.ok(Date.now() - started < 500);
  // A limit of the caller's own is kept to.
  assert.throws(() => decodeJpeg(file, { limits: { pixels: 100 } }), PictureError);
});

test('kinds of JPEG that are not read are named', () => {
  const frame = shape(16, 16, [[1, 1]]);
  const file = writeJpeg(frame, coefficients(frame, 1));
  const at = file.findIndex((v, i) => v === 0xff && file[i + 1] === 0xc0);
  for (const [marker, word] of [[0xc9, /arithmetic/], [0xc3, /lossless/]]) {
    const other = file.slice();
    other[at + 1] = marker;
    assert.throws(() => decodeJpeg(other), (e) => e instanceof PictureError && word.test(e.message));
  }
  const deep = file.slice();
  deep[at + 4] = 12;
  assert.throws(() => decodeJpeg(deep), /12 bits a sample/);
});

test('a colour profile is carried from one JPEG to another', () => {
  const plain = encodeJpeg(picture(16, 16), 16, 16);
  assert.equal(jpegProfileParts(plain), null);
  const part = Uint8Array.from([0xff, 0xe2, 0, 20, ...Buffer.from('ICC_PROFILE\0'), 1, 1, 9, 8, 7, 6]);
  const carrying = jpegWithProfileParts(plain, [part]);
  assert.equal(carrying.length, plain.length + part.length);
  assert.deepEqual(jpegProfileParts(carrying).map((p) => [...p]), [[...part]]);
  // It stands after the file's first part, and the picture is unchanged.
  assert.equal(carrying[2], 0xff);
  assert.equal(carrying[3], 0xe0);
  assert.deepEqual(Buffer.from(decodeJpeg(carrying).rgba), Buffer.from(decodeJpeg(plain).rgba));
});

test('the order of a block is the specification\'s', () => {
  // A file with one value at each place in turn: the reader puts it where the specification does.
  const frame = shape(8, 8, [[1, 1]]);
  for (const k of [1, 2, 3, 9, 35, 62, 63]) {
    const coefs = [new Int16Array(64)];
    coefs[0][ORDER[k]] = 40;
    const got = decodeJpeg(writeJpeg(frame, coefs, { quant: QUANT }));
    const want = slowBlock(coefs[0], 0, QUANT);
    for (let i = 0; i < 64; i++) assert.ok(Math.abs(got.rgba[i * 4] - want[i]) <= 1, `place ${k}`);
  }
});
