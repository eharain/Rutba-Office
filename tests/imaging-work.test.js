// Pictures worked away from the asking thread (packages/imaging/src/work):
// the facts of a file from its start, a changed copy as a new file, a small
// copy of its pixels, and the threads that do them.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

import { describe, describeMany, make, thumb, resample, targetSize, formatForName, WORK_LIMITS } from '../packages/imaging/src/work/jobs.js';
import { createPictureHost, defaultThreads } from '@rutba/imaging/work';
import { encodeJpeg, decodeJpeg, jpegInfo, jpegProfileParts, jpegProfileSpace, jpegWithProfileParts } from '../packages/imaging/src/codecs/jpeg.js';
import { encodePng, decodePng } from '@rutba/imaging/png';
import { decodePicture } from '@rutba/imaging/decode';
import { readMetadata, jpegWithExif, exifBlockOf } from '@rutba/imaging/exif';
import { cameraBlock, THUMB, plainTiff, tiffBlock } from './exif-fixtures.js';
import { shape, coefficients, writeJpeg } from './jpeg-fixtures.js';

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-work-'));
test.after(() => fs.rmSync(dir, { recursive: true, force: true }));
const put = (name, bytes) => {
  const file = path.join(dir, name);
  fs.writeFileSync(file, bytes);
  return file;
};
let made = 0;
const fresh = (ext) => path.join(dir, `made-${++made}${ext}`);

/** A picture in four flat quarters: red, green over blue, white. */
const QUARTERS = [[220, 30, 30], [30, 200, 30], [30, 30, 220], [240, 240, 240]];
function quarters(width, height) {
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const c = QUARTERS[(y < height / 2 ? 0 : 2) + (x < width / 2 ? 0 : 1)];
      rgba.set([c[0], c[1], c[2], 255], (y * width + x) * 4);
    }
  }
  return rgba;
}
/** Which quarter's colour a pixel is nearest. */
function quarterAt(pic, x, y) {
  const p = (y * pic.width + x) * 4;
  let best = 0;
  let least = Infinity;
  QUARTERS.forEach((c, i) => {
    const d = Math.abs(pic.rgba[p] - c[0]) + Math.abs(pic.rgba[p + 1] - c[1]) + Math.abs(pic.rgba[p + 2] - c[2]);
    if (d < least) [least, best] = [d, i];
  });
  return best;
}
const has = (bytes, part) => Buffer.from(bytes).includes(Buffer.from(part));

/** A photo taken with the camera on its side: stored 64 by 48, to be shown turned a quarter clockwise, with a place and a small picture in its details. */
const sidePhoto = () => jpegWithExif(encodeJpeg(quarters(64, 48), 64, 48, { quality: 92 }), cameraBlock());

test('the facts of a photo come from the start of its file, upright, with its own date', () => {
  const file = put('side.jpg', sidePhoto());
  const d = describe({ file });
  assert.equal(d.format, 'jpeg');
  assert.deepEqual([d.width, d.height], [48, 64]);
  assert.equal(d.taken, '2026-10-27T09:15:00');
  assert.equal(d.takenFrom, 'picture');
  assert.equal(d.orientation, 6);
  assert.equal(d.place, true);
  assert.equal(d.bytes, fs.statSync(file).size);
});

test('a picture with no date of its own goes by its file, and one whose size lies past a long block is still measured', () => {
  const png = put('plain.png', encodePng(quarters(10, 6), 10, 6));
  const when = new Date(2025, 2, 4, 5, 6, 7);
  fs.utimesSync(png, when, when);
  const d = describe({ file: png });
  assert.deepEqual([d.format, d.width, d.height, d.takenFrom, d.place], ['png', 10, 6, 'file', false]);
  assert.equal(d.taken, '2025-03-04T05:06:07');

  // Six blocks of 60,000 bytes before the size: further in than the part of the file that is read first.
  const jpeg = encodeJpeg(quarters(40, 24), 40, 24);
  const block = new Uint8Array(60004);
  block.set([0xff, 0xec, 0xea, 0x62]);
  const long = Buffer.concat([jpeg.subarray(0, 2), ...Array(6).fill(block), jpeg.subarray(2)]);
  const far = describe({ file: put('far.jpg', long) });
  assert.deepEqual([far.width, far.height], [40, 24]);

  const tiff = describe({ file: put('plain.tif', plainTiff(4, 3)) });
  assert.deepEqual([tiff.format, tiff.width, tiff.height], ['tiff', 4, 3]);
});

test('several are described at once, a damaged one refused by itself', () => {
  const good = put('good.png', encodePng(quarters(4, 4), 4, 4));
  const text = put('words.jpg', Buffer.from('these are words, not a picture'));
  const out = describeMany({ files: [good, text, path.join(dir, 'absent.png')] });
  assert.equal(out[0].width, 4);
  assert.match(out[1].error, /not a picture/);
  assert.equal(out[2].error, 'There is no such file.');
});

test('a copy of a photo taken on its side stands upright, and carries no details unless asked', () => {
  const from = put('side-2.jpg', sidePhoto());
  const before = fs.readFileSync(from);
  for (const details of ['none', 'camera', 'all']) {
    const to = fresh('.jpg');
    const out = make({ from, to, details, quality: 92 });
    assert.deepEqual([out.format, out.width, out.height], ['jpeg', 48, 64], details);
    assert.deepEqual(out.from, { format: 'jpeg', width: 48, height: 64 });
    assert.deepEqual(out.had, { camera: true, place: true });
    const bytes = fs.readFileSync(to);
    const pic = decodeJpeg(bytes);
    assert.deepEqual([pic.width, pic.height], [48, 64]);
    // A quarter turn clockwise: the stored top left is the upright top right.
    assert.deepEqual([quarterAt(pic, 40, 8), quarterAt(pic, 40, 56), quarterAt(pic, 8, 8), quarterAt(pic, 8, 56)], [0, 1, 2, 3], details);
    const exif = readMetadata(bytes).exif;
    // The small picture inside the details showed the photo as it was: it is never carried.
    assert.equal(has(bytes, THUMB), false, details);
    if (details === 'none') {
      assert.deepEqual(out.kept, { camera: false, place: false });
      assert.equal(exifBlockOf(bytes), null);
      assert.equal(has(bytes, 'Test Phone 7'), false);
    } else {
      assert.equal(exif.model, 'Test Phone 7');
      // The pixels are upright now, so the details must not ask for another turn.
      assert.ok(!exif.orientation || exif.orientation === 1);
      assert.deepEqual(out.kept, { camera: true, place: details === 'all' });
      assert.equal(exif.latitude != null, details === 'all');
      assert.equal(describe({ file: to }).place, details === 'all');
    }
  }
  assert.ok(before.equals(fs.readFileSync(from)), 'the original is as it was');
});

/** A colour profile's two parts as a JPEG carries them: a header naming the colours it is for, then the rest. */
function profileParts(space) {
  const profile = new Uint8Array(160);
  profile.set(Buffer.from('mntr'), 12);
  profile.set(Buffer.from(space), 16);
  profile.set(Buffer.from('XYZ acsp'), 20 + 12);
  for (let i = 128; i < 160; i++) profile[i] = i;
  const part = (n, data) => Uint8Array.from([0xff, 0xe2, 0, 16 + data.length, ...Buffer.from('ICC_PROFILE\0'), n, 2, ...data]);
  // The second part first, as a file may hold them.
  return [part(2, profile.subarray(100)), part(1, profile.subarray(0, 100))];
}

test('a colour profile goes with a copy only when it is for the colours the copy is written in', async () => {
  // Red, green and blue: the profile is true of the copy, and goes with it whole.
  const rgbParts = profileParts('RGB ');
  assert.equal(jpegProfileSpace(rgbParts), 'RGB ');
  const rgb = put('profile-rgb.jpg', jpegWithProfileParts(encodeJpeg(quarters(64, 48), 64, 48, { quality: 92 }), rgbParts));
  const rgbCopy = fresh('.jpg');
  await make({ from: rgb, to: rgbCopy, size: { width: 32, height: 24 } });
  const carried = jpegProfileParts(fs.readFileSync(rgbCopy));
  assert.deepEqual(carried.map((x) => [...x]), rgbParts.map((x) => [...x]));

  // Four inks: the copy is written in three colours, so the profile for four is left behind.
  const inks = shape(64, 48, [[1, 1], [1, 1], [1, 1], [1, 1]]);
  for (const adobe of [0, 2]) {
    const cmykParts = profileParts('CMYK');
    assert.equal(jpegProfileSpace(cmykParts), 'CMYK');
    const source = jpegWithProfileParts(writeJpeg(inks, coefficients(inks, 4), { adobe }), cmykParts);
    assert.equal(jpegInfo(source).channels, 4);
    assert.ok(jpegProfileParts(source), 'the photo itself carries its profile');
    const cmyk = put(`profile-cmyk-${adobe}.jpg`, source);
    const cmykCopy = fresh('.jpg');
    await make({ from: cmyk, to: cmykCopy });
    const copy = fs.readFileSync(cmykCopy);
    assert.equal(jpegInfo(copy).channels, 3, 'the copy is in three colours');
    assert.equal(jpegProfileParts(copy), null, 'and carries no profile for four inks');
    assert.equal(has(copy, 'ICC_PROFILE'), false);
  }

  // Grey: the same, since the copy holds three colours and not one.
  const one = shape(64, 48, [[1, 1]]);
  const greyParts = profileParts('GRAY');
  assert.equal(jpegProfileSpace(greyParts), 'GRAY');
  const grey = put('profile-grey.jpg', jpegWithProfileParts(writeJpeg(one, coefficients(one, 6)), greyParts));
  assert.equal(jpegInfo(fs.readFileSync(grey)).channels, 1);
  const greyCopy = fresh('.jpg');
  await make({ from: grey, to: greyCopy });
  assert.equal(jpegInfo(fs.readFileSync(greyCopy)).channels, 3);
  assert.equal(jpegProfileParts(fs.readFileSync(greyCopy)), null);

  // Parts that do not say what they are for (too short to hold a header) are not carried either.
  const short = put('profile-short.jpg', jpegWithProfileParts(encodeJpeg(quarters(16, 16), 16, 16), [Uint8Array.from([0xff, 0xe2, 0, 20, ...Buffer.from('ICC_PROFILE\0'), 1, 1, 9, 8, 7, 6])]));
  const shortCopy = fresh('.jpg');
  await make({ from: short, to: shortCopy });
  assert.equal(jpegProfileParts(fs.readFileSync(shortCopy)), null);
});

test('the name of the program that wrote a plain TIFF is not camera details; a date or a person is', () => {
  // The fixture is as a simple TIFF writer makes it: its only words are the program's name.
  const plain = plainTiff(4, 3);
  assert.equal(readMetadata(plain).exif.software > '', true);
  for (const ext of ['.tif', '.jpg', '.png']) {
    for (const details of ['none', 'camera', 'all']) {
      const out = make({ from: put('plain-details.tif', plain), to: fresh(ext), details });
      assert.deepEqual(out.had, { camera: false, place: false }, `${ext}, ${details}`);
      assert.deepEqual(out.kept, { camera: false, place: false }, `${ext}, ${details}`);
    }
  }
  // The same file with that entry as the person who made it (Artist), then as the day (DateTime).
  const dv = new DataView(plain.buffer, plain.byteOffset, plain.byteLength);
  const dirAt = dv.getUint32(4, true);
  const count = dv.getUint16(dirAt, true);
  let entry = -1;
  for (let i = 0; i < count; i++) if (dv.getUint16(dirAt + 2 + i * 12, true) === 0x0131) entry = dirAt + 2 + i * 12;
  assert.ok(entry > 0);
  for (const [tag, name] of [[0x013b, 'artist'], [0x0132, 'dateTime']]) {
    const named = Uint8Array.from(plain);
    new DataView(named.buffer).setUint16(entry, tag, true);
    assert.ok(readMetadata(named).exif[name], name);
    const from = put(`plain-${name}.tif`, named);
    assert.equal(make({ from, to: fresh('.jpg'), details: 'none' }).had.camera, true, name);
    assert.equal(make({ from, to: fresh('.tif'), details: 'camera' }).had.camera, true, name);
  }
});

test('a format that holds no details says none were kept', () => {
  const from = put('side-3.jpg', sidePhoto());
  const out = make({ from, to: fresh('.bmp'), details: 'all' });
  assert.deepEqual(out.kept, { camera: false, place: false });
  assert.deepEqual(out.had, { camera: true, place: true });
});

test('crop, turn and size, in that order, to each format written', () => {
  const src = quarters(40, 20);
  const from = put('four.png', encodePng(src, 40, 20));
  // The right half: green over white.
  const crop = make({ from, to: fresh('.png'), crop: { x: 20, y: 0, width: 20, height: 20 } });
  assert.deepEqual([crop.width, crop.height], [20, 20]);
  const cropped = decodePng(new Uint8Array(fs.readFileSync(path.join(dir, `made-${made}.png`))));
  assert.deepEqual([quarterAt(cropped, 2, 2), quarterAt(cropped, 2, 18)], [1, 3]);

  for (const [turn, corners] of [[90, [2, 0, 3, 1]], [180, [3, 2, 1, 0]], [270, [1, 3, 0, 2]]]) {
    const to = fresh('.png');
    const out = make({ from, to, turn });
    const pic = decodePng(new Uint8Array(fs.readFileSync(to)));
    assert.deepEqual([out.width, out.height], turn === 180 ? [40, 20] : [20, 40]);
    const w = pic.width - 1;
    const h = pic.height - 1;
    assert.deepEqual([quarterAt(pic, 1, 1), quarterAt(pic, w - 1, 1), quarterAt(pic, 1, h - 1), quarterAt(pic, w - 1, h - 1)], corners, `turned ${turn}`);
  }

  for (const ext of ['.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp']) {
    const to = fresh(ext);
    const out = make({ from, to, size: { width: 20 } });
    assert.deepEqual([out.width, out.height], [20, 10], ext);
    const bytes = new Uint8Array(fs.readFileSync(to));
    const read = out.format === 'jpeg' ? decodeJpeg(bytes) : decodePicture(bytes, to);
    assert.deepEqual([read.width, read.height], [20, 10], ext);
    assert.deepEqual([quarterAt(read, 3, 2), quarterAt(read, 16, 2), quarterAt(read, 3, 8), quarterAt(read, 16, 8)], [0, 1, 2, 3], ext);
  }

  const both = make({ from, to: fresh('.png'), crop: { x: 0, y: 0, width: 20, height: 10 }, turn: 90, size: { width: 30, height: 60 } });
  assert.deepEqual([both.width, both.height], [30, 60]);
  assert.throws(() => make({ from, to: fresh('.png'), crop: { x: 30, y: 0, width: 20, height: 10 } }), /does not lie inside the picture, which is 40 by 20 pixels/);
  assert.throws(() => make({ from, to: fresh('.png'), turn: 45 }), /90, 180 or 270/);
  assert.throws(() => make({ from, to: fresh('.webp') }), /JPEG, PNG, TIFF or BMP/);
  assert.throws(() => make({ from, to: fresh('.png'), size: { width: 9000, height: 9000 } }), /larger than the 64 megapixels/);
});

test('a set brought inside a size: a larger photo is read small, a smaller one is left at its size', () => {
  const frame = shape(640, 480, [[2, 2], [1, 1], [1, 1]]);
  const from = put('large.jpg', writeJpeg(frame, coefficients(frame, 5), { progressive: true }));
  const out = make({ from, to: fresh('.jpg'), size: { longest: 100 } });
  assert.deepEqual([out.width, out.height], [100, 75]);
  assert.deepEqual(out.from, { format: 'jpeg', width: 640, height: 480 });
  const small = make({ from, to: fresh('.jpg'), size: { longest: 2000 } });
  assert.deepEqual([small.width, small.height], [640, 480]);
  assert.deepEqual(targetSize(4000, 3000, { longest: 1600 }), { width: 1600, height: 1200 });
  assert.equal(targetSize(800, 600, { longest: 1600 }), null);
  assert.deepEqual(targetSize(800, 600, { height: 300 }), { width: 400, height: 300 });
  assert.equal(formatForName('A.JPEG'), 'jpeg');
  assert.equal(formatForName('a.gif'), null);
});

test('a file that is there is never written over, and nothing is left behind by a copy that fails', () => {
  const from = put('keep.png', encodePng(quarters(8, 8), 8, 8));
  const to = put('there.png', Buffer.from('mine'));
  assert.throws(() => make({ from, to }), (err) => err.code === 'EEXIST');
  assert.equal(fs.readFileSync(to, 'utf8'), 'mine');
  const absent = path.join(dir, 'no-such-folder', 'x.png');
  assert.throws(() => make({ from, to: absent }), (err) => err.code === 'ENOENT');
  const damaged = put('cut.jpg', sidePhoto().subarray(0, 900));
  const target = fresh('.jpg');
  assert.throws(() => make({ from: damaged, to: target }), /damaged/);
  assert.equal(fs.existsSync(target), false);
});

test('a picture too large is refused from its first bytes, before anything is made for it', () => {
  const jpeg = encodeJpeg(quarters(16, 16), 16, 16);
  const huge = Uint8Array.from(jpeg);
  let at = 2;
  while (huge[at + 1] !== 0xc0) at += 2 + ((huge[at + 2] << 8) | huge[at + 3]);
  huge.set([0x75, 0x30, 0x75, 0x30], at + 5); // 30,000 by 30,000
  const from = put('huge.jpg', huge);
  const began = Date.now();
  assert.throws(() => make({ from, to: fresh('.jpg') }), /30000 × 30000 pixels, larger than the 64 megapixels/);
  assert.throws(() => thumb({ from }), /larger than the 64 megapixels/);
  assert.ok(Date.now() - began < 1000);
  // Its facts can still be told.
  assert.deepEqual([describe({ file: from }).width, describe({ file: from }).height], [30000, 30000]);
  assert.throws(() => make({ from: put('big.png', encodePng(quarters(8, 8), 8, 8)), to: fresh('.png'), limits: { ...WORK_LIMITS, bytes: 10 } }), /larger than the 1 MB the tools take/);
  for (const [name, kind] of [['a.webp', 'RIFF\x10\0\0\0WEBPVP8 '], ['a.gif', 'GIF89a\x01\0\x01\0\0\0\0;']]) {
    assert.throws(() => make({ from: put(name, Buffer.from(kind.padEnd(40, '\0'), 'latin1')), to: fresh('.png') }), /pictures are not read by the tools here/);
  }
});

test('a copy says when the details it keeps name a person: the artist, the author, the camera\'s owner or the copyright line', () => {
  const pixels = encodeJpeg(quarters(32, 24), 32, 24, { quality: 92 });
  const xp = (s) => new Uint8Array(Buffer.from(`${s}\0`, 'utf16le'));
  const named = {
    artist: tiffBlock({ ifd0: [[0x010f, 2, 'Rutba'], [0x013b, 2, 'Ann Example']] }),
    author: tiffBlock({ ifd0: [[0x010f, 2, 'Rutba'], [0x9c9d, 1, xp('Ann Example')]] }),
    owner: tiffBlock({ ifd0: [[0x010f, 2, 'Rutba']], exif: [[0xa430, 2, 'Ann Example']] }),
    copyright: tiffBlock({ ifd0: [[0x010f, 2, 'Rutba'], [0x8298, 2, 'Ann Example 2026']] }),
  };
  for (const [which, block] of Object.entries(named)) {
    const from = put(`named-${which}.jpg`, jpegWithExif(pixels, block));
    for (const details of ['camera', 'all']) {
      const to = fresh('.jpg');
      const out = make({ from, to, size: { width: 16 }, details });
      assert.equal(out.kept.person, true, `${which}, ${details}: said`);
      assert.ok(has(fs.readFileSync(to), which === 'author' ? Buffer.from('Ann', 'utf16le') : 'Ann Example'), `${which}, ${details}: the name is in the copy`);
    }
    const none = fresh('.jpg');
    const left = make({ from, to: none, size: { width: 16 } });
    assert.equal(left.kept.person, undefined, `${which}: nothing kept, nothing said`);
    assert.equal(has(fs.readFileSync(none), 'Ann'), false);
    assert.equal(has(fs.readFileSync(none), Buffer.from('Ann', 'utf16le')), false);
    // A format that holds no details holds no name.
    assert.equal(make({ from, to: fresh('.bmp'), size: { width: 16 }, details: 'all' }).kept.person, undefined);
  }
  // A photo whose details name nobody: nothing is said.
  const plainPhoto = put('nobody.jpg', sidePhoto());
  assert.equal(make({ from: plainPhoto, to: fresh('.jpg'), size: { width: 16 }, details: 'all' }).kept.person, undefined);
});

test('a small copy: three bytes a pixel on white, or a PNG', () => {
  const rgba = quarters(200, 100);
  for (let i = 3; i < 200 * 4 * 10; i += 4) rgba[i] = 0; // the top rows see-through
  const from = put('clear.png', encodePng(rgba, 200, 100));
  const rgb = thumb({ from, max: 50 });
  assert.deepEqual([rgb.width, rgb.height, rgb.data.length], [50, 25, 50 * 25 * 3]);
  assert.deepEqual([...rgb.data.subarray(0, 3)], [255, 255, 255]);
  assert.deepEqual([...rgb.data.subarray((20 * 50 + 40) * 3, (20 * 50 + 40) * 3 + 3)], [240, 240, 240]);
  const png = thumb({ from: put('side-4.jpg', sidePhoto()), max: 32, as: 'png' });
  const pic = decodePng(png.data);
  assert.deepEqual([pic.width, pic.height], [24, 32]);
  assert.equal(quarterAt(pic, 20, 4), 0);
});

test('pixels brought to a size: averaged smaller, blended larger, see-through ones by how solid they are', () => {
  const four = Uint8Array.from([0, 0, 0, 255, 100, 100, 100, 255, 200, 200, 200, 255, 100, 100, 100, 255]);
  assert.deepEqual([...resample(four, 2, 2, 1, 1)], [100, 100, 100, 255]);
  // Three into two: each new pixel is one and a half old ones.
  const three = Uint8Array.from([0, 0, 0, 255, 90, 90, 90, 255, 240, 240, 240, 255]);
  assert.deepEqual([...resample(three, 3, 1, 2, 1)], [30, 30, 30, 255, 190, 190, 190, 255]);
  const flat = new Uint8Array(3 * 3 * 4).fill(77);
  assert.ok(resample(flat, 3, 3, 8, 5).every((v) => v === 77));
  // A solid red beside a see-through green: the green does not colour the result.
  const edge = Uint8Array.from([255, 0, 0, 255, 0, 255, 0, 0]);
  assert.deepEqual([...resample(edge, 2, 1, 1, 1)], [255, 0, 0, 128]);
  assert.equal(resample(flat, 3, 3, 3, 3), flat);
});

test('the threads: jobs are done away from this thread, which stays free', async () => {
  assert.ok(defaultThreads(8) === 4 && defaultThreads(1) === 1 && defaultThreads(2) === 1);
  const host = createPictureHost({ threads: 2 });
  try {
    const frame = shape(1600, 1200, [[2, 2], [1, 1], [1, 1]]);
    const from = put('work.jpg', writeJpeg(frame, coefficients(frame, 9)));
    // This thread's clock, watched through the work: the longest it went without ticking.
    let last = Date.now();
    let longest = 0;
    const timer = setInterval(() => {
      longest = Math.max(longest, Date.now() - last);
      last = Date.now();
    }, 5);
    const began = Date.now();
    const [a, b, d] = await Promise.all([
      host.run('make', { from, to: fresh('.png') }),
      host.run('make', { from, to: fresh('.jpg'), size: { longest: 1000 } }),
      host.run('describe', { file: from }),
    ]);
    const took = Date.now() - began;
    clearInterval(timer);
    assert.deepEqual([a.width, a.height, b.width, b.height, d.width], [1600, 1200, 1000, 750, 1600]);
    assert.ok(took > 300, `the work took ${took} ms`);
    // Worked on this thread, the clock would have stood still for the whole of it.
    assert.ok(longest < took / 2, `this thread stood still for ${longest} ms of ${took}`);
    const small = await host.run('thumb', { from, max: 64 });
    assert.ok(small.data instanceof Uint8Array && small.data.length === 64 * 48 * 3);
    assert.ok(host.stats.started <= 2);
  } finally {
    await host.close();
  }
});

test('the threads: a refusal comes back as one, a wait is stopped, and a stopped host refuses', async () => {
  const host = createPictureHost({ threads: 1 });
  try {
    const damaged = put('cut-2.jpg', sidePhoto().subarray(0, 900));
    await assert.rejects(host.run('make', { from: damaged, to: fresh('.jpg') }), (err) => err.picture === true && /damaged/.test(err.message));
    await assert.rejects(host.run('make', { from: put('k.png', encodePng(quarters(4, 4), 4, 4)), to: put('there-2.png', Buffer.from('mine')) }), (err) => err.code === 'EEXIST' && /never written over/.test(err.message));
    await assert.rejects(host.run('nothing', {}), /could not be read/);

    // A long job, stopped while it is worked: its thread is stopped, no file is left, and the next job is done by a new thread.
    const frame = shape(2400, 1800, [[2, 2], [1, 1], [1, 1]]);
    const from = put('long.jpg', writeJpeg(frame, coefficients(frame, 3)));
    const stop = new AbortController();
    const to = fresh('.png');
    const long = host.run('make', { from, to }, { signal: stop.signal });
    const waiting = host.run('describe', { file: from });
    setTimeout(() => stop.abort(), 60);
    await assert.rejects(long, (err) => err.code === 'WORK_STOPPED');
    assert.equal((await waiting).width, 2400);
    assert.equal(fs.existsSync(to), false);
    assert.equal(host.stats.started, 2);

    const already = new AbortController();
    already.abort();
    await assert.rejects(host.run('describe', { file: from }, { signal: already.signal }), (err) => err.code === 'WORK_STOPPED');
  } finally {
    await host.close();
  }
  await assert.rejects(host.run('describe', { file: 'x' }), (err) => err.code === 'WORK_LOST');
});
