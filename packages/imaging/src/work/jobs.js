// What is done to a picture file away from the thread that asked: its facts
// read from the start of the file, a changed copy made as a new file, a small
// copy of its pixels. Every job takes file names and answers plain values, so
// it runs the same in a worker thread (worker.js) and in a test.
//
// The original is opened for reading only. A new file is made with the
// exclusive flag: a file already there is an error, never written over.

import fs from 'node:fs';
import path from 'node:path';
import { bad, PictureError } from '../codecs/bytes.js';
import { jpegInfo, decodeJpeg, encodeJpeg, jpegProfileParts, jpegProfileSpace, jpegWithProfileParts } from '../codecs/jpeg.js';
import { pictureFormat, pictureInfo, decodePicture, orient } from '../decode.js';
import { encodePicture } from '../encode.js';
import { probeImage } from '../probe.js';
import { readMetadata, keepExif, exifBlockOf, EXIF_FORMATS } from '../exif.js';

/** What one picture may be for these jobs: smaller than the readers' own limits, since a set is done several at a time. */
export const WORK_LIMITS = Object.freeze({ bytes: 256 * 1024 * 1024, pixels: 64e6, side: 65535 });
/** The formats a changed copy is written in, and the endings they go by. */
export const WRITES = Object.freeze({ jpeg: ['.jpg', '.jpeg'], png: ['.png'], tiff: ['.tif', '.tiff'], bmp: ['.bmp'] });
/** How much of a file's start is read for its facts. */
const HEAD = 256 * 1024;
/** A file whose facts lie past its start is read whole when it is no larger than this. */
const WHOLE = 64 * 1024 * 1024;

const NAMES = { jpeg: 'JPEG', png: 'PNG', tiff: 'TIFF', bmp: 'BMP', gif: 'GIF', webp: 'WebP', heic: 'HEIC', avif: 'AVIF' };
const mb = (n) => Math.max(1, Math.round(n / 1048576));

/** The format a file name's ending asks for, or null. */
export function formatForName(name) {
  const ext = path.extname(String(name)).toLowerCase();
  for (const [format, exts] of Object.entries(WRITES)) if (exts.includes(ext)) return format;
  return null;
}

function readAt(fd, at, length) {
  const out = Buffer.alloc(length);
  let got = 0;
  while (got < length) {
    const n = fs.readSync(fd, out, got, length - got, at + got);
    if (!n) break;
    got += n;
  }
  return new Uint8Array(out.buffer, out.byteOffset, got);
}

/** A JPEG's size found by stepping from mark to mark in the file, reading a few bytes at each: the size may lie past a long block of details. */
function jpegSizeAt(fd, size) {
  let at = 2;
  for (let n = 0; n < 4000 && at + 4 <= size; n++) {
    const b = readAt(fd, at, 10);
    if (b.length < 4 || b[0] !== 0xff) return null;
    const m = b[1];
    if (m === 0xff) {
      at += 1;
      continue;
    }
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
      at += 2;
      continue;
    }
    if (m === 0xd9 || m === 0xda) return null;
    const length = (b[2] << 8) | b[3];
    if (length < 2) return null;
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      return b.length >= 9 ? { height: (b[5] << 8) | b[6], width: (b[7] << 8) | b[8] } : null;
    }
    at += 2 + length;
  }
  return null;
}

/** '2026:10:27 09:15:00' as '2026-10-27T09:15:00', or null when it is not a date. */
function exifDate(value) {
  const m = /^(\d{4})[:-](\d{2})[:-](\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/.exec(String(value || ''));
  if (!m || m[1] === '0000') return null;
  return `${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}:${m[6] || '00'}`;
}

/** A moment as the same kind of words, by this computer's clock. */
function localDate(ms) {
  const d = new Date(ms);
  const two = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}T${two(d.getHours())}:${two(d.getMinutes())}:${two(d.getSeconds())}`;
}

/**
 * Camera details are the camera, how the photo was taken, the day and the
 * person. The name of the program that wrote a file is not one of them.
 */
const hasCamera = (exif) => !!(exif && (exif.make || exif.model || exif.lens || exif.dateTimeOriginal || exif.dateTimeDigitized || exif.dateTime
  || exif.artist || exif.xpAuthor || exif.ownerName || exif.copyright || exif.fNumber || exif.exposureTime || exif.iso || exif.focalLength));
/**
 * Whether a file holds camera details. A block of them in a JPEG, PNG, WebP
 * or HEIF picture was put there with the photo, and may hold more than is
 * named here, so the block counts by being there. A TIFF picture is such a
 * block from end to end, so there only what it says counts.
 */
const holdsCamera = (format, bytes, exif) => hasCamera(exif) || (format !== 'tiff' && !!exifBlockOf(bytes));
const hasPlace = (exif) => !!exif && exif.latitude != null;
/** Whether the details name a person: who took the photo, who owns the camera, or whose the photo is. */
const namesPerson = (exif) => !!(exif && (exif.artist || exif.xpAuthor || exif.ownerName || exif.copyright));

/**
 * One picture's facts, from the start of its file: its kind, its size as it
 * stands upright, when it was taken (its own date where it has one, else the
 * file's), and whether it carries a place. The pixels are not read.
 * @returns {{ format, width, height, bytes, taken, takenFrom: 'picture' | 'file', orientation, place: boolean }}
 */
export function describe({ file }) {
  const fd = fs.openSync(file, 'r');
  try {
    const st = fs.fstatSync(fd);
    if (!st.isFile()) bad('This is not a file.');
    const name = path.basename(file);
    let bytes = readAt(fd, 0, Math.min(st.size, HEAD));
    const format = pictureFormat(bytes, name);
    if (!format) bad('This file is not a picture Rutba Office knows.');
    let meta = readMetadata(bytes, { size: st.size });
    let size = format === 'jpeg' ? jpegSizeAt(fd, st.size) : null;
    const whole = () => {
      if (bytes.length < st.size && st.size <= WHOLE) bytes = readAt(fd, 0, st.size);
      return bytes.length === st.size;
    };
    if (meta.partial && whole()) meta = readMetadata(bytes);
    if (!size) {
      const probe = (b) => {
        try {
          const info = pictureInfo(b, name, { limits: { pixels: Infinity } });
          if (info?.width > 0) return info;
        } catch {
          // Not a kind read here, or its start is not enough: the quick look below.
        }
        const quick = probeImage(b);
        return quick?.width > 0 ? quick : null;
      };
      size = probe(bytes) || (bytes.length < st.size && whole() ? probe(bytes) : null);
    }
    const exif = meta.exif || {};
    const orientation = exif.orientation >= 1 && exif.orientation <= 8 ? exif.orientation : 1;
    const turned = orientation >= 5;
    const taken = exifDate(exif.dateTimeOriginal) || exifDate(exif.dateTime);
    return {
      format,
      width: size ? (turned ? size.height : size.width) : 0,
      height: size ? (turned ? size.width : size.height) : 0,
      bytes: st.size,
      taken: taken || localDate(st.mtimeMs),
      takenFrom: taken ? 'picture' : 'file',
      orientation,
      place: hasPlace(exif),
    };
  } finally {
    fs.closeSync(fd);
  }
}

/** Several at once, each answered or refused by itself: one damaged file does not stop the rest. */
export function describeMany({ files }) {
  return files.map((file) => {
    try {
      return describe({ file });
    } catch (err) {
      return { error: refusalOf(err) };
    }
  });
}

/** An error as the words a person is given; a fault that is not a refusal says only that the file could not be read. */
export function refusalOf(err) {
  if (err instanceof PictureError || err?.picture) return err.message;
  if (err?.code === 'ENOENT') return 'There is no such file.';
  if (err?.code === 'EACCES' || err?.code === 'EPERM' || err?.code === 'EBUSY') return 'Windows would not let the file be opened.';
  if (err?.code === 'ENOSPC') return 'The disk is full.';
  if (err?.code === 'EEXIST') return 'A file of that name is already there, and a file is never written over.';
  if (err instanceof RangeError) return 'There is not enough memory for this picture.';
  return 'The picture could not be read.';
}

/* ── pixels ────────────────────────────────────────────────────────────── */

/** For each of `m` places along a side of `n`: which of the old ones it is made of, and how much of each. */
function spans(n, m) {
  const first = new Int32Array(m);
  const count = new Int32Array(m);
  const weights = [];
  const at = new Int32Array(m);
  if (m < n) {
    // Smaller: each new pixel is the average of the stretch it covers, part pixels by their part.
    const step = n / m;
    for (let j = 0; j < m; j++) {
      const from = j * step;
      const to = Math.min(n, (j + 1) * step);
      const i0 = Math.floor(from);
      const i1 = Math.min(n - 1, Math.ceil(to) - 1);
      first[j] = i0;
      count[j] = i1 - i0 + 1;
      at[j] = weights.length;
      for (let i = i0; i <= i1; i++) weights.push((Math.min(to, i + 1) - Math.max(from, i)) / step);
    }
  } else {
    // Larger or the same: each new pixel lies between two old ones.
    const step = n / m;
    for (let j = 0; j < m; j++) {
      const c = Math.min(n - 1, Math.max(0, (j + 0.5) * step - 0.5));
      const i0 = Math.min(n - 1, Math.floor(c));
      const t = i0 + 1 < n ? c - i0 : 0;
      first[j] = i0;
      count[j] = t > 0 ? 2 : 1;
      at[j] = weights.length;
      weights.push(1 - t);
      if (t > 0) weights.push(t);
    }
  }
  return { first, count, at, weights: Float32Array.from(weights) };
}

/**
 * Pixels brought to a new size: averaged where they shrink, blended between
 * neighbours where they grow. See-through pixels count by how solid they are,
 * so no dark edge appears round a cut-out.
 */
export function resample(rgba, width, height, w, h) {
  if (w === width && h === height) return rgba;
  const xs = spans(width, w);
  const ys = spans(height, h);
  const out = new Uint8Array(w * h * 4);
  const rows = new Map();
  /** One old row brought to the new width, its colours multiplied by how solid they are. */
  const rowOf = (y) => {
    let row = rows.get(y);
    if (row) return row;
    row = new Float32Array(w * 4);
    const base = y * width * 4;
    for (let j = 0; j < w; j++) {
      let r = 0;
      let g = 0;
      let b = 0;
      let a = 0;
      const k0 = xs.at[j];
      for (let k = 0; k < xs.count[j]; k++) {
        const p = base + (xs.first[j] + k) * 4;
        const wa = xs.weights[k0 + k] * rgba[p + 3];
        r += rgba[p] * wa;
        g += rgba[p + 1] * wa;
        b += rgba[p + 2] * wa;
        a += wa;
      }
      const o = j * 4;
      row[o] = r;
      row[o + 1] = g;
      row[o + 2] = b;
      row[o + 3] = a;
    }
    rows.set(y, row);
    return row;
  };
  const acc = new Float32Array(w * 4);
  for (let j = 0; j < h; j++) {
    acc.fill(0);
    const k0 = ys.at[j];
    for (let k = 0; k < ys.count[j]; k++) {
      const row = rowOf(ys.first[j] + k);
      const wy = ys.weights[k0 + k];
      for (let i = 0; i < acc.length; i++) acc[i] += row[i] * wy;
    }
    // Rows above the ones this line used are not wanted again.
    for (const y of rows.keys()) if (y < ys.first[j]) rows.delete(y);
    const base = j * w * 4;
    for (let i = 0; i < w; i++) {
      const o = i * 4;
      const a = acc[o + 3];
      if (a > 0) {
        out[base + o] = Math.min(255, Math.round(acc[o] / a));
        out[base + o + 1] = Math.min(255, Math.round(acc[o + 1] / a));
        out[base + o + 2] = Math.min(255, Math.round(acc[o + 2] / a));
        out[base + o + 3] = Math.min(255, Math.round(a));
      }
    }
  }
  return out;
}

/** A part of a picture, as pixels of its own. */
function cut(rgba, width, x, y, w, h) {
  const out = new Uint8Array(w * h * 4);
  for (let row = 0; row < h; row++) {
    const from = ((y + row) * width + x) * 4;
    out.set(rgba.subarray(from, from + w * 4), row * w * 4);
  }
  return out;
}

/** The orientation that turns pixels clockwise by this many degrees. */
const TURNS = { 90: 6, 180: 3, 270: 8 };

/** The size a picture of w by h becomes: a longest side, or a width, a height or both. Null leaves it as it is. */
export function targetSize(w, h, size) {
  if (!size) return null;
  const whole = (n) => Math.max(1, Math.round(n));
  if (size.longest > 0) {
    const s = size.longest / Math.max(w, h);
    // A set brought inside a size: a picture already inside it stays as it is.
    if (s >= 1) return null;
    return { width: whole(w * s), height: whole(h * s) };
  }
  if (size.width > 0 && size.height > 0) return { width: whole(size.width), height: whole(size.height) };
  if (size.width > 0) return { width: whole(size.width), height: whole((h * size.width) / w) };
  if (size.height > 0) return { width: whole((w * size.height) / h), height: whole(size.height) };
  return null;
}

/**
 * A picture file read to upright pixels. `fit` asks for no more than a
 * picture whose longer side is this (a JPEG is then read at a half, a quarter
 * or an eighth, which is much quicker); the answer may still be larger.
 */
function read(file, { limits = WORK_LIMITS, fit = 0 } = {}) {
  const st = fs.statSync(file);
  if (!st.isFile()) bad('This is not a file.');
  if (st.size > limits.bytes) bad(`This picture is ${mb(st.size)} MB, larger than the ${mb(limits.bytes)} MB the tools take.`);
  const bytes = new Uint8Array(fs.readFileSync(file));
  const name = path.basename(file);
  const format = pictureFormat(bytes, name);
  if (!format) bad('This file is not a picture Rutba Office knows.');
  const meta = readMetadata(bytes);
  if (format === 'jpeg') {
    jpegInfo(bytes, { limits });
    const pic = decodeJpeg(bytes, { limits, fit });
    const orientation = meta.exif?.orientation >= 2 && meta.exif.orientation <= 8 ? meta.exif.orientation : 1;
    const up = orient(pic.rgba, pic.width, pic.height, orientation);
    const turned = orientation >= 5;
    return { ...up, format, bytes, meta, fullWidth: turned ? pic.fullHeight : pic.fullWidth, fullHeight: turned ? pic.fullWidth : pic.fullHeight };
  }
  if (!['png', 'bmp', 'tiff', 'qoi', 'pnm', 'pcx', 'hdr', 'psd', 'tga', 'ico', 'cur'].includes(format)) {
    bad(`${NAMES[format] || String(format).toUpperCase()} pictures are not read by the tools here. Save the picture as a JPEG or a PNG in Rutba Office first.`);
  }
  const pic = decodePicture(bytes, name, { limits, jpeg: (b) => decodeJpeg(b, { limits }) });
  return { rgba: pic.rgba, width: pic.width, height: pic.height, format, bytes, meta, fullWidth: pic.width, fullHeight: pic.height };
}

/** A new file with these bytes: never over one that is there, and nothing left behind if the writing fails. */
function writeNew(file, bytes, note) {
  const fd = fs.openSync(file, 'wx');
  try {
    note?.();
    let at = 0;
    while (at < bytes.length) at += fs.writeSync(fd, bytes, at, bytes.length - at);
    fs.closeSync(fd);
  } catch (err) {
    try { fs.closeSync(fd); } catch { /* closed already */ }
    try { fs.unlinkSync(file); } catch { /* nothing was made */ }
    throw err;
  }
}

/**
 * A changed copy of a picture, as a new file. In this order: stood upright
 * as its details say, cropped (`crop`: x, y, width, height in upright
 * pixels), turned (`turn`: 90, 180 or 270 clockwise), brought to a size
 * (`size`: longest, or width and height).
 *
 * `details`: 'none' leaves the camera's details out of the copy, 'camera'
 * carries them without the place, 'all' carries the place too. What the copy
 * really holds is read back from it and answered (`kept`), beside what the
 * original had (`had`). The small picture inside the details is always cut:
 * it would show the picture as it was before the change.
 *
 * `writing()` is called once the new file is open and its bytes are ready.
 */
export function make({ from, to, crop = null, turn = 0, size = null, format = null, quality = 85, details = 'none', limits = WORK_LIMITS }, writing) {
  const out = format || formatForName(to);
  if (!WRITES[out]) bad('A changed copy is saved as a JPEG, PNG, TIFF or BMP picture.');
  if (turn && !TURNS[turn]) bad('A picture is turned by 90, 180 or 270 degrees.');
  // Only a plain making smaller can be read small: a crop is given in the whole picture's pixels.
  const wanted = !crop && size?.longest > 0 ? size.longest : 0;
  const pic = read(from, { limits, fit: wanted });
  let { rgba, width, height } = pic;
  if (crop) {
    const x = Math.round(Number(crop.x));
    const y = Math.round(Number(crop.y));
    const w = Math.round(Number(crop.width));
    const h = Math.round(Number(crop.height));
    if (!(x >= 0 && y >= 0 && w >= 1 && h >= 1 && x + w <= width && y + h <= height)) {
      bad(`The part to keep does not lie inside the picture, which is ${width} by ${height} pixels as it stands upright.`);
    }
    rgba = cut(rgba, width, x, y, w, h);
    width = w;
    height = h;
  }
  if (turn) ({ rgba, width, height } = orient(rgba, width, height, TURNS[turn]));
  // The size asked for is of the whole picture, whatever size it was read at.
  const scale = pic.fullWidth / pic.width;
  const full = { width: Math.round(width * scale), height: Math.round(height * scale) };
  const target = targetSize(full.width, full.height, size) || (scale > 1 ? full : null);
  if (target) {
    if (target.width > limits.side || target.height > limits.side || target.width * target.height > limits.pixels) {
      bad(`A picture of ${target.width} by ${target.height} pixels is larger than the ${Math.round(limits.pixels / 1e6)} megapixels the tools make.`);
    }
    rgba = resample(rgba, width, height, target.width, target.height);
    width = target.width;
    height = target.height;
  }
  let bytes = out === 'jpeg' ? encodeJpeg(rgba, width, height, { quality: Math.min(100, Math.max(1, Math.round(Number(quality) || 85))) }) : encodePicture(rgba, width, height, out);
  const had = { camera: holdsCamera(pic.format, pic.bytes, pic.meta.exif), place: hasPlace(pic.meta.exif) };
  if (details !== 'none' && EXIF_FORMATS.includes(out)) {
    bytes = keepExif(bytes, out, pic.bytes, { orientation: 1, width, height, location: details === 'all', thumbnail: false });
  }
  if (out === 'jpeg' && pic.format === 'jpeg') {
    // The colour profile is part of how the picture looks, not of who took it: it goes with the copy.
    // The copy is written in red, green and blue whatever the photo was, so only a profile for those
    // colours is true of it. One for four inks or for grey would be read against the wrong numbers.
    const parts = jpegProfileParts(pic.bytes);
    if (parts && jpegProfileSpace(parts) === 'RGB ') bytes = jpegWithProfileParts(bytes, parts);
  }
  const back = readMetadata(bytes).exif || {};
  // A copy holds no more than its original did: a block made only to carry the way up is not camera details.
  const kept = { camera: had.camera && holdsCamera(out, bytes, back), place: hasPlace(back) };
  // Said only when it is so: a name among the details is the person's own, and it is in the copy.
  if (kept.camera && namesPerson(back)) kept.person = true;
  writeNew(to, bytes, writing);
  return { format: out, width, height, bytes: bytes.length, from: { format: pic.format, width: pic.fullWidth, height: pic.fullHeight }, had, kept };
}

/**
 * A small copy of a picture's pixels, upright, its longer side within `max`:
 * `as` 'rgb' answers three bytes a pixel on white (a page of a PDF), 'png' a
 * PNG file's bytes (text recognition reads those).
 */
export function thumb({ from, max = 256, as = 'rgb', limits = WORK_LIMITS }) {
  const pic = read(from, { limits, fit: max });
  const target = targetSize(pic.width, pic.height, { longest: max });
  const width = target ? target.width : pic.width;
  const height = target ? target.height : pic.height;
  const rgba = target ? resample(pic.rgba, pic.width, pic.height, width, height) : pic.rgba;
  if (as === 'png') return { width, height, data: encodePicture(rgba, width, height, 'png') };
  const data = new Uint8Array(width * height * 3);
  for (let i = 0, o = 0; i < rgba.length; i += 4, o += 3) {
    const a = rgba[i + 3];
    if (a === 255) {
      data[o] = rgba[i];
      data[o + 1] = rgba[i + 1];
      data[o + 2] = rgba[i + 2];
    } else {
      data[o] = Math.round((rgba[i] * a + 255 * (255 - a)) / 255);
      data[o + 1] = Math.round((rgba[i + 1] * a + 255 * (255 - a)) / 255);
      data[o + 2] = Math.round((rgba[i + 2] * a + 255 * (255 - a)) / 255);
    }
  }
  return { width, height, data };
}

export const JOBS = { describe, describeMany, make, thumb };
