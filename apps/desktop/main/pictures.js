// Pictures' work for the AI tools: the facts of pictures on disk, a copy of a
// picture brought inside a size, a picture as a PNG for its words to be read,
// and a sheet of small copies as a PDF.
//
// The pixels are worked in threads of their own (@rutba/imaging/work), never
// in the process that asks: a window served by that process goes on
// answering while a set is copied. Nothing here chooses a folder or a file
// name: the caller hands over places it has already checked, and a copy is
// always a new file (the thread opens it so that one already there stops it).

import path from 'node:path';

import pdfWriter from '@rutba/pdf';
import { pictureHost } from '@rutba/imaging/work';

const { PdfDocument } = pdfWriter;

/** How many files one thread is asked about at a time. */
const DESCRIBE_AT_ONCE = 40;

/** The sheet: A4 upright, this many pictures across and down, each small copy this many pixels on its longer side. */
export const SHEET = { most: 120, across: 4, down: 5, pixels: 200, margin: 36, gap: 10, caption: 7.5 };

/** The longest side a picture is brought to before its words are read. */
const READING_SIDE = 2400;

/** A caption cut to a width, the end of the name kept: the ending says what the file is. */
function fitted(doc, value, width, size) {
  if (doc.widthOf(value, { size }) <= width) return value;
  const chars = Array.from(value);
  const ext = path.extname(value);
  const tail = Array.from(ext.length < chars.length ? ext : '');
  let head = chars.slice(0, chars.length - tail.length);
  while (head.length > 1 && doc.widthOf(`${head.join('')}...${tail.join('')}`, { size }) > width) head = head.slice(0, -1);
  return `${head.join('')}...${tail.join('')}`;
}

/**
 * @param {object} [o]
 * @param {() => any} [o.unicodeFont]  the system font a PDF's captions are written in when a name is not in Latin letters
 * @param {object} [o.host]            the threads (a test hands its own)
 */
export function createPicturesService({ unicodeFont = () => null, host = null } = {}) {
  const threads = () => host || pictureHost();

  /**
   * The facts of each file, in the order given: `{ format, width, height, bytes,
   * taken, takenFrom, orientation, place }`, or `{ error }` in a sentence for
   * one that is no picture, or `{ unread: true }` for one not reached before
   * `signal` stopped the work.
   */
  async function describe(files, { signal } = {}) {
    const parts = [];
    for (let at = 0; at < files.length; at += DESCRIBE_AT_ONCE) parts.push(files.slice(at, at + DESCRIBE_AT_ONCE));
    const done = await Promise.all(parts.map((part) => threads().run('describeMany', { files: part }, { signal }).catch((err) => {
      if (err?.code === 'WORK_STOPPED') return part.map(() => ({ unread: true }));
      return part.map(() => ({ error: err?.message || 'The picture could not be read.' }));
    })));
    return done.flat();
  }

  /**
   * A copy of `from` as the new file `to`, upright, its longer side brought
   * down to `longest` pixels (never enlarged). `details`: 'none' (the
   * default) leaves the camera's details out, 'camera' carries them without
   * the place, 'all' with it; the small picture inside them is never carried.
   * Answers what the copy is and holds: `{ format, width, height, bytes, from, had, kept }`.
   */
  function copy({ from, to, longest = null, quality = 85, details = 'none' }, { signal } = {}) {
    return threads().run('make', { from, to, size: longest ? { longest } : null, quality, details }, { signal });
  }

  /** The picture as PNG bytes, upright and no larger than reading needs. */
  async function forReading(file, { signal } = {}) {
    return (await threads().run('thumb', { from: file, max: READING_SIDE, as: 'png' }, { signal })).data;
  }

  /**
   * A sheet of small copies, as the bytes of a PDF: `pictures` in the order
   * given, each `{ file, caption }`. One that cannot be read keeps its place,
   * as an empty frame with its caption, and is named in `unread` with the reason.
   * Nothing is written: the caller saves the bytes.
   */
  async function contactSheet({ pictures, title = '' }, { signal } = {}) {
    if (pictures.length > SHEET.most) throw new Error(`A sheet holds ${SHEET.most} pictures at most; ${pictures.length} were given.`);
    const why = new Map();
    const small = await Promise.all(pictures.map((p, i) => threads().run('thumb', { from: p.file, max: SHEET.pixels }, { signal }).catch((err) => {
      if (err?.code === 'WORK_STOPPED') throw err;
      why.set(i, err?.message || 'The picture could not be read.');
      return null;
    })));
    // Named in the order they were given, whichever thread was done first.
    const unread = pictures.flatMap((p, i) => (why.has(i) ? [{ file: p.file, why: why.get(i) }] : []));
    const doc = new PdfDocument({ size: 'A4', title: title || 'Pictures', unicodeFont: unicodeFont() });
    const per = SHEET.across * SHEET.down;
    const pages = Math.max(1, Math.ceil(pictures.length / per));
    const { margin, gap, caption } = SHEET;
    let page = null;
    let cell = null;
    for (let i = 0; i < pictures.length; i++) {
      if (i % per === 0) {
        page = doc.addPage();
        const head = title ? 26 : 0;
        if (title) page.text(fitted(doc, title, page.width - margin * 2, 14), margin, margin + 12, { size: 14 });
        const foot = `${Math.floor(i / per) + 1} / ${pages}`;
        page.text(foot, page.width - margin - doc.widthOf(foot, { size: 8 }), page.height - margin + 14, { size: 8, colour: '#666666' });
        cell = {
          top: margin + head,
          width: (page.width - margin * 2 - gap * (SHEET.across - 1)) / SHEET.across,
          height: (page.height - margin * 2 - head - gap * (SHEET.down - 1)) / SHEET.down,
        };
      }
      const at = i % per;
      const x = margin + (at % SHEET.across) * (cell.width + gap);
      const y = cell.top + Math.floor(at / SHEET.across) * (cell.height + gap);
      const box = { width: cell.width, height: cell.height - caption - 6 };
      const pic = small[i];
      if (pic) {
        const scale = Math.min(box.width / pic.width, box.height / pic.height);
        const w = pic.width * scale;
        const h = pic.height * scale;
        const ref = doc.addImage({ width: pic.width, height: pic.height, colorSpace: 'DeviceRGB', data: Buffer.from(pic.data.buffer, pic.data.byteOffset, pic.data.byteLength) });
        page.image(ref, x + (box.width - w) / 2, y + (box.height - h) / 2, w, h);
      } else {
        page.rect(x, y, box.width, box.height, { stroke: '#999999', width: 0.5 });
      }
      const words = fitted(doc, pictures[i].caption || path.basename(pictures[i].file), cell.width, caption);
      page.text(words, x + (cell.width - doc.widthOf(words, { size: caption })) / 2, y + box.height + caption + 2, { size: caption });
    }
    if (!page) doc.addPage();
    return { bytes: doc.toBuffer(), pages, shown: pictures.length - unread.length, unread };
  }

  return { describe, copy, forReading, contactSheet, most: { sheet: SHEET.most } };
}
