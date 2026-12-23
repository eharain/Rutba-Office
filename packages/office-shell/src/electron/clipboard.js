// The clipboard, from the main process, through an adapter.
//
// The system adapter is the computer's own clipboard. A check run is given a
// stand-in (machine-fakes.js) so that check processes can run side by side
// without one's copy landing in another's paste, and without touching the
// person's clipboard; the system adapter is checked on its own, in the
// gate's machine lane (verify-machine.js).
//
// Every write goes through the copy service (copy.js), which reads it back
// and answers whether the clipboard has it.
//
// Electron 44 reshaped its clipboard on the W3C Clipboard API: every read and
// write is a Promise, read() and write() take ClipboardItems keyed by MIME
// type, and the narrow helpers (readHTML, readImage, writeImage, ...) are
// gone. The helpers below keep the shapes the suite reads and writes - words
// and a table together, a picture as a nativeImage - on top of whichever
// adapter is in use, for the clipboard service in ipc.js and for the checks.

import { clipboard as electronClipboard, ClipboardItem, nativeImage } from 'electron';
import { copier, unrecorded } from './copy.js';
import { fakeClipboard } from './machine-fakes.js';

/** The computer's own clipboard. */
export const systemClipboard = {
  kind: 'system',
  read: () => electronClipboard.read(),
  write: (items) => electronClipboard.write(items),
  readText: () => electronClipboard.readText(),
  writeText: (text) => electronClipboard.writeText(text),
  clear: () => electronClipboard.clear(),
};

const item = (parts) => new ClipboardItem(parts);

/** The computer's own, with what is written to it kept out of the clipboard history (a check run's). */
export const uncollectedClipboard = unrecorded(systemClipboard, item);

/** A clipboard of this process's own, its items Electron's ClipboardItems. */
export const memoryClipboard = () => fakeClipboard({ Item: ClipboardItem });

let current = systemClipboard;

/** Use `adapter` for every clipboard read and write from now on. */
export function useClipboard(adapter) {
  current = adapter || systemClipboard;
}

/** The adapter in use. */
export const clipboard = () => current;

const PICTURE_TYPES = ['image/png', 'image/jpeg'];

/** The payload of the first item that carries one of `types`, as a Buffer, or null. */
async function readFirst(types) {
  const items = await current.read();
  for (const type of types) {
    const item = items.find((i) => i.types.includes(type));
    if (item) return Buffer.from(await (await item.getType(type)).arrayBuffer());
  }
  return null;
}

/** A picture's size and its pixels, for telling the one read back from the one written. */
function pixels(bytes) {
  const picture = nativeImage.createFromBuffer(bytes);
  return { ...picture.getSize(), data: picture.toBitmap() };
}

/**
 * The one way anything is put on the clipboard: { text, html, png } written,
 * read back and tried again, answering { ok } as copy.js says.
 */
export const copy = copier({ clipboard: () => current, Item: item, pixels });

/** The clipboard's words, or ''. */
export const readText = () => current.readText();

/** Words on the clipboard, alone. */
export const writeText = (text) => copy({ text: text ?? '' });

/** The clipboard's HTML, or '' when it holds none. */
export async function readHTML() {
  const bytes = await readFirst(['text/html']);
  return bytes ? bytes.toString('utf8') : '';
}

/** The clipboard's picture as a nativeImage, empty when it holds none. */
export async function readImage() {
  const bytes = await readFirst(PICTURE_TYPES);
  return bytes ? nativeImage.createFromBuffer(bytes) : nativeImage.createEmpty();
}

/**
 * Words, HTML and a picture in one write that replaces what was there, as
 * the old clipboard.write({ text, html, image }) did. A part left out is not
 * written; text '' is written as empty words.
 */
export function writeParts({ text, html, image } = {}) {
  return copy({ text, html, png: image && !image.isEmpty() ? image.toPNG() : undefined });
}

/** A nativeImage on the clipboard, alone. */
export function writeImage(image) {
  return writeParts({ image });
}

/** Everything on the clipboard, to put back later (a check holding the person's clipboard aside). */
export const keep = () => current.read().catch(() => []);

/** Put back what keep() answered. */
export async function putBack(items) {
  try {
    if (items?.length) await current.write(items);
    else await current.clear();
  } catch { /* the clipboard is busy: nothing more to do */ }
}
