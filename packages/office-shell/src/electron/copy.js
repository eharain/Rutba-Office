// Putting something on the clipboard and knowing whether it is there.
//
// Writing alone tells nothing: where another program holds the clipboard open,
// Chromium tries for a few milliseconds and then gives up without saying so.
// So each write is read back, tried again for a short time, and answered as it
// turned out. What another program has put there since is left where it is.
//
// No Electron here: the adapter (clipboard.js) and the item it takes are
// handed in, so the engine tests run this against stand-ins.

/** How long a copy is tried for, in milliseconds, and the waits between tries. */
export const COPY_LIMIT = 800;
const WAITS = [10, 25, 50, 100, 150, 200];

const lines = (text) => String(text ?? '').replace(/\r\n?/g, '\n');
// The Windows clipboard's words end at the first NUL, and hold no half of a character pair.
const asKept = (text) => lines(text).split('\0')[0].toWellFormed();

/** A PNG's width and height, from its first chunk, or null. */
export function pngSize(bytes) {
  const b = Buffer.from(bytes || []);
  if (b.length < 24 || b.toString('latin1', 1, 4) !== 'PNG') return null;
  return { width: b.readUInt32BE(16), height: b.readUInt32BE(20) };
}

/** A picture as { width, height, data }, where nothing can decode it: its bytes as they are. */
const plainPixels = (bytes) => ({ ...pngSize(bytes), data: Buffer.from(bytes) });

/** The same picture: its size, and every byte of it within what a round trip may round. */
function samePicture(a, b) {
  if (a.width !== b.width || a.height !== b.height || a.data.length !== b.data.length) return false;
  for (let i = 0; i < a.data.length; i++) if (Math.abs(a.data[i] - b.data[i]) > 2) return false;
  return true;
}

/** What is on the clipboard now, or null where it cannot be read or shows nothing. */
async function look(adapter, picture) {
  try {
    const items = await adapter.read();
    const types = [...new Set(items.flatMap((i) => i.types))].sort();
    const text = lines(await adapter.readText());
    let png = null;
    const item = items.find((i) => i.types.includes('image/png'));
    if (item && (picture || !text)) png = Buffer.from(await (await item.getType('image/png')).arrayBuffer());
    return types.length || text ? { types, text, png } : null;
  } catch {
    return null;
  }
}

function holds(seen, { text, html, png }, pixels) {
  if (!seen) return false;
  // A picture read back is encoded afresh, so it is compared as decoded, not as bytes.
  if (png && !(seen.png && samePicture(pixels(seen.png), pixels(png)))) return false;
  if (text) return asKept(seen.text) === asKept(text);
  if (html && !png) return seen.types.includes('text/html');
  return true;
}

const same = (a, b) => a.text === b.text && a.types.join() === b.types.join()
  && (a.png && b.png ? a.png.equals(b.png) : !a.png === !b.png);

/**
 * A copier over `clipboard()`, the adapter in use. `copy({ text, html, png })`
 * answers { ok: true } once what was asked for is read back, { ok: true,
 * replaced: true } where something newer has taken its place, and
 * { ok: false } where it could not be put there.
 */
export function copier({ clipboard, Item, pixels = plainPixels, limit = COPY_LIMIT, now = () => Date.now(), sleep = (ms) => new Promise((r) => { setTimeout(r, ms); }) }) {
  let latest = 0;
  return async function copy({ text, html, png } = {}) {
    const mine = ++latest;
    const parts = {};
    if (text != null) parts['text/plain'] = String(text);
    if (html) parts['text/html'] = String(html);
    if (png) parts['image/png'] = new Blob([png], { type: 'image/png' });
    if (!Object.keys(parts).length) return { ok: false };
    const wanted = { text: text == null ? '' : String(text), html, png };
    const end = now() + limit;
    for (let attempt = 0; ; attempt++) {
      // A newer copy is the one the person means now: this one writes no more.
      if (mine !== latest) return { ok: true, replaced: true };
      const adapter = clipboard();
      const before = await look(adapter, Boolean(png));
      let written = false;
      try {
        await adapter.write([Item(parts)]);
        written = true;
      } catch { /* refused: tried again below */ }
      // Words asked to be empty cannot be told from a clipboard that shows nothing.
      if (written && !wanted.text && !html && !png) return { ok: true };
      const after = await look(adapter, Boolean(png));
      // Formatting read back cannot be compared, so where the write was refused the same words are not proof of it.
      if ((written || !html) && holds(after, wanted, pixels)) return { ok: true };
      // It was readable before and after, and now holds something that is neither: another program's.
      if (written && before && after && !same(before, after)) return { ok: true, replaced: true };
      if (now() >= end) return { ok: false };
      await sleep(WAITS[Math.min(attempt, WAITS.length - 1)]);
    }
  };
}

const bare = (text) => String(text ?? '').replace(/\s+/g, '');

/**
 * The browser's own copy of a selection (`run`), which answers nothing: true
 * once the clipboard shows the words of `selection`, tried again for a short
 * time; false where it never does.
 */
export async function copiedByBrowser({ adapter, run, selection, limit = COPY_LIMIT / 2, now = () => Date.now(), sleep = (ms) => new Promise((r) => { setTimeout(r, ms); }) }) {
  const wanted = bare(selection);
  if (!wanted) return false;
  const end = now() + limit;
  for (let attempt = 0; ; attempt++) {
    run();
    await sleep(WAITS[Math.min(attempt, WAITS.length - 1)]);
    try {
      if (bare(await adapter.readText()) === wanted) return true;
    } catch { /* cannot be read just now */ }
    if (now() >= end) return false;
  }
}

/*
 * Windows keeps what is copied in its clipboard history (Win+V) and may send it
 * to the person's other devices, unless the copy carries one of these formats
 * (Microsoft, "Clipboard Formats": Cloud Clipboard and Clipboard History
 * Formats). Electron writes a format of that name with the words or the
 * picture, in the one write.
 */
const KEEP_OUT = ['CanIncludeInClipboardHistory', 'CanUploadToCloudClipboard', 'ExcludeClipboardContentFromMonitorProcessing'];
export const keepOutType = (name) => `electron application/osclipboard;format="${name}"`;

/**
 * `adapter`, with everything it writes marked to stay out of the clipboard
 * history: for a check run that has to use the computer's own clipboard.
 */
export function unrecorded(adapter, Item) {
  const marks = () => Object.fromEntries(KEEP_OUT.map((name) => [keepOutType(name), new Blob([new Uint8Array(4)])]));
  const marked = async (item) => {
    const parts = {};
    for (const type of item.types) parts[type] = await item.getType(type);
    return Item({ ...parts, ...marks() });
  };
  return {
    ...adapter,
    write: async (items) => adapter.write(await Promise.all((items || []).map(marked))),
    writeText: async (text) => adapter.write([Item({ 'text/plain': String(text ?? ''), ...marks() })]),
  };
}
