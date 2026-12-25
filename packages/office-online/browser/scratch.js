// The file a film is written to while it is being made.
//
// The browser keeps such files for a site by itself, on this computer: they
// are not in anyone's folders, and the server never sees them. Each page has
// a folder of its own for as long as it is open. What a page that was closed
// left behind goes when the next one opens.

const ROOT = 'rutba-office-scratch';
const NO_ROOM = 'There is no room left in this browser for the film. Free some space on this computer, or choose a smaller size.';
const NOT_HERE = 'This browser cannot keep a film while it is being made. Use Chrome, Edge or Firefox, up to date.';

const held = new Map(); // '/scratch/1/film.mp4' -> { handle, out, size }
let made = 0;
let mine = null;

const said = (message, code) => Object.assign(new Error(message), { name: 'OfficeError', code });
const top = async () => (await navigator.storage.getDirectory()).getDirectoryHandle(ROOT, { create: true });
const lockOf = (id) => `${ROOT}-${id}`;

/** This page's folder. Its lock is taken before the folder is there, and the browser lets go of it with the page. */
function folder() {
  mine ||= (async () => {
    if (!navigator.storage?.getDirectory || !navigator.locks || !globalThis.FileSystemFileHandle?.prototype.createWritable) throw said(NOT_HERE, 'unsupported');
    const id = crypto.randomUUID();
    await new Promise((ready, failed) => { navigator.locks.request(lockOf(id), () => { ready(); return new Promise(() => {}); }).catch(failed); });
    return (await top()).getDirectoryHandle(id, { create: true });
  })();
  mine.catch(() => { mine = null; });
  return mine;
}

/** The folders of pages that are gone. */
export async function sweepScratch() {
  if (!navigator.storage?.getDirectory || !navigator.locks) return;
  const root = await top();
  const ids = [];
  for await (const id of root.keys()) ids.push(id);
  for (const id of ids) await navigator.locks.request(lockOf(id), { ifAvailable: true }, (lock) => (lock ? root.removeEntry(id, { recursive: true }) : null)).catch(() => {});
}

export const isScratch = (p) => typeof p === 'string' && p.startsWith('/scratch/');
const entry = (at) => held.get(at) || (() => { throw said('That file is no longer here.', 'not-found'); })();

/** Written bytes are only in the file once it is closed. It opens again with what it had. */
const closed = async (row) => {
  const { out } = row;
  row.out = null;
  await out?.close();
  return row;
};

async function write(row, position, bytes) {
  try {
    row.out ||= await row.handle.createWritable({ keepExistingData: true });
    await row.out.write({ type: 'write', position, data: bytes });
  } catch (err) {
    if (err?.name === 'QuotaExceededError') throw said(NO_ROOM, 'no-space');
    throw err;
  }
  row.size = Math.max(row.size, position + bytes.byteLength);
  return { size: row.size };
}

/** The file as it is now. It can be read for as long as it is not written to again or dropped. */
export async function scratchFile(at) {
  try {
    return await (await closed(entry(at))).handle.getFile();
  } catch (err) {
    throw err?.name === 'QuotaExceededError' ? said(NO_ROOM, 'no-space') : err;
  }
}

export const scratchThere = (at) => held.has(at);

export const scratchCalls = {
  temp: async ({ ext = 'tmp', bytes = null } = {}) => {
    made += 1;
    const name = `${made}.${String(ext).replace(/[^a-z0-9]/gi, '').slice(0, 8) || 'tmp'}`;
    const row = { handle: await (await folder()).getFileHandle(name, { create: true }), name, out: null, size: 0 };
    const at = `/scratch/${made}/${name}`;
    held.set(at, row);
    if (bytes?.byteLength) await write(row, 0, bytes);
    return { path: at };
  },
  append: async ({ path, bytes }) => { const row = entry(path); return write(row, row.size, bytes); },
  patch: async ({ path, offset, bytes }) => write(entry(path), offset, bytes),
  /** Only ever shorter: what was written after a point that still holds is let go. */
  cut: async ({ path, size }) => {
    const row = entry(path);
    if (!(size >= 0 && size <= row.size)) throw said('A file is only cut shorter.', 'bad-request');
    row.out ||= await row.handle.createWritable({ keepExistingData: true });
    await row.out.truncate(size);
    row.size = size;
    return { size };
  },
  dropTemp: async ({ path }) => {
    const row = held.get(path);
    if (!row) return { dropped: false };
    held.delete(path);
    await row.out?.abort().catch(() => {});
    await (await folder()).removeEntry(row.name).catch(() => {});
    return { dropped: true };
  },
};
