// Files on the person's own computer, picked or dropped.
//
// They stay in the page under a name of its own, `/local/<number>/<name>`,
// and the server never sees that name. No other page uses the same number, so
// a name kept in a project never finds another file. A picture is read here. A document
// goes up when something is to be done with it: into My files to be opened,
// or lent for as long as one call takes.

const held = new Map(); // '/local/1/a.docx' -> { file, kept }
const PAGE = crypto.randomUUID().slice(0, 8);
let made = 0;

export const isLocal = (p) => typeof p === 'string' && p.startsWith('/local/');

export function holdLocal(file) {
  if (!(file instanceof Blob)) return null;
  made += 1;
  const at = `/local/${PAGE}${made}/${String(file.name || 'file').replace(/[\\/]/g, '-')}`;
  held.set(at, { file, kept: null });
  return at;
}

export const localFile = (at) => held.get(at)?.file || null;

/** The file in My files, sent up the first time it is asked for. */
export function keptLocal(at, send) {
  const row = held.get(at);
  if (!row) return Promise.reject(new Error('That file is no longer here. Choose it again.'));
  row.kept ||= send(row.file).catch((err) => {
    row.kept = null;
    throw err;
  });
  return row.kept;
}
