// Names and tokens.
//
// A window never names a path. It holds tokens: where a file is, said as an
// opaque id the storage part resolves for one person, with the file's name
// behind it so that a title bar has something to show. Only the id counts.

import { randomBytes } from 'node:crypto';
import { refuse, NOT_THERE } from './errors.js';

const ID = /^[A-Za-z0-9_-]{1,200}$/;
export const isId = (v) => typeof v === 'string' && ID.test(v);

/** 128 bits nobody can guess, fit for an address and a folder's name on any system. */
export const randomId = () => randomBytes(16).toString('hex');

export const NAME_MOST = 200;

/**
 * A file's name as it may be kept: no separators, no control characters, no
 * marks that turn text round to disguise an ending, never `.` or `..`.
 */
export function cleanName(name, fallback = 'Document') {
  let out = String(name ?? '').toWellFormed().normalize('NFC')
    .replace(/[\u0000-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069/\\]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/[. ]+$/, '');
  if (!out || /^\.+$/.test(out)) out = fallback;
  const ext = extOf(out);
  if (out.length > NAME_MOST) out = `${[...out.slice(0, NAME_MOST - ext.length - 2)].join('').toWellFormed()}${ext ? `.${ext}` : ''}`;
  return out;
}

/** The ending of a name, in small letters and without its dot. */
export const extOf = (name) => /\.([A-Za-z0-9]{1,8})$/.exec(String(name ?? ''))?.[1]?.toLowerCase() || '';

const RESERVED = /^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i;

/** The same name as it can be written to this computer's disk: what a scratch copy is called. */
export function diskName(name) {
  let out = cleanName(name).replace(/[<>:"|?*]/g, '_');
  const ext = extOf(out);
  const stem = ext ? out.slice(0, -ext.length - 1) : out;
  let short = '';
  for (const c of stem) {
    if (Buffer.byteLength(short + c) > 110) break;
    short += c;
  }
  out = `${short.trim() || 'Document'}${ext ? `.${ext}` : ''}`;
  return RESERVED.test(out) ? `_${out}` : out;
}

const say = (kind, id, name) => `/${kind}/${id}/${String(name)}`;
export const fileToken = (id, name) => say('f', id, name);
/** A file still to be made: in a folder, or with none in the person's own top one. */
export const newToken = (name, folder = null) => (folder ? say('new', folder, name) : `/new/${name}`);
export const tempToken = (id, name) => say('t', id, name);
export const keptToken = (id, name) => say('r', id, name);
/** An earlier version of a file, opened to be read. */
export const versionToken = (id, version, name) => `/v/${id}/${encodeURIComponent(version)}/${name}`;

/**
 * What a token says: `{ kind: 'f' | 'v' | 'new' | 'r' | 't', id, name, version, folder }`. Anything else, a
 * path of the server's above all, is refused with the answer a file that is not there gets.
 */
export function readToken(token, kinds) {
  const bad = () => refuse('not-found', NOT_THERE);
  if (typeof token !== 'string' || token.length > 1200 || !token.startsWith('/')) bad();
  const [, kind, ...rest] = token.split('/');
  if (!kinds.includes(kind)) bad();
  if (kind === 'new') {
    const folder = rest.length === 2 ? rest.shift() : null;
    if (rest.length !== 1 || !rest[0] || (folder !== null && !isId(folder))) bad();
    return { kind, folder, name: cleanName(rest[0]) };
  }
  if (!isId(rest[0])) bad();
  if (kind === 'v') {
    if (rest.length !== 3) bad();
    let version = null;
    try { version = decodeURIComponent(rest[1]); } catch { bad(); }
    if (!version || version.length > 200) bad();
    return { kind, id: rest[0], version, name: cleanName(rest[2]) };
  }
  if (rest.length > 2) bad();
  return { kind, id: rest[0], name: cleanName(rest[1] || 'Document') };
}
