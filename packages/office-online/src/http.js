// The addresses the online version answers, and who may ask.
//
// The order matters: is the request for us, does it come from our own pages,
// who is asking; and only then is a body read, up to its limit. Nothing here
// opens a file by a name it was sent: the program's files are a list made when
// the server starts, and everything else is found on the person's own desk.

import fs from 'node:fs';
import path from 'node:path';
import { createHash, randomBytes } from 'node:crypto';
import { promisify } from 'node:util';
import { gzip } from 'node:zlib';
import { wayBack } from './callers.js';
import { calls, fileOf, makeBlank, makeNewest, makePdf, openerOf, recentFiles, throwAway, upload } from './calls.js';
import { DESKTOP_ONLY, NOT_THERE, OnlineError, STATUS, isKnown, refuse } from './errors.js';
import { cleanName, extOf, fileToken, isId, readToken, versionToken } from './names.js';
import { HELD_CSP, PAGE_CSP, WORKER_CSP, editPage, messagePage, printCsp, printPage, sourcePage, startPage } from './pages.js';
import { APPS, appForName, bigCalls, contractFor, rowFor } from './policy.js';
import { limiter } from './rate.js';
import { turnOf } from './turns.js';
import { PARCEL, unpack } from './wire.js';

const zipped = promisify(gzip);
const JSON_TYPE = 'application/json; charset=utf-8';
const HTML = 'text/html; charset=utf-8';
const LINES = 'application/x-ndjson; charset=utf-8';
const TYPES = {
  '.html': HTML,
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': JSON_TYPE,
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.woff2': 'font/woff2',
  '.wasm': 'application/wasm',
};
/** What a file may hold that a page shows. Anything else is only ever a download. */
const SHOWN = /^(image\/(png|jpeg|gif|webp|avif|bmp|svg\+xml|x-icon|tiff)|font\/(ttf|otf|woff|woff2))$/;
const JOIN = /^\/join\/([A-Za-z0-9_-]{1,100})$/;
/** A file by its id alone, for a link of another program. The last two are how the business apps wrote theirs. */
const OPEN = /^\/(?:open|docs|sheets)\/([A-Za-z0-9_-]{1,200})$/;
/** What a page of a listed site may ask for with the browser's own request. */
const CALLED = new Set(['/api/blank', '/api/pdf']);
const DAY = 24 * 60 * 60 * 1000;
const LOOPBACK = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1']);
export const isLoopbackName = (host) => ['127.0.0.1', 'localhost', '[::1]', '::1'].includes(String(host).toLowerCase());

const own = { 'cross-origin-opener-policy': 'same-origin', 'permissions-policy': 'camera=(), microphone=(), display-capture=(), geolocation=(), payment=(), usb=()' };

/** A person's id: who vouches for them and what that issuer calls them, and nothing they could change. */
export const idOf = ({ issuer, subject }) => createHash('sha256').update(JSON.stringify([issuer, subject])).digest('hex');
const isKey = (v) => typeof v === 'string' && v.length > 0 && v.length <= 500;

/** A name for `Content-Disposition`, in both the forms browsers read. */
const attachment = (name) => `attachment; filename="${cleanName(name).replace(/[^\x20-\x7e]|["\\%]/g, '_')}"; filename*=UTF-8''${encodeURIComponent(cleanName(name)).replace(/[!'()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`)}`;

/** The program's files: a list of what is there, by the address each has. */
export function programFiles(folders) {
  const files = new Map();
  for (const { folder, at } of folders) {
    if (!folder || !fs.existsSync(folder)) continue;
    for (const e of fs.readdirSync(folder, { recursive: true, withFileTypes: true })) {
      if (!e.isFile() || e.name === 'index.html' || e.name.endsWith('.cjs')) continue;
      const file = path.join(e.parentPath, e.name);
      const stat = fs.statSync(file);
      const name = at + path.relative(folder, file).split(path.sep).join('/');
      files.set(name, { file, type: TYPES[path.extname(e.name).toLowerCase()] || 'application/octet-stream', tag: `"${stat.size.toString(36)}-${Math.trunc(stat.mtimeMs).toString(36)}"`, kept: /(^|\/)chunks\//.test(name), small: null });
    }
  }
  return files;
}

export function httpFor(office) {
  const { mount, limits } = office;
  const developing = office.identity.development === true;
  /** Invitation links that were not good, by who tried them. */
  const wrongLinks = limiter({ most: 20, ms: 10 * 60 * 1000 });

  const send = (res, status, headers, body = null) => {
    if (res.headersSent || res.destroyed) return res.destroy();
    res.writeHead(status, {
      'x-content-type-options': 'nosniff',
      'referrer-policy': 'no-referrer',
      'cross-origin-resource-policy': 'same-origin',
      'cache-control': 'no-store',
      ...(body === null ? {} : { 'content-length': Buffer.byteLength(body) }),
      ...headers,
    });
    return res.end(body ?? undefined);
  };
  const json = (res, value, status = 200) => send(res, status, { 'content-type': JSON_TYPE }, JSON.stringify(value));
  const html = (res, text, status = 200, headers = {}) => send(res, status, { 'content-type': HTML, 'content-security-policy': PAGE_CSP, 'x-frame-options': 'DENY', ...own, ...headers }, text);

  const sayError = (req, res, err, asPage) => {
    let known = err;
    if (!isKnown(err)) {
      office.log(`${req.method} ${String(req.url).split('?')[0].replace(/(\/join\/).*/, '$1...')}: ${err?.stack || err}`);
      known = new OnlineError('failed', 'That did not work. Try again.');
    }
    const status = STATUS[known.code] || 500;
    // A body that was not read to its end is not left waiting on the connection.
    if (!req.complete) res.setHeader('connection', 'close');
    if (asPage) html(res, messagePage({ title: 'Rutba Office', message: known.message }), status);
    else json(res, { error: { code: known.code, message: known.message } }, status);
    if (!req.complete) req.resume().on('error', () => {});
  };

  /** The site's own address, or a refusal. In development it is only ever this computer's own. */
  const ours = (req) => {
    const host = String(req.headers.host || '');
    if (developing) {
      const name = host.replace(/:\d+$/, '');
      if (!isLoopbackName(name) || !LOOPBACK.has(req.socket.remoteAddress)) refuse('forbidden', 'This server answers this computer only.');
    }
    return office.origin || `http://${host}`;
  };

  /** Asked by a page of ours: another site can neither send the header nor hide where it is. */
  const fromUs = (req, site, listed = false) => {
    const { origin } = req.headers;
    if (origin !== undefined && origin !== site && !listed) refuse('forbidden', 'This request came from another site.');
    const from = req.headers['sec-fetch-site'];
    if (from !== undefined && from !== 'same-origin' && !listed) refuse('forbidden', 'This request came from another site.');
    if (!req.headers['x-office-window'] && !req.headers['x-office-request']) refuse('forbidden', 'This request did not come from the program.');
  };
  /** Pictures, downloads and pages to print are asked for by the browser itself, which says from where but sends no header of ours. */
  const notAcross = (req, also = []) => {
    const from = req.headers['sec-fetch-site'];
    if (from !== undefined && from !== 'same-origin' && !also.includes(from)) refuse('forbidden', 'This request came from another site.');
  };

  /** Who is asking, or null. `until` is kept with the request, for the one that stays open. */
  const personOf = async (req, res) => {
    const who = await office.part('identity').who({ req, res });
    if (!who || (who.until !== undefined && who.until !== null && who.until <= Date.now())) return null;
    if (!isKey(who.issuer) || !isKey(who.subject)) throw new Error('identity.who gave a person without an issuer and a subject');
    req.until = who.until ?? null;
    return Object.freeze({ id: idOf(who), issuer: who.issuer, subject: who.subject, name: String(who.name || '').slice(0, 200) });
  };
  const deskOf = async (req, res) => {
    const person = await personOf(req, res);
    if (!person) {
      office.hush(String(req.headers['x-office-window'] || ''));
      refuse('sign-in', 'You are signed out. Sign in again to go on.');
    }
    return office.deskFor(person);
  };

  /** The body, up to `most` bytes. */
  const bodyOf = (req, most) => new Promise((resolve, reject) => {
    const large = () => new OnlineError('too-large', `That is more than the ${Math.round(most / 1048576) || 1} MB the server takes at once.`);
    if (Number(req.headers['content-length']) > most) return reject(large());
    if (req.headers['content-encoding']) return reject(new OnlineError('bad-request', 'The server does not read packed requests.'));
    const parts = [];
    let size = 0;
    req.on('data', (part) => {
      size += part.length;
      if (size > most) {
        req.removeAllListeners('data');
        reject(large());
      } else parts.push(part);
    });
    req.on('end', () => resolve(Buffer.concat(parts, size)));
    req.on('error', reject);
    req.on('close', () => reject(new OnlineError('bad-request', 'The request stopped before its end.')));
    return undefined;
  });
  const jsonOf = async (req) => {
    const text = (await bodyOf(req, 64 * 1024)).toString('utf8');
    let value = null;
    try { value = text ? JSON.parse(text) : {}; } catch { /* said below */ }
    if (!value || typeof value !== 'object' || Array.isArray(value)) refuse('bad-request', 'The request could not be read.');
    return value;
  };

  /** A big body holds a place while it is read, so a person cannot fill the memory with halves of requests. */
  const reading = async (desk, req, most) => {
    if ((desk.reading || 0) >= 8) refuse('too-many', 'Too many things are being sent at once. Try again in a moment.');
    desk.reading = (desk.reading || 0) + 1;
    try {
      return await bodyOf(req, most);
    } finally {
      desk.reading -= 1;
    }
  };

  const windowIn = (desk, req) => desk.windowOf(String(req.headers['x-office-window'] || ''));

  const program = async (req, res, name) => {
    const item = office.files.get(name);
    if (!item) refuse('not-found', 'There is nothing here.');
    const headers = { 'content-type': item.type, etag: item.tag, vary: 'accept-encoding', 'cache-control': item.kept ? 'public, max-age=31536000, immutable' : 'no-cache', 'content-security-policy': WORKER_CSP[name] || PAGE_CSP };
    if (req.headers['if-none-match'] === item.tag) return send(res, 304, headers);
    const body = await fs.promises.readFile(item.file);
    if (/\bgzip\b/.test(String(req.headers['accept-encoding'])) && /javascript|css|json|svg|wasm/.test(item.type)) {
      item.small ||= zipped(body, { level: 6 });
      return send(res, 200, { ...headers, 'content-encoding': 'gzip' }, await item.small);
    }
    return send(res, 200, headers, body);
  };

  /** `?once=1` is for a page that asks now and then: what is waiting for it, and no more. */
  const events = (req, res, desk, query) => {
    const win = windowIn(desk, req);
    const asks = query.get('once') === '1';
    res.writeHead(200, { 'content-type': LINES, 'cache-control': 'no-store', 'x-content-type-options': 'nosniff', 'x-accel-buffering': 'no' });
    const line = (m) => {
      if (res.destroyed) return;
      res.write(`${JSON.stringify(m)}\n`);
      // A page that does not read is not written to for ever.
      if (res.writableLength > 1024 * 1024) res.destroy();
    };
    const beat = setInterval(() => line({ event: 'online:ping' }), 15000);
    const stream = { send: line, end: () => res.end(), asks };
    // The page asks for its line again at once. Whoever has renewed the session by then gets it.
    const over = req.until === null ? null : setTimeout(stream.end, Math.min(req.until - Date.now(), 2 ** 31 - 1));
    res.on('close', () => {
      clearInterval(beat);
      clearTimeout(over);
      desk.unheard(win, stream);
    });
    line({ event: 'online:ready' });
    desk.listen(win, stream);
    if (asks) res.end();
  };

  const row = ({ id, kind, name, folder = null, size = 0, modified = null, may = 'view', owner = null, shared = false }) => ({
    id, kind, name, folder, modified, may, owner, shared: Boolean(shared),
    ...(kind === 'folder' ? {} : { path: fileToken(id, name), app: appForName(name), size }),
  });
  const rows = ({ nodes, next }) => ({ nodes: nodes.map(row), next: next || null });
  const drive = () => office.part('storage');
  /** A call the storage may be without. What it lacks is not on the page, and is not there when asked for. */
  const has = (name) => drive()[name] || refuse('not-found', 'There is nothing here.');
  /** The folder a file is in, for a save beside it: the top one when it is nowhere, or where the person may not put a file. */
  const besideFolder = async (person, token) => {
    try {
      const read = readToken(token, ['f', 'v', 'new']);
      const folder = read.kind === 'new' ? read.folder : (await drive().stat({ person, id: read.id })).folder;
      const there = folder && await drive().stat({ person, id: folder });
      if (there && there.may !== 'view') return there;
    } catch (err) {
      if (!['not-found', 'forbidden', 'bad-request'].includes(err.code)) throw err;
    }
    return drive().root({ person });
  };
  /** The same for sharing, which a page has whole or not at all. */
  const sharing = () => (office.shares ? drive() : refuse('not-found', 'There is nothing here.'));
  /** An invitation, by its secret. Somebody who keeps trying ones that are no good is stopped for a while. */
  const invited = async (person, secret, call) => {
    if (wrongLinks.full(person.id)) refuse('too-many', 'There were too many tries. Wait a few minutes and try again.');
    try {
      return await sharing()[call]({ person, secret: String(secret || '').slice(0, 100) });
    } catch (err) {
      if (err.code === 'not-found') wrongLinks.take(person.id);
      throw err;
    }
  };
  const sharingOf = async (person, id) => {
    const { people, links } = await sharing().sharing({ person, id });
    return {
      people: people.map((p) => ({ id: p.id, name: p.name, may: p.may, at: p.at, from: p.from ? { id: p.from.id, name: p.from.name } : null })),
      links: links.map((l) => ({ id: l.id, may: l.may, made: l.made, until: l.until })),
    };
  };
  const mayIn = (v) => (v === 'view' || v === 'edit' ? v : refuse('bad-request', 'The request could not be read.'));
  const idIn = (v) => (isId(v) ? v : refuse('not-found', NOT_THERE));
  const nameIn = (v, fallback) => (typeof v === 'string' && v.trim() ? cleanName(v, fallback) : refuse('bad-request', 'Give it a name first.'));

  const get = {
    '/api/start': async (req, res, desk) => {
      const apps = await Promise.all(Object.entries(APPS).map(async ([id, { name, make }]) => {
        try {
          await desk.mayUse(id);
          return { id, name, make, may: true };
        } catch (err) {
          if (err.code !== 'forbidden') throw err;
          return { id, name, make, may: false, message: err.message };
        }
      }));
      const kept = await calls.doc.recoverable({ desk });
      const top = await drive().root({ person: desk.person });
      const offers = Object.fromEntries(['find', 'shared', 'makeFolder', 'rename', 'move', 'trash', 'quota'].map((name) => [name, Boolean(drive()[name])]));
      offers.sharing = office.shares;
      const signOut = await office.part('identity').signOut?.({ req });
      json(res, { person: { name: desk.person.name }, signOut: signOut ? String(signOut) : null, apps, top: row(top), drive: offers, recovery: kept.map((k) => ({ ...k, app: Object.keys(APPS).find((a) => APPS[a].kind === k.kind) })), version: office.version, development: developing, limits: { file: limits.file } });
    },
    '/api/files': async (req, res, desk, query) => {
      const { person } = desk;
      const page = { person, cursor: query.get('after') || null, limit: 100 };
      const within = query.get('in');
      const wanted = (query.get('q') || '').trim().slice(0, 200);
      if (wanted) return json(res, rows(await has('find')({ ...page, query: wanted })));
      if (within === 'recent') return json(res, { nodes: (await recentFiles(desk)).map(({ file, at }) => ({ ...row(file), at })), next: null });
      if (within === 'shared') return json(res, rows(await has('shared')(page)));
      if (within === 'trash') return json(res, rows(await has('trashed')(page)));
      if (within) refuse('not-found', 'There is nothing here.');
      const given = query.get('folder');
      const beside = query.get('beside');
      const folder = await (given ? drive().stat({ person, id: idIn(given) }) : beside ? besideFolder(person, beside) : drive().root({ person }));
      if (folder.kind !== 'folder') refuse('not-found', NOT_THERE);
      const said = await drive().list({ ...page, folder: folder.id });
      return json(res, { ...rows(said), folder: row(folder), path: said.path.map(({ id, name }) => ({ id, name })) });
    },
    '/api/named': async (req, res, desk, query) => {
      const { person } = desk;
      const given = query.get('folder');
      const folder = given ? idIn(given) : (await drive().root({ person })).id;
      const there = await drive().named({ person, folder, name: nameIn(query.get('name')) });
      json(res, { node: there ? row(there) : null });
    },
    // Whether a file is still there, and how large it is: what a page that reads files itself asks before it fetches one.
    '/api/stat': async (req, res, desk, query) => {
      const said = readToken(query.get('file'), ['f']);
      const file = await fileOf(desk, said.id);
      // The page made this name from another one, a film's captions from the film: that file is not there.
      if (extOf(said.name) !== extOf(file.name)) refuse('not-found', NOT_THERE);
      return json(res, row(file));
    },
    '/api/space': async (req, res, desk) => {
      const { used, total } = await has('quota')({ person: desk.person });
      json(res, { used, total: total ?? null });
    },
    '/api/sharing': async (req, res, desk, query) => json(res, await sharingOf(desk.person, idIn(query.get('id')))),
    '/api/versions': async (req, res, desk, query) => {
      const { id, name } = readToken(query.get('file'), ['f']);
      const versions = await office.part('storage').versions({ person: desk.person, id });
      json(res, { versions: versions.map((v, i) => ({ path: i ? versionToken(id, v.version, name) : fileToken(id, name), at: v.at, by: v.by || null, size: v.size, current: i === 0 })) });
    },
    '/api/events': events,
    '/api/download': async (req, res, desk, query) => {
      const { id, version = null } = readToken(query.get('file'), ['f', 'v']);
      const fetched = desk.fetching();
      try {
        const { file, bytes } = await office.part('storage').open({ person: desk.person, id, version });
        send(res, 200, { 'content-type': 'application/octet-stream', 'content-disposition': attachment(file.name), 'content-security-policy': HELD_CSP, 'x-office-version': encodeURIComponent(version || file.version) }, bytes);
      } catch (err) {
        fetched();
        throw err;
      }
      // Its place is taken until the last of it has gone, and while storage is still reading for a person who left.
      if (res.destroyed || res.writableFinished) fetched();
      else res.on('close', fetched);
    },
  };

  const post = {
    '/api/window': async (req, res, desk) => {
      const { app, file = null } = await jsonOf(req);
      const win = await desk.openWindow(app);
      let kept = null;
      if (typeof file === 'string' && file.startsWith('/f/')) {
        const { id } = readToken(file, ['f']);
        const entry = desk.recoverable().find((e) => desk.scratch.sourceOf(e)?.id === id);
        if (entry) kept = { file: desk.scratch.keptTokenOf(entry), at: entry.at, name: entry.name };
      }
      json(res, { id: win.id, contract: contractFor(win.app), kept, version: office.version, person: { name: desk.person.name }, limits: { file: limits.file, call: limits.call, big: bigCalls(win.app) } });
    },
    '/api/window/leave': async (req, res, desk) => {
      await desk.leave(windowIn(desk, req));
      json(res, {});
    },
    '/api/window/close': async (req, res, desk) => {
      await desk.shut(windowIn(desk, req));
      json(res, {});
    },
    '/api/discard': async (req, res, desk) => {
      const { file } = await jsonOf(req);
      await calls.doc.discardRecovery({ desk }, { file });
      json(res, {});
    },
    '/api/blank': async (req, res, desk) => {
      const { app, name, folder = null } = await jsonOf(req);
      if (typeof app !== 'string' || !Object.hasOwn(APPS, app) || !APPS[app].make) refuse('bad-request', `Say which app the file is for: ${Object.keys(APPS).filter((a) => APPS[a].make).join(' or ')}.`);
      const made = await makeBlank(desk, app, nameIn(name), folder === null ? null : idIn(folder));
      json(res, { ...made, app, path: fileToken(made.id, made.name), open: `${ours(req)}${mount}/open/${made.id}` });
    },
    '/api/pdf': async (req, res, desk) => {
      const id = idIn((await jsonOf(req)).id);
      const { id: folder } = await besideFolder(desk.person, fileToken(id, 'Document'));
      json(res, await makePdf(desk, id, folder));
    },
    '/api/folder': async (req, res, desk) => {
      const { folder, name } = await jsonOf(req);
      json(res, row(await has('makeFolder')({ person: desk.person, folder: idIn(folder), name: nameIn(name, 'Folder') })));
    },
    '/api/rename': async (req, res, desk) => {
      const { id, name } = await jsonOf(req);
      const rename = has('rename');
      const { kind, name: old } = await drive().stat({ person: desk.person, id: idIn(id) });
      let next = nameIn(name, old);
      // The ending says which app opens a file, so it stays when only the name was typed.
      if (kind === 'file' && extOf(old) && extOf(next) !== extOf(old)) next = cleanName(`${next}.${extOf(old)}`);
      json(res, row(await rename({ person: desk.person, id, name: next })));
    },
    '/api/move': async (req, res, desk) => {
      const { id, folder } = await jsonOf(req);
      json(res, row(await has('move')({ person: desk.person, id: idIn(id), folder: idIn(folder) })));
    },
    '/api/trash': async (req, res, desk) => {
      const { id } = await jsonOf(req);
      has('trash');
      await throwAway(desk, idIn(id));
      json(res, {});
    },
    '/api/restore': async (req, res, desk) => {
      const { id } = await jsonOf(req);
      json(res, row(await has('restore')({ person: desk.person, id: idIn(id) })));
    },
    '/api/purge': async (req, res, desk) => {
      const { id } = await jsonOf(req);
      await has('purge')({ person: desk.person, id: idIn(id) });
      json(res, {});
    },
    '/api/share': async (req, res, desk) => {
      const { person } = desk;
      const { id, with: other, may } = await jsonOf(req);
      // Only somebody who has accepted: an id that was guessed or kept from before says nothing and gives nothing.
      if (!(await sharing().sharing({ person, id: idIn(id) })).people.some((p) => p.id === other && !p.from)) refuse('not-found', 'That person no longer has this.');
      await sharing().share({ person, id, with: other, may: mayIn(may) });
      json(res, await sharingOf(person, id));
    },
    '/api/unshare': async (req, res, desk) => {
      const { id, with: other } = await jsonOf(req);
      await sharing().unshare({ person: desk.person, id: idIn(id), with: String(other) });
      json(res, await sharingOf(desk.person, id));
    },
    '/api/leave': async (req, res, desk) => {
      const { id } = await jsonOf(req);
      await sharing().leave({ person: desk.person, id: idIn(id) });
      json(res, {});
    },
    '/api/invite': async (req, res, desk) => {
      const { person } = desk;
      const { id, may, days } = await jsonOf(req);
      if (!Number.isInteger(days) || days < 1 || days > 90) refuse('bad-request', 'An invitation is good for 1 to 90 days.');
      const link = await sharing().invite({ person, id: idIn(id), may: mayIn(may), until: Date.now() + days * DAY });
      json(res, { link: `${ours(req)}${mount}/join/${link.secret}`, id: link.id, ...await sharingOf(person, id) });
    },
    '/api/withdraw': async (req, res, desk) => {
      const { id, link } = await jsonOf(req);
      await sharing().withdraw({ person: desk.person, id: idIn(id), link: String(link) });
      json(res, await sharingOf(desk.person, id));
    },
    '/api/invitation': async (req, res, desk) => {
      const { name, kind, may, until, owner, id = null } = await invited(desk.person, (await jsonOf(req)).secret, 'invitation');
      json(res, { name, kind, may, until, owner, id });
    },
    '/api/accept': async (req, res, desk) => json(res, row(await invited(desk.person, (await jsonOf(req)).secret, 'accept'))),
    '/api/version': async (req, res, desk) => {
      const { file } = await jsonOf(req);
      json(res, row(await makeNewest(desk, file)));
    },
    '/api/upload': async (req, res, desk, query) => {
      let name = '';
      try { name = decodeURIComponent(String(req.headers['x-office-name'] || '')); } catch { /* no name */ }
      if (!name) refuse('bad-request', 'The file has no name.');
      const lent = query.get('lent') === '1';
      if (lent) windowIn(desk, req);
      const folder = query.get('folder') ? idIn(query.get('folder')) : null;
      if (!appForName(name)) await upload(desk, name, null);
      await desk.mayUse(appForName(name));
      json(res, await upload(desk, cleanName(name), await reading(desk, req, limits.file), { lent, folder }));
    },
  };

  const call = async (req, res, desk, group, name) => {
    const win = windowIn(desk, req);
    const { turn, heard, without } = turnOf(req);
    win.turns.heard(heard, without);
    /** The answer or the refusal, with the calls finished before it, which the page hands on first. */
    const answered = async (answer) => {
      const [said] = await Promise.allSettled([answer]);
      const after = win.turns.after(turn);
      if (after.length && !res.headersSent) res.setHeader('x-office-after', after.join(' '));
      if (said.status === 'rejected') throw said.reason;
      return send(res, 200, { 'content-type': PARCEL }, said.value);
    };
    // The page asks again when it never got the answer. It is given the first one: nothing is done twice.
    const done = win.turns.answerTo(turn);
    if (done) {
      req.resume();
      return answered(done);
    }
    let run;
    try {
      // Asked before the body is read: a call that is not offered costs nothing.
      const offered = rowFor(group, name, win.app);
      if (!offered || offered.by === 'page') refuse('desktop-only', DESKTOP_ONLY);
      if (win.barred && ['new', 'open', 'recover', 'adopt'].includes(name)) refuse('forbidden', win.barred);
      if (String(req.headers['content-type']) !== PARCEL) refuse('bad-request', 'The request could not be read.');
      const payload = unpack(await reading(desk, req, offered.big ? limits.file + limits.call : limits.call));
      run = () => desk.call(win, group, name, payload);
    } catch (err) {
      // Half a request takes no turn: the page sends the whole of it again.
      if (req.destroyed && !req.complete) throw err;
      run = () => Promise.reject(err);
    }
    return answered(win.turns.take(turn, run));
  };

  /** Asked by a page of a listed site, which the browser then lets read the answer, a refusal too. */
  const fromListed = (req, res, at) => {
    if (!CALLED.has(at)) return false;
    res.setHeader('vary', 'origin');
    if (!office.callers.includes(req.headers.origin)) return false;
    res.setHeader('access-control-allow-origin', req.headers.origin);
    res.setHeader('access-control-allow-credentials', 'true');
    return true;
  };

  /** A link's file: the storage says whether it is there for this person and what it is called, and the name says which app. */
  const openFile = async (res, person, id, query) => {
    const file = await drive().stat({ person, id });
    if (file.kind === 'folder') refuse('not-found', NOT_THERE);
    const to = new URLSearchParams({ app: openerOf(file.name), file: fileToken(file.id, file.name) });
    const back = wayBack(query.get('back'), office.callers);
    if (back) to.set('back', back);
    for (const k of ['lang', 'digits']) if (query.has(k)) to.set(k, query.get(k));
    return send(res, 303, { location: `${mount}/edit?${to}` });
  };

  const answer = async (req, res, at, query) => {
    const site = ours(req);
    const { method } = req;
    const listed = fromListed(req, res, at);
    if (method === 'OPTIONS' && listed) return send(res, 204, { 'access-control-allow-methods': 'POST', 'access-control-allow-headers': 'content-type, x-office-request', 'access-control-max-age': '600' });
    if (method !== 'GET' && method !== 'HEAD' && method !== 'POST') refuse('bad-request', 'The server does not take this kind of request.');
    if (method !== 'POST') {
      const joins = office.shares && JOIN.test(at);
      const opens = OPEN.exec(at)?.[1];
      if (at === '/' || at === '/edit' || joins || opens) {
        const person = await personOf(req, res);
        if (!person) {
          const to = await office.part('identity').signIn?.({ req });
          if (to) return send(res, 303, { location: String(to) });
          refuse('sign-in', 'Sign in to use Rutba Office here.');
        }
        if (opens) return openFile(res, person, opens, query);
        return html(res, at === '/edit' ? editPage(wayBack(query.get('back'), office.callers)) : startPage(joins ? `${mount}/` : ''));
      }
      if (at === '/source') return html(res, sourcePage(office));
      if (office.files.has(at.slice(1))) {
        notAcross(req, ['none']);
        return program(req, res, at.slice(1));
      }
      if (at.startsWith('/blob/')) {
        notAcross(req, ['none']);
        const held = (await deskOf(req, res)).blobs.get(at.slice(6)) || refuse('not-found', NOT_THERE);
        const shown = SHOWN.test(held.type);
        return send(res, 200, { 'content-type': shown ? held.type : 'application/octet-stream', 'content-security-policy': HELD_CSP, 'cache-control': 'private, max-age=3600', ...(shown ? {} : { 'content-disposition': attachment(held.name || 'file') }) }, held.bytes);
      }
      if (at.startsWith('/print/')) {
        notAcross(req);
        const job = (await deskOf(req, res)).prints.get(at.slice(7)) || refuse('not-found', 'These pages are no longer there. Print again.');
        if (job.type === 'application/pdf') return send(res, 200, { 'content-type': job.type, 'content-security-policy': "frame-ancestors 'self'", 'content-disposition': `inline; ${attachment(`${job.name}.pdf`).slice(12)}` }, job.body);
        const nonce = randomBytes(16).toString('base64');
        return send(res, 200, { 'content-type': HTML, 'content-security-policy': printCsp(nonce) }, printPage(job, nonce));
      }
      if (Object.hasOwn(get, at)) {
        if (at === '/api/download') notAcross(req, ['none']);
        else fromUs(req, site);
        return get[at](req, res, await deskOf(req, res), query);
      }
    } else {
      fromUs(req, site, listed);
      if (Object.hasOwn(post, at)) return post[at](req, res, await deskOf(req, res), query);
      const [, api, word, group, name, ...more] = at.split('/');
      if (api === 'api' && word === 'call' && name && !more.length) return call(req, res, await deskOf(req, res), group, name);
    }
    return refuse('not-found', 'There is nothing here.');
  };

  return async (req, res) => {
    let asPage = false;
    try {
      const url = new URL(req.url, 'http://office');
      if (mount && url.pathname === mount) {
        send(res, 308, { location: `${mount}/${url.search}` });
        return;
      }
      if (mount && !url.pathname.startsWith(`${mount}/`)) refuse('not-found', 'There is nothing here.');
      const at = url.pathname.slice(mount.length);
      asPage = req.method === 'GET' && !at.startsWith('/api/') && !at.startsWith('/blob/');
      if (office.closing) refuse('unavailable', 'The server is stopping. Try again in a moment.');
      await answer(req, res, at, url.searchParams);
    } catch (err) {
      sayError(req, res, err instanceof TypeError && err.code === 'ERR_INVALID_URL' ? new OnlineError('bad-request', 'The request could not be read.') : err, asPage);
    }
  };
}
