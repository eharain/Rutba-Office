// A PDF window's calls, on their way to the server.
//
// The window draws a PDF from bytes the page holds. The person's process on
// the server has a copy to work on, and may let it go when there are too many
// or when it stops. So the names the window knows its PDFs by are the page's
// own. When the server says one is gone it is sent again, opened with the
// password it was opened with, and the call is made once more.

import { nameOf } from './dialogs.js';

function joined(pieces) {
  if (pieces.length === 1) return pieces[0];
  const all = new Uint8Array(pieces.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of pieces) { all.set(p, at); at += p.length; }
  return all;
}

/**
 * @param {object} page
 * @param {(group: string, name: string, payload: object) => Promise<any>} page.call  a call to the server
 * @param {({ path: string }) => Promise<{ bytes: Uint8Array, stat: object }>} page.readFile  a file, whole
 * @param {(id: string, as: string) => Promise<void>} page.print  the browser's print window
 * @param {(file: File, why?: string) => void} page.toComputer  a file My files cannot take, saved with the browser's downloads
 * @param {(path: string) => void} page.made  told of each new file in My files
 */
export function pdfPage({ call, readFile, print, toComputer, made }) {
  /**
   * The page's name for an open PDF -> what it takes to open it again.
   * `pieces` are its bytes: a comment adds one at the end and shares the rest.
   * `at` is the server's name for it now.
   */
  const open = new Map();
  /** Reduce File Size's token, by the page's name for it -> what its first step was asked, and the server's name. */
  const plans = new Map();
  /** The version of each file of My files as this window last read or wrote it. */
  const versions = new Map();
  let last = null;
  let count = 0;

  const add = (one) => {
    count += 1;
    const id = `d${count}`;
    open.set(id, one);
    return id;
  };
  const at = (id) => open.get(id)?.at ?? String(id);
  const pageName = (serverId) => [...open].find(([, one]) => one.at === serverId)?.[0] ?? serverId;

  /** What the window asked, in the server's names. */
  const sent = (name, args) => {
    const out = { ...args };
    for (const k of ['id', 'source']) if (k in out) out[k] = at(out[k]);
    if (out.sources) out.sources = out.sources.map(at);
    for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k];
    if (out.pages) out.pages = out.pages.map((p) => ({ ...p, source: at(p.source) }));
    if (out.token) out.token = plans.get(out.token)?.at ?? out.token;
    if (out.images && (name === 'redact' || name === 'redactPreview')) out.images = Object.fromEntries(Object.entries(out.images).map(([id, v]) => [at(id), v]));
    return out;
  };
  const named = (args) => [...new Set([args.id, args.source, ...(args.sources || []), ...(args.pages || []).map((p) => p.source)])].filter((id) => open.has(id));

  const openedAs = async (one) => {
    if (one.from) {
      try {
        return await call('pdf', 'open', one.from);
      } catch (err) {
        // Saved again, moved or shared no longer since it was read: what this window shows is what it goes on with.
        if (!['conflict', 'not-found', 'forbidden'].includes(err?.code)) throw err;
        one.from = null;
      }
    }
    return call('pdf', 'open', { bytes: joined(one.pieces), name: one.name });
  };

  /** Sent and opened again. Two calls that find it gone wait for the same one. */
  const again = (one, was) => {
    if (one.at !== was) return one.coming;
    one.coming ||= (async () => {
      try {
        call('pdf', 'close', { id: was }).catch(() => {});
        const { id } = await openedAs(one);
        if (one.password !== null) await call('pdf', 'unlock', { id, password: one.password });
        one.at = id;
      } finally {
        one.coming = null;
      }
    })();
    return one.coming;
  };

  const ask = async (name, args, group = 'pdf') => {
    const plan = plans.get(args.token);
    const asked = named(plan ? plan.args : args).map((id) => [open.get(id), open.get(id).at]);
    try {
      return await call(group, name, sent(name, args));
    } catch (err) {
      if (err?.code !== 'pdf-gone') throw err;
      if (!asked.length) throw err;
      for (const [one, was] of asked) await again(one, was);
      if (plan) plan.at = (await call('pdf', 'compressPlan', sent('compressPlan', plan.args))).token;
      return call(group, name, sent(name, args));
    }
  };

  /** Written where the person chose. One larger than My files takes is never lost: it goes to their own computer. */
  const written = async (name, args) => {
    if (!args.path) return ask(name, args);
    const base = versions.get(args.path);
    let why = null;
    const { bytes = null, large, ...said } = await ask(name, { ...args, ...(base ? { base } : {}) }).catch((err) => {
      if (err?.code !== 'full') throw err;
      why = err.message;
      return ask(name, { ...args, path: undefined });
    });
    if (bytes) {
      toComputer(new File([bytes], nameOf(args.path), { type: 'application/pdf' }), why);
      return { ...said, path: null };
    }
    if (said.version) versions.set(said.path, said.version);
    if (said.path !== args.path) made(said.path);
    return said;
  };

  /** A comment or a form's value: the file as it is now is a PDF of its own, and the one before it stays for Undo. */
  const changed = async (name, args) => {
    const one = open.get(args.id);
    const { tail, bytes, id, ...said } = await ask(name, args);
    const pieces = tail ? [...one.pieces, tail] : [bytes];
    return { ...said, id: add({ ...one, from: null, pieces, at: id, coming: null }), bytes: joined(pieces) };
  };

  return {
    pdf: {
      open: async ({ path = null, bytes = null, name = '' }) => {
        const read = bytes ? { bytes } : last?.path === path ? last : await readFile({ path });
        last = null;
        const version = read.stat?.version;
        const one = {
          name: name || nameOf(path),
          pieces: [read.bytes],
          from: version && path?.startsWith('/f/') ? { path, version } : null,
          password: null,
          coming: null,
        };
        const said = await openedAs(one);
        one.at = said.id;
        return { ...said, id: add(one) };
      },
      unlock: async ({ id, password }) => {
        const said = await ask('unlock', { id, password });
        if (!said.wrong) open.get(id).password = password;
        return { ...said, id };
      },
      close: async ({ id }) => {
        const one = open.get(id);
        open.delete(id);
        return one ? call('pdf', 'close', { id: one.at }) : { closed: true };
      },
      annotations: (args) => ask('annotations', args),
      fields: (args) => ask('fields', args),
      navigation: (args) => ask('navigation', args),
      matchQuads: (args) => ask('matchQuads', args),
      annotate: (args) => changed('annotate', args),
      fill: (args) => changed('fill', args),
      redactPlan: async (args) => (await ask('redactPlan', args)).map((row) => ({ ...row, source: pageName(row.source) })),
      redactPreview: (args) => ask('redactPreview', args),
      compressPlan: async (args) => {
        const said = await ask('compressPlan', args);
        plans.clear();
        plans.set('plan', { args, at: said.token });
        return { ...said, token: 'plan' };
      },
      compress: async (args) => {
        try { return await written('compress', args); } finally { plans.clear(); }
      },
      assemble: (args) => written('assemble', args),
      redact: (args) => written('redact', args),
      printPages: async (args) => {
        const said = await ask('printPages', args);
        await print(said.print, said.as);
        return { ok: true };
      },
    },
    /** A file of the person's own that was put into My files, and which version of it that is. */
    kept: ({ path, version }) => { if (version) versions.set(path, version); },
    read: async ({ path }) => {
      const got = await readFile({ path });
      last = { path, ...got };
      if (got.stat?.version) versions.set(path, got.stat.version);
      return got;
    },
    /** The copy of unsaved work is put together on the server, from the pages as they stand. */
    keepCopy: ({ path, name, pages, title }) => {
      const base = versions.get(path);
      return ask('keepCopy', { name, pages, ...(title ? { title } : {}), ...(path ? { path } : {}), ...(base ? { base } : {}) }, 'doc');
    },
    readCopy: async (args) => {
      const copy = await call('doc', 'readCopy', args);
      if (copy.path && copy.version) versions.set(copy.path, copy.version);
      return copy;
    },
  };
}
