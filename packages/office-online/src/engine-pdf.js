// The PDF app's half of a person's document engine: the desktop's own PDF
// service (apps/desktop/main/pdf.js), asked for one window at a time.
//
// It runs here and not in the server because a PDF is somebody else's file.
// The page holds the bytes of what it shows. What is read here is a copy to
// work on, so there is a most of them: past it the one not asked for longest
// is let go, and a call that names it is answered `pdf-gone`. The page then
// sends it again (browser/pdf.js).

import fs from 'node:fs';

/** The calls a window may ask for. `leave` is the window's end. */
const NAMES = new Set(['open', 'unlock', 'close', 'assemble', 'printPages', 'annotations', 'annotate', 'fields', 'fill', 'navigation', 'compressPlan', 'compress', 'matchQuads', 'redactPlan', 'redact', 'redactPreview']);

const gone = () => Object.assign(new Error('That PDF is no longer open.'), { code: 'pdf-gone' });

/** A page as it is asked for, and nothing else of what was sent. */
const pageOf = (p) => ({ source: String(p?.source), page: Number(p?.page), rotate: typeof p?.rotate === 'number' ? p.rotate : undefined });

/** What a call names: open files, and the token between Reduce File Size's two steps. */
const named = (args) => [...new Set([args.id, args.source, args.token, ...(args.sources || []), ...(args.pages || []).map((p) => p.source)].filter((v) => v !== undefined && v !== null))];

/** A fault in reading a damaged file is one of the program's words, and says nothing to a person. */
const said = (err) => (/^(Type|Range|Reference|Syntax)Error$/.test(err?.name || '') ? new Error('This PDF could not be worked on. It may be damaged.') : err);

/** @param {object} service  createPdfService's  @param {{ most: number }} limits  the bytes of the files held, for all the person's windows */
export function pdfCalls(service, { most }) {
  /** id or token -> { window, size }, the one asked for longest ago first. */
  const held = new Map();
  const windows = new Map();
  let last = Promise.resolve();

  const windowOf = (n) => {
    if (!windows.has(n)) {
      const win = { id: n, once: (_, closed) => { win.closed = closed; } };
      windows.set(n, win);
    }
    return windows.get(n);
  };
  const hold = (id, window, size) => {
    held.delete(id);
    held.set(id, { window, size });
  };
  const letGo = (id) => {
    held.delete(id);
    service.close({ id });
  };
  const trim = (keep) => {
    let all = 0;
    for (const h of held.values()) all += h.size;
    for (const [id, h] of held) {
      if (all <= most) return;
      if (keep.has(id)) continue;
      all -= h.size;
      letGo(id);
    }
  };

  async function run(name, given, n) {
    if (name === 'leave') {
      for (const [id, h] of held) if (h.window === n) letGo(id);
      windows.get(n)?.closed?.();
      windows.delete(n);
      return null;
    }
    if (!NAMES.has(name)) throw new Error('That is not a call about a PDF.');
    const args = { ...given };
    if (args.pages) args.pages = args.pages.map(pageOf);
    const names = named(args);
    // One window's files are not another's, and an id that was let go is as good as one that never was.
    for (const id of names) if (held.get(id)?.window !== n) throw gone();
    for (const id of names) hold(id, n, held.get(id).size);
    if (name === 'close') {
      letGo(args.id);
      return { closed: true };
    }
    if (name === 'open' && args.path) {
      args.bytes = fs.readFileSync(args.path);
      delete args.path;
    }
    const answer = await service[name](args, windowOf(n));
    if (name === 'compress') held.delete(args.token);
    const made = answer?.token || (name === 'open' || name === 'annotate' || name === 'fill' ? answer?.id : null);
    if (made) hold(made, n, answer.size);
    trim(new Set([...names, made]));
    return answer;
  }

  /** One at a time, in the order they came: a window's end is after everything it asked for. */
  return (name, args, n) => {
    const answer = last.then(() => run(name, args || {}, n)).catch((err) => { throw said(err); });
    last = answer.catch(() => {});
    return answer;
  };
}
