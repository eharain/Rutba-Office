// What works online: one table.
//
// The desktop's contract has more than five hundred calls. A call is answered
// online only when it has a row here, and a row says who answers it, which
// fields of its payload are looked at and what each may be. A field with no
// place in the row is dropped, and a call with no row is refused before its
// body is read. To put another app online, give it a line in APPS and its
// calls a row each; tests/online-contract.test.js holds this table to the
// contract, so a call cannot be offered that the desktop does not have.
//
// Who answers (`by`):
//   engine   the person's document engine, under `call` (the contract's name when not given)
//   server   a function of that name in calls.js
//   page     the page itself; the server never sees it
//
// What a field may be:
//   text number flag list object any   as sent, of that kind
//   doc      an open document of this window
//   orphan   a document made for a window to take up, of this person
//   file     a file to read, by its token
//   save     where a document is saved: a file's token, or a new name's
//   make     a new file: the engine writes it here, and the storage part keeps it
//   kept     the name of a recovery copy
//
// `long` marks a call that opens, saves or lays out a file, and has the longer time.

import { METHODS, EVENTS } from '@rutba/office-shell/contract';

/** The apps served, by the names the desktop has for them: the kind of document each opens and the endings of its files. */
export const APPS = {
  word: {
    name: 'Documents',
    kind: 'doc',
    make: 'Document1.docx',
    extensions: ['docx', 'docm', 'dotx', 'doc', 'odt', 'rtf', 'txt', 'md', 'html', 'htm'],
  },
  sheets: {
    name: 'Worksheets',
    kind: 'sheet',
    make: 'Book1.xlsx',
    extensions: ['xlsx', 'xlsm', 'xltx', 'xls', 'xlsb', 'ods', 'csv', 'tsv'],
  },
  slides: {
    name: 'Presentations',
    kind: 'deck',
    make: 'Presentation1.pptx',
    extensions: ['pptx', 'pptm', 'potx', 'ppsx', 'ppt', 'pps', 'pot', 'odp'],
  },
};

const page = { by: 'page' };
const server = (args = {}, more = {}) => ({ by: 'server', args, ...more });
const engine = (args = {}, more = {}) => ({ by: 'engine', args, ...more });
const long = { long: true };
const id = 'doc';

export const TABLE = {
  app: {
    version: page,
    paths: page,
    recent: server(),
    addRecent: server({ path: 'text', app: 'text' }),
    removeRecent: server({ path: 'text' }),
    clearRecent: server(),
  },
  win: {
    create: page,
    close: page,
    setTitle: page,
    setDocumentEdited: page,
    setDirty: page,
    fullscreen: page,
    state: page,
  },
  // Read by the page: files picked on the person's own computer, whose paths never reach the server, and with `read` also files in My files, fetched as a download is.
  fs: { read: page, readHead: page, readText: page, stat: page, exists: page },
  dialog: { open: page, save: page, message: page, error: page },
  shell: { openExternal: page },
  store: {
    get: server({ key: 'text', fallback: 'any' }),
    set: server({ key: 'text', value: 'any' }),
    delete: server({ key: 'text' }),
    all: server(),
  },
  clipboard: { writeText: page, readText: page, write: page, read: page, writeImage: page, readImage: page },
  print: {
    printers: page,
    document: server({ id, options: 'object', pages: 'list' }, long),
    summary: server({ id, options: 'object' }, long),
    preview: server({ id, options: 'object' }, long),
    pdf: server({ id, path: 'make', options: 'object', pages: 'list' }, long),
  },
  doc: {
    new: server({ kind: 'text', template: 'text', design: 'any' }, long),
    gallery: engine({ app: 'text' }),
    design: engine({ id }),
    open: server({ path: 'text', kind: 'text', password: 'text' }, long),
    recover: server({ file: 'kept', password: 'text' }, long),
    recoverable: server(),
    discardRecovery: server({ file: 'kept' }),
    adopt: server({ id: 'orphan' }, long),
    close: server({ id }),
    setPassword: engine({ id, password: 'text' }),
    meta: engine({ id }),
    // `slide` and `master` say which slide of a presentation is drawn, or which part of its design.
    model: engine({ id, slide: 'number', width: 'number', master: 'text' }),
    apply: engine({ id, ops: 'list', slide: 'number', width: 'number', master: 'text', delta: 'flag' }),
    viewport: engine({ id, width: 'number', height: 'number', x: 'number', y: 'number' }),
    undo: engine({ id, slide: 'number', width: 'number', master: 'text' }),
    redo: engine({ id, slide: 'number', width: 'number', master: 'text' }),
    save: server({ id, path: 'save', conformance: 'text' }, long),
    saveLosses: server({ id, path: 'text' }),
    export: server({ id, format: 'text', path: 'make', options: 'object' }, long),
    search: engine({ id, query: 'text', options: 'object' }),
    asset: engine({ id, ref: 'any' }),
    pageSetup: engine({ id, sheet: 'any' }),
    trace: engine({ id, kind: 'text', row: 'number', col: 'number' }),
    evaluateFormula: engine({ id, row: 'number', col: 'number', actions: 'list' }),
    compare: server({ original: 'file', revised: 'file', author: 'text' }, long),
    objectFile: server({ id, part: 'text' }),
    redact: server({ id, action: 'text', marks: 'list', pictures: 'object', path: 'make' }, long),
    inspect: engine({ id, action: 'text', ids: 'list' }),
    mailMerge: server({ id, action: 'text' }, { ...long, open: true }),
    proof: server({ id, action: 'text' }, { open: true }),
    // Presentations.
    thumbnails: engine({ id, indexes: 'list' }),
    deckFind: engine({ id, query: 'text', options: 'object' }),
    deckDesign: engine({ id, slide: 'number', kind: 'text', width: 'number' }),
    designIdeas: engine({ id, slide: 'number', width: 'number' }),
    deckEquation: engine({ id, slide: 'number', shape: 'any', linear: 'text', display: 'flag', size: 'number', width: 'number' }),
    // The slide is a number, or the name of a part of the design.
    shapeClip: engine({ id, slide: 'any', shape: 'any' }),
    deckReview: server({ id, action: 'text', path: 'file', ids: 'list' }, long),
  },
};

/** The events a window online may hear. */
export const HEARD = ['win:state', 'app:command', 'theme:changed'];

/** The row for a call, or null: looked up by own names only, so `constructor` is not a call. */
export function rowFor(group, name) {
  if (!Object.hasOwn(TABLE, group) || !Object.hasOwn(TABLE[group], name)) return null;
  return TABLE[group][name];
}

/** What the window is told it may call: `__contract`, in the shape the desktop's preload gives it. */
export function contractFor(apps = Object.keys(APPS)) {
  const methods = {};
  for (const [group, rows] of Object.entries(TABLE)) methods[group] = Object.keys(rows);
  return {
    place: 'online',
    methods,
    events: HEARD.filter((e) => EVENTS.includes(e)),
    packs: apps.filter((a) => Object.hasOwn(APPS, a)).map((a) => ({ id: a, name: APPS[a].name, windows: null })),
    refused: [],
  };
}

/** How many calls of each group are offered and refused, for the document and its test. */
export function counts() {
  return Object.entries(METHODS).map(([group, names]) => {
    const offered = names.filter((n) => rowFor(group, n)).length;
    return { group, offered, refused: names.length - offered };
  });
}

/** The app that opens a file of this name, or null. */
export function appForName(name) {
  const ext = /\.([^.]+)$/.exec(String(name || ''))?.[1]?.toLowerCase();
  return Object.keys(APPS).find((a) => APPS[a].extensions.includes(ext)) || null;
}

/** The app that owns a kind of document, by the kind's name or the app's own. */
export const appForKind = (kind) => Object.keys(APPS).find((a) => a === kind || APPS[a].kind === kind) || null;
