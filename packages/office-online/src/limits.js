// How much one person may ask of the server.
//
// Each can be set by the host (`limits`); docs/ONLINE.md lists them.

const MB = 1024 * 1024;

export const LIMITS = Object.freeze({
  /** A file sent up, stored or opened. */
  file: 100 * MB,
  /** The body of any other call, but one that saves a picture, a film or a recovery copy of its own page, which may be as large as a file: the pictures put into a document come with their call. */
  call: 16 * MB,
  /** What one file may unpack to: in all, in one part, and how many parts. */
  unpack: Object.freeze({ total: 512 * MB, part: 256 * MB, parts: 20000 }),
  /** How long the document engine may work on one call, and on one that opens, saves or lays out a file. */
  callMs: 30 * 1000,
  longCallMs: 120 * 1000,
  /** Calls of one person waiting for an answer. */
  waiting: 64,
  /** Whole files of one person on their way out of storage at once, to a window or to a download. */
  fetches: 6,
  windows: 20,
  /** Pages of one person the server keeps a line open to. A browser has six to one server: past these, the page heard from longest ago asks instead. */
  lines: 3,
  documents: 30,
  /** The pictures held for one person's windows. */
  pictures: 256 * MB,
  /** The PDFs one person's engine holds to work on. Past it the one not asked for longest goes, and its page sends it again. */
  pdfs: 512 * MB,
  /** The recovery copies of one person's pictures, video projects and PDFs. */
  copies: 512 * MB,
  /** The memory of one person's engine. */
  engineMemory: 1536 * MB,
  /** Engines at once on this server: people with a document open. */
  engines: 50,
  /** An engine nobody has a window in stops after this. */
  idleMs: 2 * 60 * 1000,
  /** A window whose page has gone quiet is kept this long. */
  graceMs: 2 * 60 * 1000,
  /** A page out of sight asks every 20 seconds, or once a minute when the browser slows it. Past this it has gone. */
  asksMs: 75 * 1000,
  /** Copies of unsaved work are written this often. */
  autosaveMs: 30 * 1000,
  /** Whether the person may still use the app is asked this often while a window is open. */
  accessMs: 5 * 60 * 1000,
  /** One person's settings and list of recent files, as they are stored. */
  settings: 256 * 1024,
});

export const limitsFrom = (given = {}) => ({ ...LIMITS, ...given, unpack: { ...LIMITS.unpack, ...given?.unpack } });
