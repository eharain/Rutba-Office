// What can go wrong, by name.
//
// The parts a host brings throw these too (docs/ONLINE.md), so a refusal
// keeps its meaning all the way to the window: the code decides what the
// window does, the message is what the person reads.

/** Every code a part may throw or a call may answer, and the HTTP status it goes out with. */
export const STATUS = {
  'not-found': 404,
  forbidden: 403,
  'sign-in': 401,
  conflict: 409,
  exists: 409,
  'lease-lost': 409,
  held: 409,
  'too-large': 413,
  'too-many': 429,
  full: 507,
  unavailable: 503,
  'window-gone': 410,
  'pdf-gone': 410,
  'desktop-only': 501,
  'read-only': 403,
  'bad-request': 400,
  'timed-out': 504,
  'engine-stopped': 503,
  early: 425,
  failed: 422,
};

export class OnlineError extends Error {
  constructor(code, message, more = {}) {
    super(message);
    this.name = 'OnlineError';
    this.code = code;
    Object.assign(this, more);
  }
}

export const refuse = (code, message, more) => {
  throw new OnlineError(code, message, more);
};

/** The one answer for what works only in the desktop program. The window puts it in the person's language. */
export const DESKTOP_ONLY = 'This works in the Rutba Office desktop program. It is not part of the online version.';

/** The same answer for a document that is not there and one that is somebody else's. */
export const NOT_THERE = 'That file is not in your files.';

/** Whether an error came with a code of ours: anything else is a fault, logged here and never shown. */
export const isKnown = (err) => Boolean(err && typeof err.code === 'string' && Object.hasOwn(STATUS, err.code));
