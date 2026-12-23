// Image's work for the AI tools: a changed copy of one picture, as a new file.
// Cropped, turned, brought to a size, saved in another format: what Image
// does to a flat picture, without its layers or its text.
//
// The pixels are worked in a thread of their own (@rutba/imaging/work), never
// in the process that asks. The original is only read, and the copy is a file
// the thread makes new: one already there stops it. Nothing here chooses a
// folder or a file name: the caller hands over places it has already checked.

import { pictureHost, WRITES } from '@rutba/imaging/work';

/** The endings a changed copy may be saved with, each with its format. */
export const SAVED_AS = Object.freeze(Object.entries(WRITES).flatMap(([format, endings]) => endings.map((ending) => ({ ending, format }))));

/**
 * @param {object} [o]
 * @param {object} [o.host]  the threads (a test hands its own)
 */
export function createImageService({ host = null } = {}) {
  const threads = () => host || pictureHost();

  /** The facts of one picture, upright: `{ format, width, height, bytes, taken, takenFrom, orientation, place }`. */
  function describe(file, { signal } = {}) {
    return threads().run('describe', { file }, { signal });
  }

  /**
   * A changed copy of `from` as the new file `to`, whose ending says the
   * format. In this order, on the picture as it stands upright: `crop`
   * (`{ x, y, width, height }` in its pixels), `turn` (90, 180 or 270,
   * clockwise), `size` (`{ width, height }`, or one of them to keep the
   * shape, or `{ longest }`). `details`: 'none' (the default) leaves the
   * camera's details out of the copy, 'camera' carries them without the
   * place, 'all' with it; the small picture inside them is never carried.
   * Answers `{ format, width, height, bytes, from: { format, width, height }, had, kept }`.
   */
  function change({ from, to, crop = null, turn = 0, size = null, quality = 85, details = 'none' }, { signal } = {}) {
    return threads().run('make', { from, to, crop, turn, size, quality, details }, { signal });
  }

  return { describe, change, endings: SAVED_AS.map((s) => s.ending) };
}
