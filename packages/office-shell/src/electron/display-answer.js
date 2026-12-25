// What a page's getDisplayMedia is given (capture.choose): the source its
// window chose in its own list, and on Windows the computer's own sound
// ('loopback'). A request no window chose for is refused.
//
// The system's callback takes one answer and no more. It throws at an answer
// it cannot use, and at every {} when a picture was asked for, and has then
// already refused the page: a second answer is a fault of its own ("One-time
// callback was called more than once", B251). So the answer is worked out
// first and given once, in one place, and a refusal is null.
//
// No Electron in this file: the windows and the sources are handed in, so
// this is tested without one.

import { findSource } from './find-source.js';

/**
 * `take(request)` gives what the asking window chose, once: { id, audio } or
 * null. `withheld(id)` says whether a window is in a call or a meeting,
 * `standIn(id)` gives a check run's stand-in source, null when it has none,
 * or undefined when no check stands in, and `sources(kind)` lists the
 * system's. `note(err)` hears why a choice could not be used, and `wait(ms)`
 * is the wait before the system's list is asked for again (find-source.js).
 */
export function displayAnswerer({ take, withheld, standIn, sources, loopback, note = () => {}, wait }) {
  const answerFor = async (request) => {
    const choice = take(request);
    // Chosen, and since then in a call or a meeting: not given.
    if (!choice || withheld(choice.id)) return null;
    let video = standIn(choice.id);
    if (video === undefined) {
      const kind = String(choice.id).startsWith('screen:') ? 'screen' : 'window';
      video = (await findSource({ id: choice.id, list: () => sources(kind), withheld, wait })).source;
    }
    // Asked once more just before it is given.
    if (!video || withheld(choice.id)) return null;
    return choice.audio && request.audioRequested && loopback ? { video, audio: 'loopback' } : { video };
  };
  return async (request, callback) => {
    let answer = null;
    try {
      answer = await answerFor(request);
    } catch (err) {
      note(err);
    }
    // The one answer. Refused by the system, the page has been told already.
    try {
      callback(answer);
    } catch (err) {
      note(err);
    }
  };
}
