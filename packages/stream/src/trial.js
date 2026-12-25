// What a trial showed (S47): from what reached the receiver, whether the speed
// held, what was dropped, and whether sound was heard. No React and no window,
// so the rules are tested in Node.
//
// It speaks for this computer only. A trial sends nothing over the internet, so
// it cannot say how the line will do.

/** Shorter than this and there is too little to judge by. */
export const ENOUGH_SECONDS = 3;
/** This much of the pictures asked for, and the speed held. */
export const HELD = 0.9;

/**
 * @param {object} o
 * @param {number} o.fps  the pictures a second asked for
 * @param {{ pictures: number, soundPieces: number, bytes: number, first: number|null, last: number|null }} o.seen  from the receiver
 * @param {number} o.until  when the trial was stopped, on the pictures' own clock, in milliseconds
 * @param {number} [o.dropped]  pictures given up, before the encoder or on the way out
 * @param {number} [o.droppedSound]  pieces of sound given up on the way out
 * @param {boolean} [o.heard]  whether anything was heard in the sound that was sent
 * @returns {{ seconds: number, enough: boolean, fps: number, asked: number, held: boolean, mbps: number, dropped: number, droppedSound: number, sound: 'heard'|'silent'|'none' }}
 */
export function trialResult({ fps, seen, until, dropped = 0, droppedSound = 0, heard = false }) {
  // From the first picture to the stop, so pictures that ceased half way count against it. With none at all, from the start.
  const seconds = Math.max(0, (Math.max(until, seen.last ?? 0) - (seen.first ?? 0)) / 1000);
  const made = seconds > 0 ? seen.pictures / seconds : 0;
  return {
    seconds,
    enough: seconds >= ENOUGH_SECONDS,
    fps: made,
    asked: fps,
    held: made >= fps * HELD,
    mbps: seconds > 0 ? (seen.bytes * 8) / seconds / 1e6 : 0,
    dropped,
    droppedSound,
    sound: !seen.soundPieces ? 'none' : heard ? 'heard' : 'silent',
  };
}
