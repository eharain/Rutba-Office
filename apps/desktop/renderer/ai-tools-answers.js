// The AI Tools window's answers from the main process come back in their own
// time. One asked for before a press, or before that press was answered, would
// show the old mode, or a connection already ended, and is not shown.

export function createAnswers() {
  let stamp = 0; // moved by each press, and by each answer to one
  let newest = 0; // the newest press
  return {
    /** A question the window asks by itself: its answer, or null when a press has been made or answered since. */
    async ask(fn) {
      const at = stamp;
      const got = await fn();
      return at === stamp ? got : null;
    },
    /** A press: its answer, or null when a later press has been made. */
    async press(fn) {
      stamp += 1;
      newest += 1;
      const mine = newest;
      try {
        const got = await fn();
        return mine === newest ? got : null;
      } finally {
        stamp += 1;
      }
    },
  };
}
