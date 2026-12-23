// How a run of the window checks ended, for the runners that start one
// (verify-apps-run.js, verify-packs-run.js).
//
// The code Electron ends with is not enough. When the last window of a run
// closed, the application quit under the checks with code 0: no total was
// printed, the blocks not yet reached never ran, and the run looked like a
// pass (RUTBA_VERIFY_ONLY=talk-notify,talk-settings, B173). A run has passed
// only when it printed its total and the total says so.

const TOTAL = /^(\d+)\/(\d+) application checks passed\s*$/;

/** Reads a run's output as it comes, in pieces of any size; `total()` is the last total line it printed, or null. */
export function totalReader() {
  let rest = '';
  let found = null;
  const look = (line) => {
    const m = TOTAL.exec(line);
    if (m) found = { passed: Number(m[1]), of: Number(m[2]) };
  };
  return {
    read(chunk) {
      const lines = (rest + chunk).split('\n');
      rest = lines.pop();
      for (const line of lines) look(line);
    },
    total() {
      look(rest);
      return found;
    },
  };
}

/**
 * Once a run's process has ended and what it left running is stopped, the rest
 * of its output, the total with it, is read: until the pipe closes, or
 * `ms` at the most, for a pipe something else still holds.
 */
export function outputEnded(stream, ms = 10_000) {
  if (!stream || stream.closed || stream.readableEnded) return Promise.resolve();
  return new Promise((resolve) => {
    const timer = setTimeout(resolve, ms);
    stream.once('close', () => { clearTimeout(timer); resolve(); });
  });
}

/**
 * The code a run ends with: { code, said }. A run that ended with a code of
 * its own keeps it. One that ended with 0 is failed when it printed no total,
 * when its total names a failure, and when it counted nothing, `said` being
 * the reason in a line. `gate` is for a lane of the gate, which counts from
 * the parts file itself and asks for lanes that may rightly be empty
 * (tools/gate.js, laneVerdict): there a total of 0 is left for it to judge.
 */
export function runVerdict({ code, total, gate = false }) {
  if (code !== 0) return { code, said: null };
  if (!total) return { code: 1, said: 'the run ended before its total: the application quit under the checks, and what had not run yet never did. Not a pass.' };
  if (total.passed < total.of) return { code: 1, said: `${total.of - total.passed} of ${total.of} checks failed, though Electron ended with 0. Not a pass.` };
  if (total.of === 0 && !gate) return { code: 1, said: 'no check ran: is each name asked for one the checks have? Not a pass.' };
  return { code: 0, said: null };
}
