// The Recorder, driven by the AI tools (apps/desktop/main/mcp/reach-tools.js,
// recorder_*; D-2026-10-30-06). The recording itself is the Recorder
// window's, as when a person presses Record: this only finds that window,
// opens one when there is none, hands it a request and waits for its answer
// (window-remote.js). Go Live is never asked for here: it publishes, so it
// stays a person's press.
//
// One per run of Rutba Office: the window manager is handed in when the
// shell's services are built (ipc.js), the AI tools ask it from their pack.

import { createWindowRemote } from './window-remote.js';

const WAIT = { ready: 20000, sources: 15000, start: 30000, stop: 60000, state: 5000 };

/** `ask(op, args)`: 'sources', 'state', 'start' or 'stop'. 'sources' and 'start' open a window; the others, with none open, answer as idle. */
export function createRecorderRemote() {
  return createWindowRemote({
    app: 'recorder',
    title: 'The Recorder',
    wait: WAIT,
    opens: (op) => op === 'start' || op === 'sources',
    closed: (op) => {
      if (op === 'state') return { phase: 'closed' };
      throw Object.assign(new Error('The Recorder is not open, so nothing is recording.'), { refusal: true });
    },
  });
}

/** The one this run of Rutba Office has. */
export const recorderRemote = createRecorderRemote();
