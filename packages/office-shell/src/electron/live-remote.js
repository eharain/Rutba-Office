// Live Broadcast, read and prepared by the AI tools
// (apps/desktop/main/mcp/live-tools.js, live_*). The scenes, the sources and
// the sound are the Live window's: this finds that window and asks it
// (window-remote.js). It never opens one, and there is no request that goes on
// air, ends a broadcast or changes what an audience sees: those stay a
// person's press.
//
// One per run of Rutba Office, as the Recorder's is.

import { createWindowRemote } from './window-remote.js';

// Adding a source reads the list of windows again first, which takes as long as listing them.
const WAIT = { ready: 20000, sources: 15000, addSource: 15000, state: 5000 };

/** `ask(op, args)`: what the window answers, or null when Live is not open. */
export function createLiveRemote() {
  return createWindowRemote({
    app: 'broadcast',
    title: 'Live Broadcast',
    wait: WAIT,
    closed: () => null,
    replyId: (n) => `live-${n}`,
  });
}

/** The one this run of Rutba Office has. */
export const liveRemote = createLiveRemote();
