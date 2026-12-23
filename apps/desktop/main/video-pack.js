// Video's pack: what the core calls to register it (docs/APP-PACKS.md 5.1.2).
// Its windows edit and export in the window, recording through the core's
// capture service. Its one service is for the AI tools: a new video made from
// clips in order (video.js), which the core tells how this copy of Office is
// started for a render run.

import { createVideoService } from './video.js';

export function register({ renderLaunch = null } = {}) {
  return { video: createVideoService({ launch: renderLaunch }) };
}
