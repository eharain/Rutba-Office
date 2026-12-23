// Image's pack: what the core calls to register it (docs/APP-PACKS.md 5.1.2).
// Its windows work a picture's pixels in the window. Its namespace is for the AI tools alone (image.js): a changed
// copy of a picture as a new file, with no method a window may call.

import { createImageService } from './image.js';

export function register() {
  return { image: createImageService() };
}
