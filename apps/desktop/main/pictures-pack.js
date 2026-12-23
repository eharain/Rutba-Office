// Pictures' pack: what the core calls to register it (docs/APP-PACKS.md 5.1.2).
// Its windows read pictures through the core's file and thumbnail services. Its namespace is for the AI tools
// alone (pictures.js): a set copied smaller and a sheet of small copies, with no method a window may call.

import { createPicturesService } from './pictures.js';

export function register({ unicodeFont } = {}) {
  return { pictures: createPicturesService({ unicodeFont }) };
}
