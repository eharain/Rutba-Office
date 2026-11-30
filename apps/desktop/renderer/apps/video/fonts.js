// The faces a title or a caption may be written in (S37). Office ships no
// fonts: each face is the computer's own, or one a font pack brings (Urdu's
// Nastaliq comes with the font-aran pack, Noto Nastaliq Urdu, under the SIL
// Open Font License). A face this computer lacks is still offered, so a
// project made elsewhere keeps its choice; its words are drawn in the next
// face that has the letters until the face is here, and the properties say so.
//
// A face named in a project is loaded before it is drawn: a canvas draws a
// face only once it has loaded, so the stage is drawn again when it has, and
// an Export waits for it before the first frame.

import { BRAND_FONTS } from '@rutba/studio/intro';

/** Urdu's own style, as the font-aran pack brings it. */
export const NASTALIQ = 'Noto Nastaliq Urdu';

/** The faces offered for a title or a caption, Urdu's Nastaliq last. */
export const TEXT_FONTS = [...new Set([...BRAND_FONTS, NASTALIQ])];

/** Letters each face is tried on: Latin, and for Nastaliq the Urdu letters only it draws in its style. */
const SAMPLE = (family) => (/nasta(?:liq|leeq)/i.test(family) ? 'اردو ےڈ' : 'Hamburgefonstiv');

/** The layer kinds whose words take a face of their own. */
const WORDED = new Set(['text', 'caption']);

/** The faces a project's titles and captions are written in, each once, in the order first named. */
export function familiesIn(doc) {
  const seen = new Set();
  for (const p of doc?.patches || []) {
    if (!p || !WORDED.has(p.type)) continue;
    const f = String(p.fontFamily || '').trim();
    if (f) seen.add(f);
  }
  return [...seen];
}

const quoted = (family) => `"${String(family).replace(/["\\]/g, '')}"`;

/**
 * Whether this computer can draw a face: its words measured in it, falling
 * back to two generic faces, against the generic faces alone. A face it does
 * not have measures exactly as its fallback does, on both.
 * @param {string} family
 * @param {(font: string, text: string) => number} measure  the width a canvas gives
 */
export function fontHere(family, measure) {
  const name = String(family || '').trim();
  if (!name) return true;
  const text = SAMPLE(name);
  return ['monospace', 'serif'].some((generic) => measure(`40px ${quoted(name)}, ${generic}`, text) !== measure(`40px ${generic}`, text));
}

/** A measure on a canvas of the page, for `fontHere`. */
export function canvasMeasure(doc = globalThis.document) {
  const ctx = doc?.createElement?.('canvas')?.getContext?.('2d');
  return (font, text) => {
    if (!ctx) return 0;
    ctx.font = font;
    return ctx.measureText(text).width;
  };
}

/**
 * Load the faces a project names, so a canvas draws them: resolves with those
 * that loaded. A face this computer lacks is no error; it is left out.
 * @param {string[]} families
 * @param {{ load: (font: string, text?: string) => Promise<unknown[]> }} [fonts]  the page's FontFaceSet
 */
export async function loadFamilies(families, fonts = globalThis.document?.fonts) {
  if (!fonts?.load || !families?.length) return [];
  const loaded = await Promise.all(families.map(async (f) => {
    try {
      const faces = await fonts.load(`40px ${quoted(f)}`, SAMPLE(f));
      return Array.isArray(faces) && faces.length ? f : null;
    } catch {
      return null;
    }
  }));
  return loaded.filter(Boolean);
}
