/**
 * A document VIEW over a package — the `.docx` counterpart of `workbook.js`,
 * and the first thing `workspace.docs` has ever had.
 *
 * Same discipline, same reasons:
 *
 * 1. Parts we do not edit are never rewritten (the package layer guarantees it).
 * 2. Inside `word/document.xml`, everything outside the runs we touch is held
 *    verbatim — `w:sectPr`, `w:fldSimple`, `w:bookmarkStart`, `w:commentRangeStart`,
 *    `w:numPr`, tables, `w:pStyle`. These are how a real template carries its
 *    intelligence: lose the field code and the reference number stops updating;
 *    lose `w:sectPr` and the letterhead margins go.
 * 3. A run we DO edit keeps its `w:rPr`, so changing text never changes how it
 *    is formatted.
 *
 * CONTENT CONTROLS ARE THE BINDING TARGET. `w:sdt` with a `w:tag` is the
 * document equivalent of a spreadsheet's named range: a stable, named,
 * user-invisible anchor that survives editing and round trips through Word. That
 * is what lets a bank-confirmation template carry a live AR balance without us
 * needing to understand the rest of the letter.
 *
 * What this deliberately does not do: layout, pagination, rendering, styles
 * resolution, or track-changes semantics. It edits named anchors and paragraph
 * text in a file it otherwise leaves alone. See FORMAT-FIDELITY.md.
 */
import { randomBytes } from 'node:crypto';
import { OoxmlPackage, attrs, esc } from './package.js';
import { wordProtectionAttrs, wordHasPassword, checkWordPassword } from './protection.js';
import { unesc } from './workbook.js';

const MOST_TABLE_COLUMNS = 1024;
// The creator's chart-part writer, reused by insert-chart: the editor still
// cannot create a PACKAGE, but a chart part is a part like numbering.xml.
import { chartPartXml } from './build.js';
import { parseTable, parseSection, childElements, firstElement, headBefore } from './table.js';
import { readHeadersAndFooters } from './headers.js';
import { tableStyleXml } from './table-styles.js';
import { ENVELOPE_SIZES, ENVELOPE_STYLES_XML, envelopeXml, envelopeDocumentXml, labelSheetXml, labelParagraph, nextRecordParagraph, labelProduct, NEXT_FIELD_RUNS } from './labels.js';
import { inkmlXml, inkPaths, INK_CT, INK_REL, WPI_NS } from './inkml.js';
import { readControl, withControlsAsMarks, foldControls, controlXml, legacyFieldXml, placeholderPicturePng, newControlId, PLACEHOLDER_STYLE_XML, DEFAULT_PLACEHOLDERS, W14_NS } from './forms.js';
import { readParagraphStyles, readCharacterStyles, readNumberingDefs, readThemeFonts, readThemeColours, STANDARD_STYLES_XML } from './docstyles.js';
import {
  findDrawings, readDrawing, readBodyPr, readShapeLook, DRAWING_NS, Z_BASE, Z_STEP, textBoxRun, fallbackFor, floatingShapeRun,
  inkShapeXml, inkFallback, withAnchorAttrs, withDocPr, withPosition, withWrap, withExtent, withTransform, withShapeFill, withShapeLine, withBodyPr,
  toAnchor, toInline, memberXml, groupMembers, groupGraphic, memberToDrawing, anchorXml, EMU_PER_PX, diagramMemberXml,
} from './drawings.js';

/** What the Arrange commands need of a drawing, off its XML: its id, what it is, its z-order and its turn. */
function arrangeOf(drawingXml) {
  const d = readDrawing(drawingXml);
  return {
    id: d.id, kind: d.kind, relativeHeight: d.relativeHeight,
    ...(d.rot ? { rot: d.rot } : {}), ...(d.flipH ? { flipH: true } : {}), ...(d.flipV ? { flipV: true } : {}),
    ...(d.hidden ? { hidden: true } : {}),
  };
}

/**
 * Media bytes -> data URI. Deliberately duplicated from `@rutba/drawing` rather
 * than imported: the drawing package's OOXML adapter depends on THIS layer being
 * format-only, and importing drawing here would run the arrow backwards.
 */
const MEDIA_TYPES = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp',
};
/** A picture part's MIME type, by its extension. */
function pictureType(part) {
  const ext = String(part || '').toLowerCase().split('.').pop();
  return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf', svg: 'image/svg+xml' }[ext] || 'application/octet-stream';
}

// A picture a window cannot draw as it is, an EMF or a WMF most often, is
// handed to the drawer the app lends (drawablePicture, from
// @rutba/office-formats/picture, which depends on this package and so cannot
// be imported here). Without one it has no href, rather than a broken one.
let pictureDrawer = null;
/** Lend the drawer for pictures a window does not draw: (bytes, part) => ({ type, bytes } | null). */
export function setPictureDrawer(fn) {
  pictureDrawer = typeof fn === 'function' ? fn : null;
}

function toDataUri(bytes, partName) {
  if (!bytes) return null;
  const type = MEDIA_TYPES[String(partName ?? '').split('.').pop().toLowerCase()];
  if (type) return 'data:' + type + ';base64,' + Buffer.from(bytes).toString('base64');
  if (!pictureDrawer) return null;
  try {
    const drawn = pictureDrawer(bytes, partName);
    return drawn ? 'data:' + drawn.type + ';base64,' + Buffer.from(drawn.bytes).toString('base64') : null;
  } catch {
    return null;
  }
}

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export {
  textOf, parseRuns, hasToggle, withToggle, langElement, renderRuns, renderRun, firstRunProps, RPR_RE,
  splitFormatChange, joinFormatChange, withFormatChange, formatChangeOf,
} from './runs.js';
export { splitParagraphChange, joinParagraphChange, withParagraphChange, paragraphChangeOf } from './revisions.js';
import {
  textOf, parseRuns, renderRuns, renderRun, firstRunProps, RPR_RE, mapComplexFieldResults, mergeFieldsOnly, foldsToRuns, langElement, LAYOUT_BREAK, COMMENT_MARKS, formatChangeOf,
} from './runs.js';
import { installReferences } from './references.js';

/**
 * Paper sizes Windows numbers as envelopes (DMPAPER_ENV_*): No. 9–14, DL,
 * C3–C6, C65, B4–B6, Italy, Monarch, 6¾. Word writes the number as
 * `w:pgSz w:code` on the section an envelope is added as.
 */
const ENVELOPE_PAPER = new Set([19, 20, 21, 22, 23, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38]);
const isEnvelopeSection = (sectPrXml) => {
  const code = /<w:pgSz\b[^>]*\bw:code="(\d+)"/.exec(String(sectPrXml || ''));
  return code ? ENVELOPE_PAPER.has(Number(code[1])) : false;
};

/**
 * The section whose page the editor draws and Layout sets up: the first one,
 * as it always was — unless that is an envelope Mailings → Envelopes added
 * at the front of a letter, in which case the letter's own, after it.
 * Answers a regex match (`index`, `[0]`) — only the opening tag with
 * `openOnly` — or null.
 */
function mainSectPr(body, { openOnly = false } = {}) {
  let first = null;
  let main = null;
  for (const m of String(body).matchAll(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)) {
    if (!first) first = m;
    if (!isEnvelopeSection(m[0])) { main = m; break; }
  }
  const hit = main || first;
  if (!hit || !openOnly) return hit;
  const open = /^<w:sectPr\b[^>]*?\/?>/.exec(hit[0]);
  return Object.assign([open[0]], { index: hit.index });
}

/**
 * A mail merge source's path from the `file:///…` target Word writes —
 * `file:///C:\Users\…\list.csv` on Windows, `file:///home/…` elsewhere.
 */
function sourcePathOf(target) {
  let s = String(target);
  try { s = decodeURI(s); } catch { /* a stray % — keep the text as it is */ }
  s = s.replace(/^file:\/*/i, '');
  if (!/^[A-Za-z]:[\\/]/.test(s) && !s.startsWith('\\\\')) s = '/' + s;
  return s;
}

/** Whether a section is an envelope Word added, and its paper number, from its `w:sectPr`. */
function sectionKind(sectPrXml) {
  const code = /<w:pgSz\b[^>]*\bw:code="(\d+)"/.exec(String(sectPrXml || ''));
  return { envelope: isEnvelopeSection(sectPrXml), code: code ? Number(code[1]) : null };
}

/** One section's page: its size, orientation and margins, from its `w:sectPr`. */
function pageOf(sectPrXml) {
  const s = parseSection(sectPrXml || '');
  return { widthPx: s.widthPx, heightPx: s.heightPx, orientation: s.orientation, margins: s.margins };
}

/** A paragraph's own `w:sectPr` — the end of a section — and the break it asks for, or null. */
function paragraphSectionBreak(pPrXml) {
  if (!pPrXml || !pPrXml.includes('<w:sectPr')) return null;
  const sect = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/.exec(pPrXml);
  if (!sect) return null;
  const type = /<w:type\b[^>]*\bw:val="([^"]*)"/.exec(sect[0]);
  return { type: type ? type[1] : 'nextPage', sectPr: sect[0] };
}

/**
 * An explicit page break. `w:pageBreakBefore` is a paragraph property; a
 `w:br w:type="page"` is a run-level break sitting inside the paragraph. Word
 * honours both, so both have to be seen or a report breaks in the wrong places.
 */
const PAGE_BREAK_BEFORE = /<w:pageBreakBefore\b(?![^>]*w:val="(?:0|false)")/;
const EXPLICIT_BREAK = /<w:br\b[^>]*w:type="page"/;
const LAYOUT_BREAKS = new RegExp(LAYOUT_BREAK.source, 'g');

const SECTION_IN_PPR = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/;

/** A paragraph's properties with the given section break (null for none) in place of its own. */
function pPrWithSection(pPr, section) {
  const bare = (pPr ?? '').replace(SECTION_IN_PPR, '');
  if (!section) return /^<w:pPr\b[^>]*>\s*<\/w:pPr>$/.test(bare) ? '' : bare;
  if (!bare || bare.endsWith('/>')) return '<w:pPr>' + section + '</w:pPr>';
  // Schema order: after the mark's run properties, before a tracked change.
  const change = bare.indexOf('<w:pPrChange');
  const at = change >= 0 ? change : bare.lastIndexOf('</w:pPr>');
  return bare.slice(0, at) + section + bare.slice(at);
}

/**
 * Where an anchored drawing sits and how text treats it, from `wp:anchor`:
 * the wrap (square, tight, through, topAndBottom, none), which side the text
 * runs on, the horizontal and vertical positions (an alignment or an offset,
 * and what each is relative to), the distances text keeps from it, and
 * whether it is behind the text. An inline drawing has none of this — it is
 * a character in the line — and answers `anchored: false`.
 */
export function anchorLayout(inner) {
  const anchor = /<wp:anchor\b([^>]*)>/.exec(inner);
  if (!anchor) return { anchored: false };
  const a = attrs(anchor[1]);
  const emu = (v) => (v == null || v === '' ? 0 : Number(v) / 9525);
  const wrapEl = /<wp:(wrapSquare|wrapTight|wrapThrough|wrapTopAndBottom|wrapNone)\b([^>]*)\/?>/.exec(inner);
  const wrap = wrapEl
    ? { wrapSquare: 'square', wrapTight: 'tight', wrapThrough: 'through', wrapTopAndBottom: 'topAndBottom', wrapNone: 'none' }[wrapEl[1]]
    : 'none';
  const wrapSide = wrapEl ? attrs(wrapEl[2] || '').wrapText ?? 'bothSides' : null;
  const position = (axis) => {
    const el = new RegExp('<wp:position' + axis + '\\b([^>]*)>([\\s\\S]*?)<\\/wp:position' + axis + '>').exec(inner);
    if (!el) return { rel: null, align: null, offsetPx: null };
    const align = /<wp:align>([^<]*)<\/wp:align>/.exec(el[2])?.[1] ?? null;
    const off = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(el[2]);
    return { rel: attrs(el[1]).relativeFrom ?? null, align, offsetPx: off ? Number(off[1]) / 9525 : null };
  };
  const h = position('H');
  const v = position('V');
  return {
    anchored: true,
    wrap,
    wrapSide,
    hAlign: h.align, hOffsetPx: h.offsetPx, hRel: h.rel,
    vAlign: v.align, vOffsetPx: v.offsetPx, vRel: v.rel,
    dist: { l: emu(a.distL), r: emu(a.distR), t: emu(a.distT), b: emu(a.distB) },
    behind: a.behindDoc === '1' || a.behindDoc === 'true',
  };
}
/**
 * The two "keep" properties a paginator honours: a heading that stays with
 * the paragraph after it, and a paragraph whose lines are not split across
 * pages. Both are toggles that may be written as w:val="0" to turn off.
 */
const KEEP_NEXT = /<w:keepNext\b(?![^>]*w:val="(?:0|false)")/;
const KEEP_LINES = /<w:keepLines\b(?![^>]*w:val="(?:0|false)")/;

/**
 * Which way a paragraph runs, from its `w:bidi`: true for right to left,
 * false where w:val="0" turns a right-to-left style back, null where it
 * says nothing and its style decides. A recorded change's old properties
 * are not the paragraph's own.
 */
export function readBidi(pPr) {
  const m = /<w:bidi\b([^>]*?)\/?>/.exec(String(pPr || '').split('<w:pPrChange')[0]);
  if (!m) return null;
  const val = /\bw:val="([^"]*)"/.exec(m[1])?.[1];
  return val === undefined || !['0', 'false', 'off'].includes(val.toLowerCase());
}

/**
 * A drop cap, off `<w:framePr>`. Word makes one by splitting the initial
 * letter into its own paragraph and framing it — `w:dropCap="drop"` (the
 * letter sits in the column) or `"margin"` (it hangs in the margin) — with
 * `w:lines` saying how many lines deep it stands. Any other framePr (a pull
 * quote frame, say) reads back as no drop cap; this file only ever WRITES
 * the drop-cap shape, so that is the only shape it needs to recognise.
 */
const FRAME_PR = /<w:framePr\b([^>]*)\/?>/;
function readDropCap(pPr) {
  const m = FRAME_PR.exec(pPr || '');
  if (!m) return null;
  const kind = /\bw:dropCap="([^"]*)"/.exec(m[1])?.[1];
  if (kind !== 'drop' && kind !== 'margin') return null;
  const lines = /\bw:lines="(\d+)"/.exec(m[1]);
  return { kind, lines: lines ? Number(lines[1]) : 3 };
}

/**
 * A paragraph in a frame placed on the page — Word's Envelope Address, a
 * text frame from an older document: `w:framePr` anchored to the page with
 * its left and top given, in px from the page's own top-left corner, and
 * the frame's size. A drop cap is a frame too, and is read above instead;
 * a frame placed by alignment alone is left in the flow, as before.
 */
function readFrame(pPr) {
  const m = FRAME_PR.exec(pPr || '');
  if (!m || /\bw:dropCap="(?:drop|margin)"/.test(m[1])) return null;
  const a = attrs(m[1]);
  if (a['w:hAnchor'] !== 'page' || a['w:vAnchor'] !== 'page' || a['w:x'] === undefined || a['w:y'] === undefined) return null;
  return {
    xPx: twipsToPx(a['w:x']), yPx: twipsToPx(a['w:y']),
    widthPx: a['w:w'] ? twipsToPx(a['w:w']) : null, heightPx: a['w:h'] ? twipsToPx(a['w:h']) : null,
    exact: a['w:hRule'] === 'exact',
  };
}

/**
 * A paragraph's own `<w:spacing>` — the DIRECT formatting, distinct from the
 * spacing its style resolves (docstyles reads that). Neutral units on the way
 * out: pixels for the gaps, a multiplier for `lineRule="auto"` (240 twentieths
 * = single), pixels for an exact/atLeast line. Null when the paragraph sets
 * nothing, so a consumer can fall back to the style's answer.
 */
const twipsToPx = (tw) => Number(tw) * (96 / 1440);
function readDirectSpacing(pPr) {
  // "Don't add space between paragraphs of the same style": the flag a list
  // item carries so the list sits tight while the list keeps its space from
  // the prose around it. Resolved against the neighbours by the view.
  const contextual = /<w:contextualSpacing\b(?![^>]*w:val="(?:0|false)")/.test(pPr || '');
  const spacing = /<w:spacing\b([^>]*?)\/?>/.exec(pPr || '');
  if (!spacing) return contextual ? { contextual: true } : null;

  const attr = (name) => {
    const m = new RegExp('\\b' + name + '="([^"]*)"').exec(spacing[1]);
    return m ? m[1] : undefined;
  };
  const out = {};
  if (attr('w:before') !== undefined) out.beforePx = twipsToPx(attr('w:before'));
  if (attr('w:after') !== undefined) out.afterPx = twipsToPx(attr('w:after'));
  const line = attr('w:line');
  if (line !== undefined) {
    const rule = attr('w:lineRule') ?? 'auto';
    if (rule === 'auto') out.lineFactor = Number(line) / 240;
    else out.lineExactPx = twipsToPx(line);
  }
  if (contextual) out.contextual = true;
  return Object.keys(out).length ? out : null;
}


/**
 * The rest of a paragraph's DIRECT formatting that the page has to draw: its
 * tab stops, its shading, its borders, and the two indents `w:ind` carries
 * besides the left one. These are the corpus's most-used features after
 * numbering and tables — a form is "Name:<tab>______", a heading band is
 * shading, a rule under a title is a bottom border — and a page that drops
 * them looks nothing like Word's, however right the text is.
 *
 * The paragraph-mark run properties (`<w:rPr>` inside `<w:pPr>`) are cut out
 * first: a shaded pilcrow is not a shaded paragraph.
 */
const eighthsToPx = (sz) => Math.max(1, Math.round((Number(sz) / 8) * (96 / 72)));

/** The two notes parts: where they live, what they are, how they are styled. */
const NOTE_PARTS = {
  footnote: {
    part: 'word/footnotes.xml', target: 'footnotes.xml',
    ct: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
    rel: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
    textStyle: 'FootnoteText', refStyle: 'FootnoteReference',
  },
  endnote: {
    part: 'word/endnotes.xml', target: 'endnotes.xml',
    ct: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
    rel: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
    textStyle: 'EndnoteText', refStyle: 'EndnoteReference',
  },
};

/**
 * An empty notes part as Word writes one: the separator (the short rule
 * between body and notes) and the continuation separator, at ids −1 and 0,
 * before any note. A part without them is one Word repairs on open.
 */
function emptyNotesXml(kind) {
  const sep = (type, id, el) =>
    '<w:' + kind + ' w:type="' + type + '" w:id="' + id + '"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:' + el + '/></w:r></w:p></w:' + kind + '>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<w:' + kind + 's xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + sep('separator', -1, 'separator') + sep('continuationSeparator', 0, 'continuationSeparator')
    + '</w:' + kind + 's>';
}

/** A paragraph's XML without the text boxes it anchors (and their VML twins). */
const stripTextBoxes = (xml) => String(xml)
  .replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '')
  .replace(/<w:txbxContent\b[^>]*>[\s\S]*?<\/w:txbxContent>/g, '');

/**
 * A DrawingML colour in a fragment, as CSS: `<a:srgbClr val="7E97AD"/>` as it
 * is, `<a:schemeClr val="accent1"/>` through the theme, with the lumMod/lumOff
 * children that make "Accent 1, lighter 60%" applied in HSL the way Word
 * applies them. Null for no fill or nothing recognisable.
 */
function colourOf(fragment, colours) {
  const xml = String(fragment || '');
  if (!xml || /^\s*$/.test(xml)) return null;
  const solid = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(xml);
  const inner = solid ? solid[1] : xml;
  if (!solid && /<a:noFill\b/.test(xml)) return null;
  let hex = null;
  const srgb = /<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/.exec(inner);
  const scheme = /<a:schemeClr\b[^>]*\bval="([^"]*)"/.exec(inner);
  if (srgb) hex = srgb[1];
  else if (scheme) hex = colours?.[SCHEME_ALIAS[scheme[1]] ?? scheme[1]] ?? null;
  if (!hex) return null;
  const mod = /<a:lumMod\b[^>]*\bval="(\d+)"/.exec(inner);
  const off = /<a:lumOff\b[^>]*\bval="(-?\d+)"/.exec(inner);
  if (!mod && !off) return '#' + hex.toUpperCase();
  const [h, s, l] = hexToHsl(hex);
  const l2 = Math.max(0, Math.min(1, l * (mod ? Number(mod[1]) / 100000 : 1) + (off ? Number(off[1]) / 100000 : 0)));
  return hslToHex(h, s, l2);
}
const SCHEME_ALIAS = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
function hexToHsl(hex) {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  return [h / 6, s, l];
}
function hslToHex(h, s, l) {
  const f = (n) => {
    const k = (n + h * 12) % 12;
    const a = s * Math.min(l, 1 - l);
    const v = l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1));
    return Math.round(v * 255).toString(16).padStart(2, '0');
  };
  return ('#' + f(0) + f(8) + f(4)).toUpperCase();
}

function readParagraphDecor(pPrXml) {
  const pPr = String(pPrXml || '').replace(new RegExp(RPR_RE.source, 'g'), '');
  const out = {};

  // <w:tabs><w:tab w:val="left" w:pos="720" w:leader="dot"/></w:tabs>
  const tabs = /<w:tabs\b[^>]*>([\s\S]*?)<\/w:tabs>/.exec(pPr);
  if (tabs) {
    const stops = [];
    let cleared = false;
    for (const m of tabs[1].matchAll(/<w:tab\b([^>]*)\/>/g)) {
      const a = attrs(m[1]);
      if (a['w:val'] === 'clear') { cleared = true; continue; }
      if (a['w:pos'] === undefined) continue;
      stops.push({ align: a['w:val'] || 'left', posPx: twipsToPx(a['w:pos']), leader: a['w:leader'] && a['w:leader'] !== 'none' ? a['w:leader'] : null });
    }
    // A paragraph's own stops replace its style's; one that only clears
    // stops (what the ruler writes when the last one is dragged away) has
    // none, and an empty list says so where a missing one would not.
    if (stops.length || cleared) out.tabs = stops.sort((x, y) => x.posPx - y.posPx);
  }

  // <w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/> — the fill is the colour.
  const shd = /<w:shd\b([^>]*)\/>/.exec(pPr);
  if (shd) {
    const a = attrs(shd[1]);
    const fill = a['w:fill'];
    if (fill && fill !== 'auto' && /^[0-9A-Fa-f]{6}$/.test(fill)) out.shading = '#' + fill.toUpperCase();
  }

  // <w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>
  const pBdr = /<w:pBdr\b[^>]*>([\s\S]*?)<\/w:pBdr>/.exec(pPr);
  if (pBdr) {
    const borders = {};
    for (const m of pBdr[1].matchAll(/<w:(top|left|bottom|right|between|bar)\b([^>]*)\/>/g)) {
      const a = attrs(m[2]);
      const style = a['w:val'] || 'single';
      if (style === 'nil' || style === 'none') continue;
      const colour = a['w:color'] && a['w:color'] !== 'auto' ? '#' + a['w:color'].toUpperCase() : '#000000';
      borders[m[1]] = { style, widthPx: eighthsToPx(a['w:sz'] ?? 4), colour, spacePt: Number(a['w:space'] ?? 0) || 0 };
    }
    if (Object.keys(borders).length) out.borders = borders;
  }

  // The indents beyond `left`: a first-line indent, a hanging one, the right.
  const ind = /<w:ind\b([^>]*?)\/?>/.exec(pPr);
  if (ind) {
    const a = attrs(ind[1]);
    if (a['w:firstLine'] !== undefined) out.firstLinePx = twipsToPx(a['w:firstLine']);
    if (a['w:hanging'] !== undefined) out.hangingPx = twipsToPx(a['w:hanging']);
    const right = a['w:right'] ?? a['w:end'];
    if (right !== undefined) out.rightPx = twipsToPx(right);
  }

  return Object.keys(out).length ? out : null;
}

/**
 * What a table says about itself before its first row: the grid's column
 * widths and the table's own width — a share of the text width (`pct`, in
 * fiftieths of a percent), a fixed one (`dxa`), or nothing. The page draws
 * the columns from these; the ruler and the grips on the page move them.
 */
/**
 * A tblBorders or tcBorders element's sides, each { style, widthPx, colour }
 * (a colour of null is the text's own; a side set to none or nil is 0 wide);
 * start and end are left and right. Null when it says nothing.
 */
function bordersOf(xml) {
  if (!xml) return null;
  const out = {};
  for (const m of xml.matchAll(/<w:(top|left|bottom|right|insideH|insideV|start|end)\b([^>]*)\/>/g)) {
    const a = attrs(m[2]);
    const style = a['w:val'] || 'single';
    const side = m[1] === 'start' ? 'left' : m[1] === 'end' ? 'right' : m[1];
    out[side] = {
      style,
      widthPx: style === 'none' || style === 'nil' ? 0 : Math.max(0.5, (Number(a['w:sz']) || 4) / 8 * 96 / 72),
      colour: a['w:color'] && a['w:color'] !== 'auto' && /^[0-9a-f]{6}$/i.test(a['w:color']) ? '#' + a['w:color'].toLowerCase() : null,
    };
  }
  return Object.keys(out).length ? out : null;
}

/** A cell's words as a number Word would read: thousands separators, currency signs and a percent read past, brackets a negative. */
function formulaNumber(t) {
  const s = String(t ?? '').replace(/[\s,£$€¥]/g, '').replace(/^\((.*)\)$/, '-$1');
  return /^[-+]?\d*\.?\d+%?$/.test(s) ? Number(s.replace('%', '')) / (s.endsWith('%') ? 100 : 1) : null;
}

/**
 * A table formula's value: `=` then numbers, cell references (B2) and ranges
 * (B2:B4), + - * / and brackets, and SUM, AVERAGE, COUNT, MAX, MIN, PRODUCT
 * or ABS of any of them or of ABOVE, LEFT, BELOW or RIGHT. `textAt(r, c)`
 * gives a cell's words, null past the table. Throws on anything else.
 */
function tableFormulaValue(formula, textAt, row, col) {
  const src = String(formula || '').trim();
  const bad = () => new Error('A formula here is numbers, cells like B2 or B2:B4, + - * / and brackets, and SUM, AVERAGE, COUNT, MAX, MIN, PRODUCT or ABS of them or of ABOVE, LEFT, BELOW or RIGHT — =SUM(ABOVE), say.');
  if (!src.startsWith('=')) throw bad();
  const tokens = src.slice(1).toUpperCase().match(/\d*\.?\d+%?|[A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+|[A-Z]+|[-+*/(),]|\S/g) || [];
  let i = 0;
  const peek = () => tokens[i];
  const take = (t) => { if (tokens[i] !== t) throw bad(); i += 1; };
  const cellOf = (ref) => {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    const c = [...m[1]].reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
    return [Number(m[2]) - 1, c];
  };
  const direction = (dir) => {
    const step = { ABOVE: [-1, 0], BELOW: [1, 0], LEFT: [0, -1], RIGHT: [0, 1] }[dir];
    const out = [];
    for (let r = row + step[0], c = col + step[1]; ; r += step[0], c += step[1]) {
      const t = textAt(r, c);
      if (t == null) break;
      const n = formulaNumber(t);
      if (n == null) { if (out.length) break; continue; }
      out.push(n);
    }
    return out;
  };
  const range = (ref) => {
    const [a, b] = ref.split(':').map(cellOf);
    const out = [];
    for (let r = Math.min(a[0], b[0]); r <= Math.max(a[0], b[0]); r++) for (let c = Math.min(a[1], b[1]); c <= Math.max(a[1], b[1]); c++) { const n = formulaNumber(textAt(r, c)); if (n != null) out.push(n); }
    return out;
  };
  const FUNCS = {
    SUM: (v) => v.reduce((a, b) => a + b, 0),
    AVERAGE: (v) => (v.length ? v.reduce((a, b) => a + b, 0) / v.length : 0),
    COUNT: (v) => v.length,
    MAX: (v) => (v.length ? Math.max(...v) : 0),
    MIN: (v) => (v.length ? Math.min(...v) : 0),
    PRODUCT: (v) => (v.length ? v.reduce((a, b) => a * b, 1) : 0),
    ABS: (v) => Math.abs(v[0] ?? 0),
  };
  function factor() {
    const t = peek();
    if (t === '-') { i += 1; return -factor(); }
    if (t === '+') { i += 1; return factor(); }
    if (t === '(') { i += 1; const v = expr(); take(')'); return v; }
    if (t == null) throw bad();
    if (/^\d*\.?\d+%?$/.test(t)) { i += 1; return formulaNumber(t); }
    if (/^[A-Z]+\d+$/.test(t)) { i += 1; const [r, c] = cellOf(t); return formulaNumber(textAt(r, c)) ?? 0; }
    if (FUNCS[t]) {
      i += 1;
      take('(');
      const values = [];
      for (;;) {
        const a = peek();
        if (['ABOVE', 'LEFT', 'BELOW', 'RIGHT'].includes(a)) { i += 1; values.push(...direction(a)); }
        else if (/^[A-Z]+\d+:[A-Z]+\d+$/.test(a || '')) { i += 1; values.push(...range(a)); }
        else values.push(expr());
        if (peek() === ',') { i += 1; continue; }
        break;
      }
      take(')');
      return FUNCS[t](values);
    }
    throw bad();
  }
  function term() {
    let v = factor();
    while (peek() === '*' || peek() === '/') { const op = tokens[i++]; const w = factor(); v = op === '*' ? v * w : (w === 0 ? NaN : v / w); }
    return v;
  }
  function expr() {
    let v = term();
    while (peek() === '+' || peek() === '-') { const op = tokens[i++]; const w = term(); v = op === '+' ? v + w : v - w; }
    return v;
  }
  const value = expr();
  if (i !== tokens.length) throw bad();
  return value;
}

/** A formula's result as Word shows it in a number format, or as plainly as it can be. */
function formatFormulaResult(value, format) {
  if (!Number.isFinite(value)) return '!Zero Divide';
  if (format === '0%') return Math.round(value * 100) + '%';
  if (format === '0') return value.toFixed(0);
  // Any other picture: as many places as it has digits after its point,
  // grouped in thousands where it has a comma — 0.00, #,##0, #,##0.000.
  if (format && /[0#]/.test(format)) {
    const places = ((format.split('.')[1] || '').match(/[0#]/g) || []).length;
    return value.toLocaleString('en-GB', { minimumFractionDigits: places, maximumFractionDigits: places, useGrouping: format.includes(',') });
  }
  const places = Number.isInteger(value) ? 0 : 2;
  return value.toLocaleString('en-GB', { minimumFractionDigits: places, maximumFractionDigits: places });
}

function tableHead(body, at) {
  const firstRow = body.indexOf('<w:tr', at);
  const head = body.slice(at, firstRow === -1 ? at + 4000 : firstRow);
  const grid = /<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/.exec(head);
  const gridPx = grid ? [...grid[1].matchAll(/<w:gridCol\b[^>]*\bw:w="(\d+)"/g)].map((g) => twipsToPx(Number(g[1]))) : [];
  // Every paragraph in a table carries the table's columns to the window, so the
  // model grows with the square of them. Word itself stops at 63.
  if (gridPx.length > MOST_TABLE_COLUMNS) throw new Error('This document has a table with more columns than this program can open.');
  const tblW = /<w:tblW\b([^>]*)\/>/.exec(head);
  const w = tblW ? attrs(tblW[1]) : {};
  const tableWidth = w['w:type'] === 'pct'
    ? { type: 'pct', value: /%\s*$/.test(String(w['w:w'])) ? parseFloat(w['w:w']) * 50 : Number(w['w:w']) || 5000 }
    : w['w:type'] === 'dxa' && Number(w['w:w']) > 0 ? { type: 'dxa', value: Number(w['w:w']) }
    : null;
  // A table with every border explicitly off, laid out to fixed widths — a
  // sheet of labels — is drawn as Word draws one: no lines (the dashed
  // gridlines only), its own cell margins, the widths as given.
  const borders = /<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/.exec(head);
  const sides = borders ? [...borders[1].matchAll(/<w:(top|left|bottom|right|insideH|insideV|start|end)\b[^>]*\bw:val="([^"]*)"/g)] : [];
  const bare = sides.length >= 4 && sides.every((s) => s[2] === 'nil' || s[2] === 'none');
  const fixed = /<w:tblLayout\b[^>]*\bw:type="fixed"/.test(head);
  // A table whose columns run from the right (w:bidiVisual), as an Arabic or Hebrew table does.
  const rtl = /<w:bidiVisual\b(?![^>]*\bw:val="(?:0|false|off)")[^>]*\/?>/.test(head);
  const mar = /<w:tblCellMar\b[^>]*>([\s\S]*?)<\/w:tblCellMar>/.exec(head);
  const side = (name) => { const m = mar ? new RegExp('<w:' + name + '\\b[^>]*\\bw:w="(\\d+)"').exec(mar[1]) : null; return m ? twipsToPx(Number(m[1])) : null; };
  // Where the table sits between the margins (its own w:jc, not a paragraph's).
  const jc = /<w:jc\b[^>]*\bw:val="(center|right|end)"/.exec(head)?.[1];
  const align = jc === 'center' ? 'center' : jc ? 'right' : null;
  const look = bare || fixed || rtl || mar || align ? { bare, fixed, ...(rtl ? { rtl } : {}), ...(align ? { align } : {}), ...(mar ? { cellMarginPx: { left: side('left') ?? side('start') ?? 0, right: side('right') ?? side('end') ?? 0, top: side('top') ?? 0, bottom: side('bottom') ?? 0 } } : {}) } : null;
  // Its own borders, and the table style it names (whose borders are under its own).
  const styleId = /<w:tblStyle\b[^>]*\bw:val="([^"]*)"/.exec(head)?.[1] ?? null;
  // Which of the style's parts the table turns on: tblLook's switches, or the bits of its w:val —
  // absent, Word's own default for a new table (header row, first column, banded rows).
  const lookEl = /<w:tblLook\b([^>]*)\/>/.exec(head);
  const la = lookEl ? attrs(lookEl[1]) : {};
  const bits = la['w:val'] != null ? parseInt(la['w:val'], 16) : lookEl ? 0 : 0x04a0;
  const flag = (name, bit) => (la['w:' + name] != null ? la['w:' + name] === '1' || la['w:' + name] === 'true' : Boolean(bits & bit));
  // Its words for those who cannot see it (Table Properties → Alt Text).
  const caption = /<w:tblCaption\b[^>]*\bw:val="([^"]*)"/.exec(head)?.[1];
  const description = /<w:tblDescription\b[^>]*\bw:val="([^"]*)"/.exec(head)?.[1];
  const alt = caption || description ? { title: caption ? unesc(caption) : '', description: description ? unesc(description) : '' } : null;
  const styleLook = { firstRow: flag('firstRow', 0x20), lastRow: flag('lastRow', 0x40), firstColumn: flag('firstColumn', 0x80), lastColumn: flag('lastColumn', 0x100), noHBand: flag('noHBand', 0x200), noVBand: flag('noVBand', 0x400) };
  return { gridPx: gridPx.length ? gridPx : null, tableWidth, ...(look ? { look } : {}), borders: bordersOf(borders?.[0] ?? null), styleId, styleLook, ...(alt ? { alt } : {}) };
}

/** A row's own height, if the file sets one, and whether it is exact or a floor. */
function rowHead(body, at) {
  const firstCell = body.indexOf('<w:tc', at);
  const head = body.slice(at, firstCell === -1 ? at + 1000 : firstCell);
  // A header row (w:tblHeader) repeats at the top of each page the table runs onto.
  const header = {
    ...(/<w:tblHeader\b(?![^>]*w:val="(?:0|false|off)")/.test(head) ? { header: true } : {}),
    // A row that is not to break across pages (w:cantSplit).
    ...(/<w:cantSplit\b(?![^>]*w:val="(?:0|false|off)")/.test(head) ? { cantSplit: true } : {}),
  };
  const h = /<w:trHeight\b([^>]*)\/>/.exec(head);
  if (!h) return header;
  const a = attrs(h[1]);
  const val = Number(a['w:val']);
  return val > 0 ? { heightPx: twipsToPx(val), rule: a['w:hRule'] || 'atLeast', ...header } : header;
}

// The two numbering definitions the editor's list button can create. Each is a
// single-level `<w:abstractNum>` — level 0 is all the write side ever sets — with
// the hanging indent Word gives a fresh list. Kept deliberately minimal, in the
// spirit of the rest of this file: model what we write, nothing more.
const NUMBERING_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
const NUMBERING_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
const STYLES_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const STYLES_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const HYPERLINK_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const HEADER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const FOOTER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
const HEADER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const FOOTER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
/** What makes a band un-editable as plain text — flattening these loses them. */
const BAND_STRUCTURE = /<w:(fldSimple|fldChar|sdt)\b/;
/**
 * A page number or the count of pages, as the header and footer box writes
 * them: a simple field, which the box reads back as {PAGE} or {PAGES} and
 * writes again. A band holding only these is edited as text like any other.
 */
const BAND_PAGE_FIELD = /<w:fldSimple\b[^>]*\bw:instr="\s*(?:PAGE|NUMPAGES)\b[^"]*"[^>]*>[\s\S]*?<\/w:fldSimple>/g;
/** {PAGE}, {PAGES} and {NUMPAGES} in a line of the header and footer box. */
const BAND_TOKEN = /\{(PAGE|PAGES|NUMPAGES)\}/;

/**
 * One line of the header and footer box as a paragraph: its words in the
 * line's own look, {PAGE} and {PAGES} as the PAGE and NUMPAGES fields Word
 * reads (2.17.1 wrote the braces as words, so no page, print or PDF ever
 * showed a number). A line holding a tab is given a centre stop and a right
 * stop at the text's width, as Word's Header and Footer styles have: a tab
 * moves to the centre, a second to the right.
 */
function bandParagraphXml(line, { pPr = '', rPr = null, widthTwips = 9026 } = {}) {
  let props = pPr || '';
  if (line.includes('\t') && !/<w:tabs\b/.test(props)) {
    const tabs = '<w:tabs><w:tab w:val="center" w:pos="' + Math.round(widthTwips / 2) + '"/><w:tab w:val="right" w:pos="' + Math.round(widthTwips) + '"/></w:tabs>';
    // w:tabs follows w:pStyle, w:keepNext and the rest of that group, and leads w:spacing, w:ind and w:jc.
    props = !props ? '<w:pPr>' + tabs + '</w:pPr>'
      : /<w:(?:spacing|ind|jc|rPr)\b/.test(props) ? props.replace(/<w:(?:spacing|ind|jc|rPr)\b/, (m) => tabs + m)
        : props.replace(/<\/w:pPr>$/, () => tabs + '</w:pPr>');
  }
  const body = String(line).split(/(\{(?:PAGE|PAGES|NUMPAGES)\})/).filter((piece) => piece !== '').map((piece) => {
    const field = BAND_TOKEN.exec(piece);
    if (field && field[0] === piece) {
      const instr = field[1] === 'PAGE' ? 'PAGE' : 'NUMPAGES';
      return '<w:fldSimple w:instr=" ' + instr + ' "><w:r>' + (rPr || '') + '<w:t>1</w:t></w:r></w:fldSimple>';
    }
    return renderRun(rPr, piece);
  }).join('');
  return '<w:p>' + props + body + '</w:p>';
}
/** The watermark's paragraph: the one holding a VML text path. */
// The watermark's paragraph: the words' text path, or the picture's shape,
// which Word names WordPictureWatermark and a number.
const WATERMARK_P = /<v:textpath\b|\bid="WordPictureWatermark/;
const VML_NS = 'urn:schemas-microsoft-com:vml';
const VML_OFFICE_NS = 'urn:schemas-microsoft-com:office:office';
/** WordArt's plain-text shape, as Word declares it before every watermark. */
const SHAPETYPE_136 = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">'
  + '<v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/>'
  + '<v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/>'
  + '<v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas>'
  + '<v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>'
  + '<v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>'
  + '<o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';

/** A picture frame's shape type, as Word declares it before a VML picture — a signature line among them. */
const SHAPETYPE_75 = '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
  + '<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/>'
  + '<v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/>'
  + '<v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>'
  + '<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
  + '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';

/**
 * The watermark's paragraph as Word writes one: the shape type, then the
 * shape — centred on the margins, rotated, filled in the colour at half
 * opacity, its words a text path — in a run the spell checker leaves alone.
 */
function watermarkParagraph(text, colour, rotation) {
  const attr = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const fill = /^#?[0-9a-fA-F]{6}$/.test(String(colour)) ? '#' + String(colour).replace('#', '').toLowerCase() : String(colour || 'silver');
  const deg = Math.round(Number(rotation) || 0);
  return '<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict>' + SHAPETYPE_136
    + '<v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" type="#_x0000_t136"'
    + ' style="position:absolute;margin-left:0;margin-top:0;width:527.85pt;height:131.95pt;rotation:' + deg
    + ';z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"'
    + ' o:allowincell="f" fillcolor="' + attr(fill) + '" stroked="f">'
    + '<v:fill opacity=".5"/>'
    + '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="' + attr(text) + '"/>'
    + '</v:shape></w:pict></w:r></w:p>';
}
/**
 * A picture watermark's paragraph as Word writes one: the picture frame's
 * shape type, then the picture — centred on the margins, behind the body,
 * at the size given in points — washed out to a pale copy (Word's gain and
 * black level) unless asked not to be.
 */
function pictureWatermarkParagraph(rId, { widthPt, heightPt, washout = true, title = '' }) {
  const attr = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  return '<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict>' + SHAPETYPE_75
    + '<v:shape id="WordPictureWatermark1" o:spid="_x0000_s2051" type="#_x0000_t75"'
    + ' style="position:absolute;margin-left:0;margin-top:0;width:' + widthPt + 'pt;height:' + heightPt + 'pt'
    + ';z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"'
    + ' o:allowincell="f">'
    + '<v:imagedata r:id="' + rId + '" o:title="' + attr(title) + '"' + (washout ? ' gain="19661f" blacklevel="22938f"' : '') + '/>'
    + '</v:shape></w:pict></w:r></w:p>';
}

const COMMENTS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const COMMENTS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
/** The parts Word 2013 and later keep beside the comments: threads and resolved state, durable ids, dates. */
const COMMENT_COMPANIONS = ['word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml'];
const CHART_CT = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const EMPTY_COMMENTS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:comments>';
/** The image formats the insert accepts — what every Word since 2007 renders. */
const IMAGE_EXTENSIONS = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/webp': 'webp' };
/** CSS pixels to EMUs, the unit DrawingML measures in. 1px at 96dpi = 9525. */
const PX_TO_EMU = 9525;

/** One level of a list definition: its number format and text, half an inch further in per level. */
const lvlXml = (i, fmt, text, rPr = '') =>
  '<w:lvl w:ilvl="' + i + '"><w:start w:val="1"/><w:numFmt w:val="' + fmt + '"/>' +
  '<w:lvlText w:val="' + text + '"/><w:lvlJc w:val="left"/>' +
  '<w:pPr><w:ind w:left="' + (720 * (i + 1)) + '" w:hanging="360"/></w:pPr>' + rPr +
  '</w:lvl>';

/** Word's bullet list: a round bullet, then a hollow one, then a square, and round again below. */
const bulletAbstract = (id) => {
  const BULLETS = [
    ['&#61623;', '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>'],
    ['o', '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New" w:hint="default"/></w:rPr>'],
    ['&#61607;', '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:hint="default"/></w:rPr>'],
  ];
  let xml = '<w:abstractNum w:abstractNumId="' + id + '"><w:multiLevelType w:val="hybridMultilevel"/>';
  for (let i = 0; i < 9; i++) xml += lvlXml(i, 'bullet', BULLETS[i % 3][0], BULLETS[i % 3][1]);
  return xml + '</w:abstractNum>';
};

/** Word's numbered list: 1. a. i. and round again — nine levels, so Increase indent has somewhere to go. */
const numberAbstract = (id) => {
  const FMT = ['decimal', 'lowerLetter', 'lowerRoman'];
  let xml = '<w:abstractNum w:abstractNumId="' + id + '"><w:multiLevelType w:val="hybridMultilevel"/>';
  for (let i = 0; i < 9; i++) xml += lvlXml(i, FMT[i % 3], '%' + (i + 1) + '.');
  return xml + '</w:abstractNum>';
};

/** The multilevel list — 1. 1.1. 1.1.1. — each level's number carrying the ones above it. */
const outlineAbstract = (id) => {
  let xml = '<w:abstractNum w:abstractNumId="' + id + '"><w:multiLevelType w:val="multilevel"/>';
  for (let i = 0; i < 9; i++) {
    const text = Array.from({ length: i + 1 }, (_, k) => '%' + (k + 1)).join('.') + '.';
    xml += lvlXml(i, 'decimal', text);
  }
  return xml + '</w:abstractNum>';
};

/**
 * Home → Multilevel List's library, beyond the three every document gets:
 * each level's number format and text, and whether it is a legal level.
 * Each is written named, so a second use finds it rather than adding another.
 */
const LIST_LIBRARY = {
  // 1) a) i), then (1) (a) (i), then 1. a. i.
  outlineParen: { name: 'Rutba 1) a) i)', levels: [['decimal', '%1)'], ['lowerLetter', '%2)'], ['lowerRoman', '%3)'], ['decimal', '(%4)'], ['lowerLetter', '(%5)'], ['lowerRoman', '(%6)'], ['decimal', '%7.'], ['lowerLetter', '%8.'], ['lowerRoman', '%9.']] },
  // I. A. 1. a) (1) (a) (i) (a) (i), the outline a report is written to.
  outlineRoman: { name: 'Rutba I. A. 1. a)', levels: [['upperRoman', '%1.'], ['upperLetter', '%2.'], ['decimal', '%3.'], ['lowerLetter', '%4)'], ['decimal', '(%5)'], ['lowerLetter', '(%6)'], ['lowerRoman', '(%7)'], ['lowerLetter', '(%8)'], ['lowerRoman', '(%9)']] },
  // Article I. Section 1.01 (a) (i), a contract's: the second level legal, its numbers in figures.
  legal: { name: 'Rutba Article I. Section 1.01', levels: [['upperRoman', 'Article %1.'], ['decimalZero', 'Section %1.%2', true], ['lowerLetter', '(%3)'], ['lowerRoman', '(%4)'], ['decimal', '%5)'], ['lowerLetter', '%6)'], ['lowerRoman', '%7)'], ['lowerLetter', '%8.'], ['lowerRoman', '%9.']] },
};

const libraryAbstract = (id, style) => {
  const def = LIST_LIBRARY[style];
  let xml = '<w:abstractNum w:abstractNumId="' + id + '"><w:multiLevelType w:val="multilevel"/><w:name w:val="' + def.name + '"/>';
  def.levels.forEach(([fmt, text, legal], i) => {
    xml += '<w:lvl w:ilvl="' + i + '"><w:start w:val="1"/><w:numFmt w:val="' + fmt + '"/>' + (legal ? '<w:isLgl/>' : '')
      + '<w:lvlText w:val="' + text + '"/><w:lvlJc w:val="left"/>'
      + '<w:pPr><w:ind w:left="' + (720 * (i + 1)) + '" w:hanging="' + (legal || /Article/.test(text) ? 1080 : 360) + '"/></w:pPr></w:lvl>';
  });
  return xml + '</w:abstractNum>';
};

/**
 * A paragraph style put in a list: its `w:numPr` (given whole) set in its
 * `w:pPr`, after the keeps, the break and the frame as the schema orders
 * them; a style with no `w:pPr` is given one before its run properties.
 */
function withStyleNumPr(stylesXml, styleId, numPr) {
  const re = new RegExp('(<w:style\\b[^>]*\\bw:styleId="' + esc(styleId).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*>)([\\s\\S]*?)(</w:style>)');
  return stylesXml.replace(re, (whole, open, inner, close) => {
    const pPr = /<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(inner);
    if (!pPr) {
      const rPr = inner.search(/<w:rPr\b|<w:tblPr\b/);
      const at = rPr >= 0 ? rPr : inner.length;
      return open + inner.slice(0, at) + '<w:pPr>' + numPr + '</w:pPr>' + inner.slice(at) + close;
    }
    let body = pPr[0].endsWith('/>') ? '' : pPr[0].replace(/^<w:pPr\b[^>]*>/, '').replace(/<\/w:pPr>$/, '');
    body = body.replace(/<w:numPr\b[^>]*\/>|<w:numPr\b[^>]*>[\s\S]*?<\/w:numPr>/, '');
    let at = 0;
    for (const m of body.matchAll(/<w:(?:pStyle|keepNext|keepLines|pageBreakBefore|framePr|widowControl)\b[^>]*\/>|<w:framePr\b[^>]*>[\s\S]*?<\/w:framePr>/g)) at = m.index + m[0].length;
    const rebuilt = '<w:pPr>' + body.slice(0, at) + numPr + body.slice(at) + '</w:pPr>';
    return open + inner.slice(0, pPr.index) + rebuilt + inner.slice(pPr.index + pPr[0].length) + close;
  });
}

/** The list styles Home → Multilevel List offers, by key: Word's own three, then the library's. */
export const LIST_STYLES = ['bullet', 'number', 'outline', ...Object.keys(LIST_LIBRARY)];

const numDef = (numId, abstractId) =>
  '<w:num w:numId="' + numId + '"><w:abstractNumId w:val="' + abstractId + '"/></w:num>';

/** Insert → 3D Models: the suite's own extension, namespace and relationship for a model kept beside its picture. */
const MODEL3D_URI = '{5E2C9A41-7B3D-4F6A-9C18-3D0A6E1B2F77}';
const MODEL3D_NS = 'http://schemas.rutba.io/office/2026/model3d';
const MODEL3D_REL = 'http://schemas.rutba.io/office/2026/relationships/model3d';
const round1 = (v) => Math.round((Number(v) || 0) * 10) / 10;
function model3dTag(rId, view = {}) {
  return '<r3d:model xmlns:r3d="' + MODEL3D_NS + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + rId + '" yaw="' + round1(view.yaw) + '" pitch="' + round1(view.pitch) + '" roll="' + round1(view.roll) + '"/>';
}
/** The view a 3D model's picture is drawn at, from its drawing. */
function model3dView(drawingXml) {
  const tag = /<r3d:model\b([^>]*)\/>/.exec(drawingXml)?.[1] ?? '';
  const a = attrs(tag);
  return { yaw: Number(a.yaw) || 0, pitch: Number(a.pitch) || 0, roll: Number(a.roll) || 0 };
}

/** `xml` with every table inside it overwritten by spaces, so offsets into it stay true. */
function blankNestedTables(xml) {
  let out = xml;
  let depth = 0;
  let from = 0;
  for (const m of xml.matchAll(/<w:tbl\b[^>]*?(\/?)>|<\/w:tbl>/g)) {
    if (m[0] === '</w:tbl>') {
      depth -= 1;
      if (depth === 0) out = out.slice(0, from) + ' '.repeat(m.index + m[0].length - from) + out.slice(m.index + m[0].length);
    } else if (m[1] !== '/') {
      if (depth === 0) from = m.index;
      depth += 1;
    }
  }
  return out;
}

/**
 * A drawing's alt text and title (`descr`, `title`) set on its docPr and
 * every cNvPr in it, an attribute already there replaced.
 */
export function withAltText(xml, { descr = null, title = null } = {}) {
  return String(xml).replace(/<(wp:docPr|pic:cNvPr)\b([^>]*?)(\/?)>/g, (m, tag, rest, close) => {
    let a = rest.replace(/\s(descr|title)="[^"]*"/g, '');
    if (descr != null) a += ' descr="' + esc(String(descr)) + '"';
    if (title != null) a += ' title="' + esc(String(title)) + '"';
    return '<' + tag + a + close + '>';
  });
}

export class Document {
  constructor(pkg) {
    this.pkg = pkg;
    this.mainPart = pkg.mainDocument();
    if (!this.mainPart.startsWith('word/')) {
      throw new Error('not a word processing package: ' + this.mainPart);
    }
    this.xml = pkg.text(this.mainPart);
    this.dirty = false;
    // What the package's main part currently HOLDS. `save()` moves it; undo
    // compares against it — see `restore()` for the bug this closes.
    this._flushed = this.xml;
    // SIDE parts (headers, footers, comments) an edit has touched or is
    // about to touch. Snapshots capture these so undo can put one back;
    // empty until the first such edit, so ordinary typing pays nothing.
    this._undoParts = new Set();
  }

  /** A document from its bytes, or from a package already read (see `OoxmlPackage.readAsync`). */
  static open(buf) { return new Document(buf instanceof OoxmlPackage ? buf : OoxmlPackage.read(buf)); }

  /** Body content, with the surrounding document element held verbatim. */
  _body() {
    const open = /<w:body(\s[^>]*)?>/.exec(this.xml);
    if (!open) throw new Error('document has no <w:body>');
    const close = this.xml.lastIndexOf('</w:body>');
    return {
      prefix: this.xml.slice(0, open.index + open[0].length),
      body: this.xml.slice(open.index + open[0].length, close),
      suffix: this.xml.slice(close),
    };
  }

  // ---- reading -------------------------------------------------------------

  /**
   * Top-level paragraphs. Paragraphs nested inside tables and content controls
   * are deliberately excluded — addressing them by a flat index would be a trap,
   * because inserting a table row would silently renumber every later index.
   */
  paragraphs() {
    // Cached against the XML it was read from.
    //
    // Without this, `paragraph(index)` rescans the entire body, and a caller
    // building a block list calls it once per paragraph — quadratic in the
    // length of the document. It cost 2.6 seconds a keystroke on a
    // fifty-eight-page report before anyone noticed, because every document
    // anyone had tested with was short.
    //
    // The key is the XML string itself rather than a dirty flag: every edit
    // replaces it, so a stale cache is not expressible.
    if (this._paragraphsFor === this.xml) return this._paragraphs;

    const { body } = this._body();
    const out = [];
    let depth = 0;
    // A text box's paragraphs are the box's, not the flow's: read as the flow's
    // they took the place of the paragraph that anchors the box.
    const re = /<w:(tbl|sdt|txbxContent)\b[^>]*?(\/?)>|<\/w:(tbl|sdt|txbxContent)>|<w:p\b[^>]*?(\/?)>|<\/w:p>/g;
    let m;
    let pStart = -1;
    while ((m = re.exec(body))) {
      const tag = m[0];
      if (/^<w:(tbl|sdt|txbxContent)\b/.test(tag) && !tag.endsWith('/>')) { depth += 1; continue; }
      if (/^<\/w:(tbl|sdt|txbxContent)>/.test(tag)) { depth -= 1; continue; }
      if (depth > 0) continue;
      if (/^<w:p\b/.test(tag)) {
        if (tag.endsWith('/>')) {
          out.push({ index: out.length, xml: tag, start: m.index, end: m.index + tag.length, text: '' });
        } else {
          pStart = m.index;
        }
        continue;
      }
      if (tag === '</w:p>' && pStart >= 0) {
        const xml = body.slice(pStart, m.index + tag.length);
        out.push({ index: out.length, xml, start: pStart, end: m.index + tag.length, text: textOf(xml.includes('<w:txbxContent') ? stripTextBoxes(xml) : xml) });
        pStart = -1;
      }
    }
    this._paragraphsFor = this.xml;
    this._paragraphs = out;
    return out;
  }

  text() { return this.paragraphs().map((p) => p.text).join('\n'); }

  /**
   * EVERY editable paragraph in document order — top-level AND inside table
   * cells — with a `container` naming the cell each nested one lives in.
   *
   * This is the EDIT address space, the one the editor's caret walks since
   * tables became editable. `paragraphs()` above keeps its original contract
   * (top-level only) for the callers that address a document's prose —
   * `text()`, `setParagraphText`, the fidelity tests.
   *
   * `container` is `null` for a body paragraph, or a path key such as
   * `t1024:r2:c0` — the table's start offset in the body, then row and cell
   * ordinals, extended again for a nested table (`t1024:r1:c1:t2048:r0:c0`).
   * The key is stable within one version of the XML, which is all the editor
   * compares: every edit replaces the XML and the list is recomputed. Two
   * blocks share a container exactly when they live in the same cell, and that
   * equality is what the view's boundary guards are built on.
   *
   * A `w:sdt` subtree is opaque here, exactly as in `paragraphs()`: a content
   * control's paragraphs are structure the editor must not rebuild, wherever
   * the control sits. `cellBlocks` in table.js flags the same paragraphs
   * `inSdt` so the two scans agree about what is addressable.
   */
  /**
   * A table style's own look, along its basedOn chain: its borders (tblPr's
   * tblBorders), its cells' shading (tcPr's shd) — Table Grid's lines, a
   * shaded style's fill — and its conditional parts (header and total rows,
   * first and last columns, bands of rows and columns, corner cells) with the
   * band sizes, which the page lays over each cell by where it stands.
   * Cached against the styles part it was read from.
   */
  _tableStyleLook(id) {
    if (!id) return { borders: null, fill: null, parts: {}, rowBand: 1, colBand: 1 };
    const xml = this.pkg.has('word/styles.xml') ? this.pkg.text('word/styles.xml') : '';
    if (this._tableStylesFor !== xml) {
      this._tableStylesFor = xml;
      this._tableStyles = new Map();
      for (const m of xml.matchAll(/<w:style\b[^>]*\bw:type="table"[^>]*>([\s\S]*?)<\/w:style>/g)) {
        const sid = /\bw:styleId="([^"]*)"/.exec(m[0])?.[1];
        if (!sid) continue;
        // Its own tblPr and tcPr, not a conditional part's.
        const own = m[1].replace(/<w:tblStylePr\b[\s\S]*?<\/w:tblStylePr>/g, '');
        // Its conditional parts — header and total rows, first and last columns, bands, corners — each
        // its shading, its lines and its words' weight, slant and colour.
        const parts = {};
        for (const p of m[1].matchAll(/<w:tblStylePr\b[^>]*\bw:type="([^"]+)"[^>]*>([\s\S]*?)<\/w:tblStylePr>/g)) {
          const fill = /<w:shd\b[^>]*\bw:fill="([0-9a-fA-F]{6})"/.exec(p[2])?.[1];
          const rPr = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/.exec(p[2])?.[1] ?? '';
          const on = (tag) => { const e = new RegExp('<w:' + tag + '\\b([^>]*)\\/>').exec(rPr); return e ? !/w:val="(0|false|off)"/.test(e[1]) : undefined; };
          const colour = /<w:color\b[^>]*\bw:val="([0-9a-fA-F]{6})"/.exec(rPr)?.[1];
          parts[p[1]] = {
            ...(fill ? { fill: '#' + fill.toLowerCase() } : {}),
            ...(bordersOf(/<w:tcBorders\b[^>]*>[\s\S]*?<\/w:tcBorders>/.exec(p[2])?.[0] ?? null) ? { borders: bordersOf(/<w:tcBorders\b[^>]*>[\s\S]*?<\/w:tcBorders>/.exec(p[2])[0]) } : {}),
            ...(on('b') !== undefined ? { bold: on('b') } : {}),
            ...(on('i') !== undefined ? { italic: on('i') } : {}),
            ...(colour ? { colour: '#' + colour.toLowerCase() } : {}),
          };
        }
        this._tableStyles.set(sid, {
          parts,
          rowBand: Number(/<w:tblStyleRowBandSize\b[^>]*\bw:val="(\d+)"/.exec(own)?.[1]) || null,
          colBand: Number(/<w:tblStyleColBandSize\b[^>]*\bw:val="(\d+)"/.exec(own)?.[1]) || null,
          basedOn: /<w:basedOn\b[^>]*\bw:val="([^"]*)"/.exec(own)?.[1] ?? null,
          borders: bordersOf(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/.exec(own)?.[0] ?? null),
          fill: (() => { const f = /<w:tcPr\b[^>]*>[\s\S]*?<w:shd\b[^>]*\bw:fill="([0-9a-fA-F]{6})"/.exec(own)?.[1]; return f ? '#' + f.toLowerCase() : null; })(),
        });
      }
    }
    const look = { borders: null, fill: null, parts: {}, rowBand: null, colBand: null };
    for (let sid = id, depth = 0; sid && depth < 12; depth++) {
      const st = this._tableStyles.get(sid);
      if (!st) break;
      if (st.borders) look.borders = { ...st.borders, ...(look.borders || {}) };
      if (!look.fill && st.fill) look.fill = st.fill;
      // A part the style itself gives is the style's; one only its base gives is the base's.
      for (const [type, part] of Object.entries(st.parts || {})) look.parts[type] = { ...part, ...(look.parts[type] || {}), ...(part.borders || look.parts[type]?.borders ? { borders: { ...(part.borders || {}), ...(look.parts[type]?.borders || {}) } } : {}) };
      look.rowBand = look.rowBand || st.rowBand;
      look.colBand = look.colBand || st.colBand;
      sid = st.basedOn;
    }
    look.rowBand = look.rowBand || 1;
    look.colBand = look.colBand || 1;
    return look;
  }

  editParagraphs() {
    if (this._editParagraphsFor === this.xml) return this._editParagraphs;

    const { body } = this._body();
    const out = [];
    const re = /<w:(tbl|tr|tc|sdt|txbxContent)\b[^>]*?(\/?)>|<\/w:(tbl|tr|tc|sdt|txbxContent)>|<w:p\b[^>]*?(\/?)>|<\/w:p>/g;
    const stack = [];
    let sdtDepth = 0;
    // A table inside a body-level content control: its paragraphs stay opaque
    // (cellBlocks flags them `inSdt` and the zip in _assignBlockIndices skips
    // them), so they must not be listed here either.
    let sdtTableDepth = 0;
    // A text box's paragraphs belong to the paragraph that anchors the box —
    // `_paragraphTextBoxes` reads them from there. Listing them IN THE FLOW
    // made a cover page's text box lines into body paragraphs and LOST the
    // paragraph that carried the box.
    //
    // They are listed now, but as a story of their own, the way Word keeps a
    // text box's words: after every body paragraph, each carrying the
    // container `x<offset of its w:txbxContent>`, so a caret can live in a box
    // and type there while the body's indices — and every adjacency the
    // editor's guards rely on — are exactly what they were. Only a box whose
    // anchor is a plain body paragraph (not a cell's, not a content
    // control's) and whose content is paragraphs alone is listed; any other
    // box stays opaque and is drawn from its anchor, read-only, as before.
    // A box's VML twin in `mc:Fallback` is never listed: it repeats the words.
    let boxDepth = 0;
    const fallbacks = [...body.matchAll(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g)].map((f) => [f.index, f.index + f[0].length]);
    const inFallback = (at) => fallbacks.some(([a, b]) => at >= a && at < b);
    let openBox = null; // the addressable box being read: { content, pStart }
    const pendingBoxes = []; // its paragraphs, waiting for the anchor to close
    const boxParas = []; // every box's paragraphs, listed after the body
    const boxIndex = new Map(); // txbxContent offset -> its paragraphs
    let pStart = -1;
    let key = null; // the container key for the innermost open cell, or null

    const rebuildKey = () => {
      key = null;
      const parts = [];
      for (const f of stack) {
        if (f.tag === 'tbl') parts.push('t' + f.id);
        else if (f.tag === 'tr') parts.push('r' + f.index);
        else if (f.tag === 'tc') parts.push('c' + f.index);
      }
      if (parts.length) key = parts.join(':');
    };
    // What the page needs to draw a top-level table's cell as the file draws
    // it: the grid and width (once per table, carried by each paragraph in
    // it), a cell's span, a row's height. A nested table draws flat.
    const tableMeta = () => {
      if (stack.length !== 3 || stack[0].tag !== 'tbl') return {};
      const [tbl, tr, tc] = stack;
      return {
        ...(tbl.gridPx ? { gridPx: tbl.gridPx, tableWidth: tbl.tableWidth } : {}),
        ...(tbl.look ? { tableLook: tbl.look } : {}),
        ...(tc.vAlign ? { cellVAlign: tc.vAlign } : {}),
        ...(tc.span > 1 ? { cellSpan: tc.span } : {}),
        ...(tr.heightPx ? { rowHeightPx: tr.heightPx, rowRule: tr.rule } : {}),
        ...(tr.header ? { rowHeader: true } : {}),
        ...(tr.cantSplit ? { rowCantSplit: true } : {}),
        ...(tbl.alt ? { tableAlt: tbl.alt } : {}),
        // The table's lines ride every paragraph in it, a cell's own lines and shading its paragraphs.
        ...(tbl.borders ? { tableBorders: tbl.borders } : {}),
        ...(tc.cellBorders ? { cellBorders: tc.cellBorders } : {}),
        ...(tc.fill ? { cellFill: tc.fill } : {}),
        ...(tc.turn ? { cellDirection: tc.turn } : {}),
        ...(tbl.tableStyle ? { tableStyle: tbl.tableStyle } : {}),
      };
    };

    let m;
    while ((m = re.exec(body))) {
      const tag = m[0];
      if (m[1] || m[3]) { // open/self-close or close of tbl|tr|tc|sdt|txbxContent
        const name = m[1] ?? m[3];
        if (name === 'txbxContent') {
          if (m[1] && m[2] !== '/') {
            if (boxDepth === 0 && !openBox && pStart >= 0 && stack.length === 0 && sdtDepth === 0 && !inFallback(m.index)) {
              const close = body.indexOf('</w:txbxContent>', m.index);
              const inner = close >= 0 ? body.slice(m.index + tag.length, close) : '';
              if (close >= 0 && !/<w:(?:tbl|sdt|txbxContent)\b/.test(inner)) {
                openBox = { content: m.index, pStart: -1, paras: [] };
                continue;
              }
            }
            boxDepth += 1;
          } else if (m[3]) {
            if (openBox && boxDepth === 0) { pendingBoxes.push(openBox); openBox = null; continue; }
            boxDepth = Math.max(0, boxDepth - 1);
          }
          continue;
        }
        if (boxDepth > 0) continue;
        if (name === 'sdt') {
          if (m[1] && m[2] !== '/') sdtDepth += 1;
          else if (m[3]) sdtDepth = Math.max(0, sdtDepth - 1);
          continue;
        }
        if (sdtDepth > 0) { // structure inside a content control is opaque
          if (name === 'tbl') {
            if (m[1] && m[2] !== '/') sdtTableDepth += 1;
            else if (m[3]) sdtTableDepth = Math.max(0, sdtTableDepth - 1);
          }
          continue;
        }
        if (m[1]) {
          if (m[2] === '/') continue; // an empty element — nothing to enter
          if (name === 'tbl') {
            const head = tableHead(body, m.index);
            // The table's lines: its style's, each side its own where it gives one.
            const styled = this._tableStyleLook(head.styleId);
            const borders = styled.borders || head.borders ? { ...(styled.borders || {}), ...(head.borders || {}) } : null;
            // The style it names and its switches ride along even with no parts to draw: Table Design shows them.
            const tableStyle = { id: head.styleId, fill: styled.fill, parts: styled.parts, rowBand: styled.rowBand, colBand: styled.colBand, look: head.styleLook };
            stack.push({ tag: 'tbl', id: m.index, nextRow: 0, ...head, borders, tableStyle });
          }
          else if (name === 'tr') {
            const top = stack[stack.length - 1];
            stack.push({ tag: 'tr', index: top?.tag === 'tbl' ? top.nextRow++ : 0, nextCell: 0, ...rowHead(body, m.index) });
          } else {
            const top = stack[stack.length - 1];
            // A vMerge continuation cell exists in the file but not on the
            // page (the restart above covers it), so its paragraphs are
            // flagged: a caret must not be walked into an invisible cell.
            const head = (() => {
              const firstP = body.indexOf('<w:p', m.index);
              return body.slice(m.index, firstP === -1 ? m.index + 400 : firstP);
            })();
            const hidden = /<w:vMerge\b(?![^>]*w:val="restart")/.test(head);
            const span = /<w:gridSpan\b[^>]*\bw:val="(\d+)"/.exec(head);
            const vAlign = /<w:vAlign\b[^>]*\bw:val="(center|bottom)"/.exec(head);
            // The cell's own lines and shading, over the table's.
            const cellBorders = bordersOf(/<w:tcBorders\b[^>]*>([\s\S]*?)<\/w:tcBorders>/.exec(head)?.[0] ?? null);
            const fill = /<w:shd\b[^>]*\bw:fill="([0-9a-fA-F]{6})"/.exec(head)?.[1];
            // Words turned to read upwards (btLr) or downwards (tbRl).
            const turn = /<w:textDirection\b[^>]*\bw:val="(btLr|tbRl|tbRlV|tbLrV)"/.exec(head)?.[1];
            stack.push({ tag: 'tc', index: top?.tag === 'tr' ? top.nextCell++ : 0, hidden, span: span ? Number(span[1]) : 1, ...(vAlign ? { vAlign: vAlign[1] } : {}), ...(cellBorders ? { cellBorders } : {}), ...(fill ? { fill: '#' + fill.toLowerCase() } : {}), ...(turn ? { turn: turn === 'btLr' ? 'up' : 'down' } : {}) });
          }
        } else {
          for (let i = stack.length - 1; i >= 0; i--) {
            if (stack[i].tag === name) { stack.length = i; break; }
          }
        }
        rebuildKey();
        continue;
      }

      // a <w:p …> or </w:p>
      if (boxDepth > 0) continue;
      if (openBox) {
        if (/^<w:p\b/.test(tag)) {
          if (tag.endsWith('/>')) openBox.paras.push({ xml: tag, start: m.index, end: m.index + tag.length, text: '' });
          else openBox.pStart = m.index;
        } else if (tag === '</w:p>' && openBox.pStart >= 0) {
          const xml = body.slice(openBox.pStart, m.index + tag.length);
          openBox.paras.push({ xml, start: openBox.pStart, end: m.index + tag.length, text: textOf(xml) });
          openBox.pStart = -1;
        }
        continue;
      }
      // A BODY-LEVEL content control's paragraphs are listed, read-only: a
      // cover page, a table of contents, a bound field are all sdt, and a
      // page that skipped them opened a fifteen-page tender on its second
      // page. Inside a table cell the control stays opaque, as cellBlocks
      // expects; a table inside a body-level control stays opaque too.
      if (sdtDepth > 0 && (stack.length > 0 || sdtTableDepth > 0)) continue;
      const inSdt = sdtDepth > 0 || undefined;
      const top = stack[stack.length - 1];
      if (top && top.tag !== 'tc') continue; // a stray paragraph under tbl/tr — not a valid home
      const hiddenCell = stack.some((f) => f.tag === 'tc' && f.hidden) || undefined;
      if (/^<w:p\b/.test(tag)) {
        if (tag.endsWith('/>')) {
          out.push({ index: out.length, xml: tag, start: m.index, end: m.index + tag.length, text: '', container: key, ...tableMeta(), ...(hiddenCell ? { hiddenCell } : {}), ...(inSdt ? { inSdt } : {}) });
        } else {
          pStart = m.index;
        }
        continue;
      }
      if (tag === '</w:p>' && pStart >= 0) {
        const xml = body.slice(pStart, m.index + tag.length);
        const own = xml.includes('<w:txbxContent') ? stripTextBoxes(xml) : xml;
        out.push({ index: out.length, xml, start: pStart, end: m.index + tag.length, text: textOf(own), container: key, ...tableMeta(), ...(hiddenCell ? { hiddenCell } : {}), ...(inSdt ? { inSdt } : {}) });
        for (const b of pendingBoxes) boxParas.push({ ...b, anchor: out.length - 1 });
        pendingBoxes.length = 0;
        pStart = -1;
      }
    }

    // The text boxes' story, after the body: each box's paragraphs in order,
    // each knowing its box (the offset of its content) and its anchor.
    for (const b of boxParas) {
      const indices = [];
      for (const p of b.paras) {
        indices.push(out.length);
        out.push({ index: out.length, ...p, container: 'x' + b.content, box: { content: b.content, anchor: b.anchor } });
      }
      boxIndex.set(b.content, indices);
    }

    this._editParagraphsFor = this.xml;
    this._editParagraphs = out;
    this._boxIndex = boxIndex;
    return out;
  }

  /**
   * The body in DOCUMENT ORDER — paragraphs and tables interleaved as the author
   * wrote them.
   *
   * Separate from `paragraphs()` on purpose. That method's flat index is the
   * editor's address space and must keep counting top-level paragraphs only;
   * renumbering it to make room for tables would move every caret in the
   * document. So this is a second, read-only view for the renderer: a paragraph
   * block carries its paragraph index, a table block carries the parsed table.
   *
   * @returns {Array<{kind:'paragraph', paragraphIndex:number}|{kind:'table', table:object}>}
   */
  blocks() {
    const { body } = this._body();
    // Paragraph entries carry EDIT-space indices — the renderer resolves them
    // against the editor's block list, which is that space. The body subset of
    // editParagraphs() has the same paragraphs at the same offsets as
    // paragraphs(); only the numbering differs once a table has contributed
    // its cells.
    const byStart = new Map(
      this.editParagraphs().filter((p) => p.container === null).map((p) => [p.start, p.index]),
    );
    const out = [];

    // One scan, tracking tbl/sdt/txbxContent depth exactly as editParagraphs()
    // does so the two views cannot disagree about which paragraphs are top
    // level: a body-level content control's paragraphs are (read-only), a
    // table inside one is not, and a text box's are never.
    const re = /<w:(tbl|sdt|txbxContent)\b[^>]*?(\/?)>|<\/w:(tbl|sdt|txbxContent)>|<w:p\b[^>]*?(\/?)>|<\/w:p>/g;
    let depth = 0;
    let sdtDepth = 0;
    let boxDepth = 0;
    let tblStart = -1;
    let m;
    while ((m = re.exec(body))) {
      const tag = m[0];
      if (/^<w:txbxContent\b/.test(tag) && !tag.endsWith('/>')) { boxDepth += 1; continue; }
      if (tag === '</w:txbxContent>') { boxDepth = Math.max(0, boxDepth - 1); continue; }
      if (boxDepth > 0) continue;
      if (/^<w:tbl\b/.test(tag) && !tag.endsWith('/>')) {
        if (depth === 0 && sdtDepth === 0) tblStart = m.index;
        depth += 1;
        continue;
      }
      if (/^<w:sdt\b/.test(tag) && !tag.endsWith('/>')) { sdtDepth += 1; continue; }
      if (tag === '</w:sdt>') { sdtDepth = Math.max(0, sdtDepth - 1); continue; }
      if (tag === '</w:tbl>') {
        depth -= 1;
        if (depth === 0 && sdtDepth === 0 && tblStart >= 0) {
          const table = parseTable(body.slice(tblStart, m.index + tag.length));
          // Its style's lines under its own, and the style's parts — printed as the page draws them.
          const head = tableHead(body, tblStart);
          const styled = this._tableStyleLook(head.styleId);
          if (styled.borders) table.borders = { ...styled.borders, ...(table.borders || {}) };
          if (styled.fill || Object.keys(styled.parts).length) table.tableStyle = { fill: styled.fill, parts: styled.parts, rowBand: styled.rowBand, colBand: styled.colBand, look: head.styleLook };
          this._assignBlockIndices(table, tblStart, m.index + tag.length);
          out.push({ kind: 'table', table });
          tblStart = -1;
        }
        continue;
      }
      if (depth > 0) continue;
      if (/^<w:p\b/.test(tag) && byStart.has(m.index)) {
        out.push({ kind: 'paragraph', paragraphIndex: byStart.get(m.index) });
      }
    }
    return out;
  }

  /**
   * Give each editable cell paragraph in a parsed table its EDIT-SPACE index,
   * so the renderer can address it — a `data-block` on a cell paragraph is what
   * lets a caret live there.
   *
   * The pairing is a zip in document order: `editParagraphs()` lists this
   * table's paragraphs in XML order, and walking the parse tree — each cell's
   * blocks in sequence, recursing into a nested table at its position — visits
   * the same paragraphs in the same order. Both scans treat a `w:sdt` subtree
   * as opaque (`inSdt` on the parse side), so the two sequences agree by
   * construction. If they ever disagree — a shape neither scan foresaw — the
   * table is left unindexed and renders read-only, which degrades honestly
   * instead of putting a caret in the wrong cell.
   */
  _assignBlockIndices(table, from, to) {
    const inside = this.editParagraphs().filter(
      (p) => p.container !== null && p.start >= from && p.end <= to,
    );
    const seq = [];
    const walkBlocks = (blocks) => {
      for (const b of blocks) {
        if (b.inSdt) continue;
        if (b.kind === 'table') { walkTable(b.table); continue; }
        seq.push(b);
      }
    };
    const walkTable = (t) => {
      for (const row of t.rows) for (const cell of row.cells) walkBlocks(cell.blocks);
    };
    walkTable(table);
    if (seq.length !== inside.length) return;
    seq.forEach((b, i) => { b.blockIndex = inside[i].index; });
  }

  /** Page size and margins from `w:sectPr`, in CSS pixels — and the page colour. */
  section() {
    const { body } = this._body();
    // The first section, exactly as it always read — unless an envelope was
    // added in front of the letter (see `mainSectPr`): then the letter's.
    const main = mainSectPr(body);
    const first = /<w:sectPr\b/.exec(body);
    if (!main || !first || main.index === first.index) return { ...parseSection(body), background: this.pageColour() };
    return { ...parseSection(main[0]), evenAndOdd: /<w:evenAndOddHeaders\b[^>]*\/?>/.test(body), background: this.pageColour() };
  }

  /**
   * Every section, in order: where it ends (the edit-space index of its last
   * paragraph — the one carrying its `w:sectPr` — or null for the last
   * section, which the body's own `w:sectPr` closes), the break that starts
   * the one after it, and its page. A merged letter has one per record; a
   * letter with an envelope added has the envelope's first.
   */
  sections() {
    const out = [];
    for (const p of this.editParagraphs()) {
      if (p.container !== null) continue;
      const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>/.exec(p.xml);
      const brk = paragraphSectionBreak(pPr ? pPr[0] : null);
      if (brk) out.push({ endsAt: p.index, type: brk.type, ...pageOf(brk.sectPr), ...sectionKind(brk.sectPr), sectPrXml: brk.sectPr });
    }
    // The last section is closed by the body's own `w:sectPr`, last in it.
    const { body } = this._body();
    const all = [...body.matchAll(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)];
    const last = all.length ? all[all.length - 1][0] : '';
    out.push({ endsAt: null, type: null, ...pageOf(last), ...sectionKind(last), sectPrXml: last });
    return out;
  }

  // ---- mailings: envelopes and labels ---------------------------------------

  /** Word's Envelope Address and Envelope Return styles, written once where the file has neither. */
  _ensureEnvelopeStyles() {
    this.ensureParagraphStyles();
    const part = 'word/styles.xml';
    const xml = this.pkg.text(part);
    if (/<w:style\b[^>]*\bw:styleId="EnvelopeAddress"/.test(xml)) return;
    this.pkg.write_(part, xml.replace('</w:styles>', () => ENVELOPE_STYLES_XML + '</w:styles>'));
  }

  /**
   * The envelope Mailings → Envelopes added in front of the letter, read
   * back — its size, the delivery and return addresses as lines, and the
   * last paragraph of its section — or null when there is none.
   */
  envelope() {
    const sections = this.sections();
    if (sections.length < 2 || !sections[0].envelope) return null;
    const first = sections[0];
    const paras = this.editParagraphs().filter((p) => p.container === null && p.index <= first.endsAt);
    const linesOf = (style) => paras.filter((p) => new RegExp('<w:pStyle\\b[^>]*w:val="' + style + '"').test(p.xml)).flatMap((p) => textOf(p.xml).split('\n')).filter((l) => l.trim());
    return {
      size: ENVELOPE_SIZES.find((s) => s.code === first.code)?.id ?? null,
      widthPx: first.widthPx, heightPx: first.heightPx,
      delivery: linesOf('EnvelopeAddress'),
      returnAddress: linesOf('EnvelopeReturn'),
      endsAt: first.endsAt,
    };
  }

  /**
   * Envelopes → Add to Document (Change Document when there is one): the
   * envelope as the document's first section — see labels.js
   * `envelopeXml` — in place of the one already there. The letter after it
   * keeps its own page, and its page numbers start at 1 again.
   */
  addEnvelope(spec = {}) {
    const size = ENVELOPE_SIZES.find((s) => s.id === spec.size) || ENVELOPE_SIZES[0];
    this._ensureEnvelopeStyles();
    const xml = envelopeXml({ ...spec, size });
    const had = this.envelope();
    const end = had ? this.editParagraphs()[had.endsAt].end : 0;
    this._spliceBody(0, end, xml);
    return this;
  }

  /** Start Mail Merge → Envelopes: the whole document one envelope — see labels.js `envelopeDocumentXml`. */
  setEnvelopeDocument(spec = {}) {
    const size = ENVELOPE_SIZES.find((s) => s.id === spec.size) || ENVELOPE_SIZES[0];
    this._ensureEnvelopeStyles();
    const { body, sectPr } = envelopeDocumentXml({ ...spec, size });
    const { prefix, suffix } = this._body();
    this.xml = prefix + body + sectPr + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Labels → New Document, and Start Mail Merge → Labels: the whole body
   * becomes a sheet of labels (labels.js `labelSheetXml`) on the product's
   * own paper. `mode`: 'full' — every label the same `lines`; 'single' —
   * only the label at `row`, `col` (1-based); 'merge' — the first label
   * empty for the fields, every other one starting with «Next Record».
   */
  setLabelSheet({ product, lines = [], mode = 'full', row = 1, col = 1, font = null } = {}) {
    const p = labelProduct(product);
    const cell = (r, c) => {
      if (mode === 'merge') return r === 0 && c === 0 ? labelParagraph([], font) : nextRecordParagraph();
      if (mode === 'single') return r === row - 1 && c === col - 1 ? labelParagraph(lines, font) : null;
      return labelParagraph(lines, font);
    };
    const { body, sectPr } = labelSheetXml(p, cell);
    const { prefix, suffix } = this._body();
    this.xml = prefix + body + sectPr + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Mailings → Update Labels: what the first label on the sheet holds — its
   * fields, typically an Address Block — copied into every other label,
   * after that label's «Next Record», so each takes the next recipient.
   * The narrow cells between labels are left alone. Answers how many labels
   * it filled.
   */
  updateLabels() {
    const { body } = this._body();
    const start = body.indexOf('<w:tbl>') >= 0 ? body.indexOf('<w:tbl>') : body.search(/<w:tbl\b/);
    if (start < 0) throw new Error('There is no sheet of labels in this document. Start Mail Merge → Labels makes one.');
    const end = body.indexOf('</w:tbl>', start) + '</w:tbl>'.length;
    const table = body.slice(start, end);
    const cells = [...table.matchAll(/<w:tc>(<w:tcPr>[\s\S]*?<\/w:tcPr>)([\s\S]*?)<\/w:tc>/g)];
    const width = (tcPr) => Number(/<w:tcW\b[^>]*\bw:w="(\d+)"/.exec(tcPr)?.[1] || 0);
    const widest = Math.max(...cells.map((c) => width(c[1])));
    const labels = cells.filter((c) => width(c[1]) >= widest * 0.6);
    if (labels.length < 2) return 0;
    // The first label's content, without a «Next Record» of its own, then
    // with one in front of it for every other label.
    const content = labels[0][2].split(NEXT_FIELD_RUNS).join('');
    const withNext = content.replace(/^(\s*<w:p\b[^>]*>(?:<w:pPr>[\s\S]*?<\/w:pPr>)?)/, (m) => m + NEXT_FIELD_RUNS);
    let out = '';
    let at = 0;
    let filled = 0;
    for (const c of labels.slice(1)) {
      out += table.slice(at, c.index) + '<w:tc>' + c[1] + withNext + '</w:tc>';
      at = c.index + c[0].length;
      filled += 1;
    }
    out += table.slice(at);
    this._spliceBody(start, end, out);
    return filled;
  }

  /**
   * Start offsets (in the body) of the paragraphs that open a new page
   * because the paragraph before them ends a section — Word's Next Page,
   * Odd Page and Even Page breaks; a Continuous one starts no page.
   */
  _sectionStarts() {
    if (this._sectionStartsFor === this.xml) return this._sectionStartsSet;
    const set = new Set();
    const list = this.editParagraphs().filter((p) => p.container === null);
    for (let i = 0; i + 1 < list.length; i++) {
      const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>/.exec(list[i].xml);
      const brk = paragraphSectionBreak(pPr ? pPr[0] : null);
      if (brk && brk.type !== 'continuous') set.add(list[i + 1].start);
    }
    this._sectionStartsFor = this.xml;
    this._sectionStartsSet = set;
    return set;
  }

  /** The page colour, `<w:background w:color="RRGGBB"/>` before the body, as '#RRGGBB' or null. */
  pageColour() {
    const head = this.xml.slice(0, Math.max(0, this.xml.indexOf('<w:body')));
    const m = /<w:background\b[^>]*\bw:color="([0-9A-Fa-f]{6})"/.exec(head);
    return m ? '#' + m[1].toUpperCase() : null;
  }

  /**
   * Set or clear the page colour: `<w:background>` as the document's first
   * child, and `<w:displayBackgroundShape/>` in the settings so Word shows
   * it (without that, Word keeps the colour and draws a white page).
   */
  /**
   * Declare Office Math's namespace on `<w:document>`, as Word does on every
   * document, before an equation is written into one that lacks it — an
   * `m:` element with no `xmlns:m` in scope is a file Word refuses.
   */
  ensureMathNamespace() {
    const open = /<w:document\b[^>]*>/.exec(this.xml);
    if (!open || /\bxmlns:m=/.test(open[0])) return false;
    const tag = open[0].replace(/^<w:document\b/, '<w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"');
    this.xml = this.xml.slice(0, open.index) + tag + this.xml.slice(open.index + open[0].length);
    this.dirty = true;
    return true;
  }

  setPageColour(colour) {
    const open = /<w:document\b[^>]*>/.exec(this.xml);
    if (!open) throw new Error('document has no <w:document>');
    const withoutOld = this.xml.replace(/<w:background\b[^>]*(?:\/>|>[\s\S]*?<\/w:background>)/, '');
    if (colour == null) {
      this.xml = withoutOld;
      this.dirty = true;
      return this;
    }
    const hex = String(colour).replace('#', '').toUpperCase();
    if (!/^[0-9A-F]{6}$/.test(hex)) throw new Error('a page colour is six hex digits: ' + colour);
    const at = /<w:document\b[^>]*>/.exec(withoutOld);
    this.xml = withoutOld.slice(0, at.index + at[0].length) + '<w:background w:color="' + hex + '"/>' + withoutOld.slice(at.index + at[0].length);
    this.dirty = true;

    const settingsPart = 'word/settings.xml';
    if (this.pkg.has(settingsPart)) {
      const settings = this.pkg.text(settingsPart);
      if (!/<w:displayBackgroundShape\b/.test(settings)) {
        this.pkg.write_(settingsPart, Buffer.from(settings.replace(/(<w:settings\b[^>]*>)/, '$1<w:displayBackgroundShape/>'), 'utf8'));
      }
    } else {
      this.pkg.addPart(settingsPart, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:displayBackgroundShape/></w:settings>', 'utf8'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
    }
    return this;
  }

  /**
   * Mailings: the mail merge this document is the main document of, read
   * from `w:mailMerge` in settings.xml — the kind of document it is
   * (`formLetters`, `email`, `envelopes`, `mailingLabels`, `catalog`), the
   * data source it is attached to and how Word reaches it, the record last
   * previewed. Null for an ordinary document.
   *
   * `path` is the source file, from the `mailMergeSource` relationship
   * Word writes (`file:///C:\…\list.csv`), else from the query or the
   * connection string; `sheet` is the worksheet an Excel source names in
   * its query (`SELECT * FROM \`Sheet1$\``).
   */
  mailMerge() {
    const part = 'word/settings.xml';
    if (!this.pkg.has(part)) return null;
    const m = /<w:mailMerge\b[^>]*>([\s\S]*?)<\/w:mailMerge>/.exec(this.pkg.text(part));
    if (!m) return null;
    const inner = m[1];
    const val = (name) => {
      const r = new RegExp('<w:' + name + '\\b[^>]*\\bw:val="([^"]*)"').exec(inner);
      return r ? unesc(r[1]) : null;
    };
    const rid = /<w:dataSource\b[^>]*\br:id="([^"]+)"/.exec(inner);
    const rel = rid ? this.pkg.rels(part).find((r) => r.Id === rid[1]) : null;
    const query = val('query');
    const connect = val('connectString');
    const fromTarget = rel?.Target ? sourcePathOf(unesc(rel.Target)) : null;
    const fromQuery = query ? (/\bFROM\s+(?!`)(.+?)\s*$/i.exec(query)?.[1] ?? null) : null;
    const fromConnect = connect ? (/Data Source=([^;]+)/i.exec(connect)?.[1] ?? null) : null;
    const sheet = query ? (/`([^`]+?)\$?`/.exec(query)?.[1] ?? null) : null;
    return {
      type: val('mainDocumentType') || 'formLetters',
      dataType: val('dataType'),
      connectString: connect,
      query,
      path: fromTarget || fromConnect || fromQuery || null,
      sheet: sheet && !/^Rutba Contacts$/i.test(sheet) ? sheet : null,
      contacts: Boolean(query && /`Rutba Contacts`/i.test(query)),
      destination: val('destination'),
      addressField: val('addressFieldName'),
      subject: val('mailSubject'),
      viewMergedData: /<w:viewMergedData\b(?![^>]*w:val="(?:0|false)")/.test(inner),
      activeRecord: Number(val('activeRecord')) || null,
    };
  }

  /**
   * Edit Recipient List's ticks and sort, as this suite keeps them: Word
   * keeps its own in a part keyed by its data source's record ids, which a
   * list read here has not got, so they live in a part of the suite's own
   * (customXml/rutbaMergeRecipients.xml, related from the document), which
   * Word passes over. `{ excluded: [{ index, key }], sort }` — each left-out
   * record by its place and a hash of its values, so a list that has moved
   * its rows about still finds them — or null when there is none.
   */
  mergeRecipients() {
    const part = 'customXml/rutbaMergeRecipients.xml';
    if (!this.pkg.has(part)) return null;
    try {
      const m = /<!\[CDATA\[([\s\S]*)\]\]>/.exec(this.pkg.text(part));
      const got = JSON.parse(m ? m[1] : 'null');
      return got && Array.isArray(got.excluded) ? got : null;
    } catch {
      return null;
    }
  }

  /** Keep (or, with nothing left out and no sort, drop) the recipient list's ticks and sort. */
  setMergeRecipientsPart(spec) {
    const part = 'customXml/rutbaMergeRecipients.xml';
    const keep = spec && ((spec.excluded || []).length || spec.sort);
    if (!keep) {
      if (this.pkg.has(part)) this.pkg.write_(part, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><recipients xmlns="urn:rutba:merge-recipients"><![CDATA[null]]></recipients>', 'utf8'));
      return this;
    }
    const json = JSON.stringify({ excluded: spec.excluded || [], sort: spec.sort || null }).replace(/\]\]>/g, ']]]]><![CDATA[>');
    const xml = Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><recipients xmlns="urn:rutba:merge-recipients"><![CDATA[' + json + ']]></recipients>', 'utf8');
    if (this.pkg.has(part)) this.pkg.write_(part, xml);
    else {
      this.pkg.addPart(part, xml, 'application/xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml', '../' + part);
    }
    return this;
  }

  /**
   * Write `w:mailMerge` as Word writes it — or, with null (Start Mail Merge
   * → Normal Word Document), take it away with its data source link.
   *
   * `spec`: `{ type, source: { kind: 'csv'|'tsv'|'xlsx'|'contacts', path,
   * sheet }, destination, addressField, subject, viewMergedData,
   * activeRecord }`. A text file is `textFile` queried by its path; a
   * workbook is reached the way Word reaches one, through the ACE OLE DB
   * provider, with the sheet in the query; the address book has no file,
   * and is named in the query for this suite to find again. The source file
   * is also a `mailMergeSource` relationship from settings.xml, external,
   * which is what Word follows to reattach the list when the letter opens.
   * Only the `w:mailMerge` element and that one relationship are touched:
   * every other setting rides through as it was.
   */
  setMailMerge(spec) {
    const part = 'word/settings.xml';
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource';
    const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    if (!this.pkg.has(part)) {
      if (!spec) return this;
      this.pkg.addPart(part, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="' + WORD_NS + '" xmlns:r="' + R_NS + '"></w:settings>', 'utf8'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
    }
    let settings = this.pkg.text(part);
    // The old element and its source link go first, whatever replaces them.
    const old = /<w:mailMerge\b[^>]*>[\s\S]*?<\/w:mailMerge>|<w:mailMerge\b[^>]*\/>/.exec(settings);
    if (old) {
      const rid = /<w:dataSource\b[^>]*\br:id="([^"]+)"/.exec(old[0]);
      settings = settings.slice(0, old.index) + settings.slice(old.index + old[0].length);
      if (rid) this._removeRel(part, rid[1]);
    }
    if (spec) {
      const v = (name, value) => (value == null || value === '' ? '' : '<w:' + name + ' w:val="' + esc(String(value)) + '"/>');
      const src = spec.source || null;
      let dataType = '';
      let connect = '';
      let query = '';
      let dataSource = '';
      if (src?.kind === 'contacts') {
        dataType = 'native';
        query = 'SELECT * FROM `Rutba Contacts` ';
      } else if (src?.path) {
        const winPath = String(src.path);
        if (src.kind === 'xlsx') {
          dataType = 'native';
          connect = 'Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=' + winPath + ';Mode=Read;Extended Properties="HDR=YES;IMEX=1;";';
          query = 'SELECT * FROM `' + (src.sheet || 'Sheet1') + '$` ';
        } else if (src.kind === 'rbase') {
          // A Data Files database's table or query, named as Word names an Access file's: no $.
          dataType = 'native';
          connect = 'Data Source=' + winPath + ';Mode=Read;';
          query = 'SELECT * FROM `' + (src.sheet || '') + '` ';
        } else {
          dataType = 'textFile';
          query = 'SELECT * FROM ' + winPath;
        }
        const target = 'file:///' + winPath.replace(/^\/+/, '');
        const rId = this.pkg.addRelationshipTo(part, REL, target, { external: true });
        dataSource = '<w:dataSource r:id="' + rId + '"/>';
      }
      const element = '<w:mailMerge>' +
        v('mainDocumentType', spec.type || 'formLetters') +
        (src ? '<w:linkToQuery/>' : '') +
        v('dataType', dataType) +
        (src ? '<w:connectString w:val="' + esc(connect) + '"/>' : '') +
        v('query', query) +
        dataSource +
        v('destination', spec.destination) +
        v('addressFieldName', spec.addressField) +
        v('mailSubject', spec.subject) +
        (spec.viewMergedData ? '<w:viewMergedData/>' : '') +
        v('activeRecord', spec.activeRecord) +
        '</w:mailMerge>';
      // Where the schema puts it: after the document-wide switches Word
      // writes first, before revision tracking and the default tab stop.
      const later = /<w:(?:revisionView|trackRevisions|doNotTrackMoves|doNotTrackFormatting|documentProtection|autoFormatOverride|styleLockTheme|styleLockQFSet|defaultTabStop|autoHyphenation|consecutiveHyphenLimit|hyphenationZone|doNotHyphenateCaps|showEnvelope|summaryLength|clickAndTypeStyle|defaultTableStyle|evenAndOddHeaders|bookFoldRevPrinting|bookFoldPrinting|bookFoldPrintingSheets|drawingGrid\w*|displayHorizontalDrawingGridEvery|displayVerticalDrawingGridEvery|doNotUseMarginsForDrawingGridOrigin|doNotShadeFormData|noPunctuationKerning|characterSpacingControl|printTwoOnOne|strictFirstAndLastChars|noLineBreaksAfter|noLineBreaksBefore|savePreviewPicture|doNotValidateAgainstSchema|saveInvalidXml|ignoreMixedContent|alwaysShowPlaceholderText|doNotDemarcateInvalidXml|saveXmlDataOnly|useXSLTWhenSaving|saveThroughXslt|showXMLTags|alwaysMergeEmptyNamespace|updateFields|hdrShapeDefaults|footnotePr|endnotePr|compat|docVars|rsids|mathPr|attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|schemaLibrary|shapeDefaults|doNotEmbedSmartTags|decimalSymbol|listSeparator)\b|<w1[45]:|<\/w:settings>/.exec(settings);
      settings = settings.slice(0, later.index) + element + settings.slice(later.index);
      // The r: prefix must be in scope for the data source reference.
      if (dataSource && !/<w:settings\b[^>]*\bxmlns:r=/.test(settings)) {
        settings = settings.replace(/<w:settings\b/, () => '<w:settings xmlns:r="' + R_NS + '"');
      }
    }
    this.pkg.write_(part, settings);
    this.dirty = true;
    return this;
  }

  /** Take one relationship off a part's .rels, by its id. */
  _removeRel(fromPart, id) {
    const relsPath = OoxmlPackage.relsPathFor(fromPart);
    if (!this.pkg.has(relsPath)) return;
    const xml = this.pkg.text(relsPath);
    const next = xml.replace(new RegExp('<Relationship\\b[^>]*\\bId="' + id + '"[^>]*/>'), '');
    if (next !== xml) this.pkg.write_(relsPath, next);
  }

  /** A fresh `w:id` for the next tracked change — one past the highest any tracked change already carries. */
  nextTrackChangeId() {
    let maxId = -1;
    // Every kind of revision shares one id space in Word, and so do the parts
    // that hold them (notes, headers, footers), so all of them are counted.
    const kinds = /<w:(?:ins|del|rPrChange|pPrChange|sectPrChange|tblPrChange|tblPrExChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge|moveFrom|moveTo)\b[^>]*\bw:id="(\d+)"/g;
    const texts = [this.xml];
    for (const name of this.pkg.partNames()) {
      if (/^word\/(?:header|footer|footnotes|endnotes)\d*\.xml$/.test(name)) texts.push(this.pkg.text(name));
    }
    for (const text of texts) for (const m of text.matchAll(kinds)) maxId = Math.max(maxId, Number(m[1]));
    return maxId + 1;
  }

  /** Review → Track Changes: is this document recording, right now — `<w:trackRevisions/>` in settings.xml. */
  trackRevisions() {
    const part = 'word/settings.xml';
    if (!this.pkg.has(part)) return false;
    return /<w:trackRevisions\b/.test(this.pkg.text(part));
  }

  /**
   * Turn recording on or off. Same append-or-create shape as `setPageColour`'s
   * `w:displayBackgroundShape`: an existing settings part is only ever added
   * to or trimmed, never rewritten whole, so a template's other settings
   * (compatibility flags, the default tab stop) ride through untouched.
   */
  setTrackRevisions(on) {
    const part = 'word/settings.xml';
    if (!this.pkg.has(part)) {
      if (!on) return this;
      this.pkg.addPart(part, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:trackRevisions/></w:settings>', 'utf8'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
      this.dirty = true;
      return this;
    }
    const settings = this.pkg.text(part);
    const has = /<w:trackRevisions\b[^>]*\/>/.test(settings);
    if (on && !has) {
      this.pkg.write_(part, settings.replace(/(<w:settings\b[^>]*>)/, '$1<w:trackRevisions/>'));
      this.dirty = true;
    } else if (!on && has) {
      this.pkg.write_(part, settings.replace(/<w:trackRevisions\b[^>]*\/>/, ''));
      this.dirty = true;
    }
    return this;
  }


  /**
   * Layout → Hyphenation, as the document's settings hold it: automatic or
   * not (`w:autoHyphenation`), the hyphenation zone in twips
   * (`w:hyphenationZone`, Word's 0.25" when it names none), how many lines
   * in a row may end in a hyphen (`w:consecutiveHyphenLimit`, 0 for no
   * limit), and whether words in capitals may be broken
   * (`w:doNotHyphenateCaps` says they may not).
   */
  hyphenation() {
    const part = 'word/settings.xml';
    const xml = this.pkg.has(part) ? this.pkg.text(part) : '';
    const on = (name) => {
      const m = new RegExp('<w:' + name + '\\b([^>]*)\\/?>').exec(xml);
      return m ? !/\bw:val="(?:0|false|off)"/.test(m[1]) : false;
    };
    const num = (name) => {
      const m = new RegExp('<w:' + name + '\\b[^>]*\\bw:val="(\\d+)"').exec(xml);
      return m ? Number(m[1]) : null;
    };
    return {
      auto: on('autoHyphenation'),
      zoneTwips: num('hyphenationZone') ?? 360,
      limit: num('consecutiveHyphenLimit') ?? 0,
      caps: !on('doNotHyphenateCaps'),
    };
  }

  /** Name a side part an edit is about to change, so the edit's undo puts it back. */
  willEditPart(name) {
    this._undoParts.add(name);
    return this;
  }

  /**
   * Write the hyphenation settings — each only if given — into settings.xml
   * where the schema puts them: after the default tab stop, before the
   * envelope and the settings that follow. A value at Word's default is
   * written as Word writes it: not at all (no zone of 360, no limit of 0).
   */
  setHyphenation({ auto, zoneTwips, limit, caps } = {}) {
    const part = 'word/settings.xml';
    const current = this.hyphenation();
    const next = {
      auto: auto === undefined ? current.auto : Boolean(auto),
      zoneTwips: zoneTwips === undefined ? current.zoneTwips : Math.max(0, Math.round(Number(zoneTwips) || 0)),
      limit: limit === undefined ? current.limit : Math.max(0, Math.round(Number(limit) || 0)),
      caps: caps === undefined ? current.caps : Boolean(caps),
    };
    const elements = [
      next.auto ? '<w:autoHyphenation/>' : '',
      next.limit ? '<w:consecutiveHyphenLimit w:val="' + next.limit + '"/>' : '',
      next.zoneTwips !== 360 ? '<w:hyphenationZone w:val="' + next.zoneTwips + '"/>' : '',
      next.caps ? '' : '<w:doNotHyphenateCaps/>',
    ].join('');
    if (!this.pkg.has(part)) {
      if (!elements) return this;
      this.pkg.addPart(part, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="' + WORD_NS + '">' + elements + '</w:settings>', 'utf8'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
      this.dirty = true;
      return this;
    }
    let xml = this.pkg.text(part).replace(/<w:(?:autoHyphenation|consecutiveHyphenLimit|hyphenationZone|doNotHyphenateCaps)\b[^>]*\/>/g, '');
    // Where the four go: after the last setting the schema puts before them,
    // else before the first it puts after them, else at the end.
    const BEFORE = ['defaultTabStop', 'autoFormatOverride', 'styleLockQFSet', 'styleLockTheme', 'documentProtection', 'doNotTrackFormatting', 'doNotTrackMoves', 'trackRevisions', 'revisionView', 'mailMerge', 'documentType', 'stylePaneSortMethod', 'stylePaneFormatFilter', 'linkStyles', 'attachedTemplate', 'formsDesign', 'proofState', 'activeWritingStyle', 'hideGrammaticalErrors', 'hideSpellingErrors', 'gutterAtTop', 'bordersDoNotSurroundFooter', 'bordersDoNotSurroundHeader', 'alignBordersAndEdges', 'mirrorMargins', 'saveFormsData', 'saveSubsetFonts', 'embedSystemFonts', 'embedTrueTypeFonts', 'printFormsData', 'printFractionalCharacterWidth', 'printPostScriptOverText', 'displayBackgroundShape', 'doNotDisplayPageBoundaries', 'removeDateAndTime', 'removePersonalInformation', 'zoom', 'view', 'writeProtection'];
    let at = -1;
    for (const name of BEFORE) {
      const re = new RegExp('<w:' + name + '\\b[^>]*\\/>|<w:' + name + '\\b[^>]*>[\\s\\S]*?<\\/w:' + name + '>', 'g');
      let m;
      let end = -1;
      while ((m = re.exec(xml))) end = m.index + m[0].length;
      if (end >= 0) { at = end; break; }
    }
    if (at < 0) {
      const after = /<w:(?:showEnvelope|summaryLength|clickAndTypeStyle|defaultTableStyle|evenAndOddHeaders|bookFold|drawingGrid|displayHorizontalDrawingGridEvery|displayVerticalDrawingGridEvery|doNotUseMarginsForDrawingGridOrigin|doNotShadeFormData|noPunctuationKerning|characterSpacingControl|printTwoOnOne|strictFirstAndLastChars|noLineBreaks|savePreviewPicture|doNotValidateAgainstSchema|saveInvalidXml|ignoreMixedContent|alwaysShowPlaceholderText|doNotDemarcateInvalidXml|saveXmlDataOnly|useXSLTWhenSaving|saveThroughXslt|showXMLTags|alwaysMergeEmptyNamespace|updateFields|hdrShapeDefaults|footnotePr|endnotePr|compat|docVars|rsids|m:mathPr|attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|sl:schemaLibrary|shapeDefaults|doNotEmbedSmartTags|decimalSymbol|listSeparator)\b/.exec(xml);
      at = after ? after.index : xml.lastIndexOf('</w:settings>');
    }
    xml = xml.slice(0, at) + elements + xml.slice(at);
    this.pkg.write_(part, xml);
    this.dirty = true;
    return this;
  }

  /* ── Review → Restrict Editing ───────────────────────────────────────── */

  /**
   * `<w:documentProtection>` in settings.xml, read: what kind of editing it
   * allows (`readOnly`, `comments`, `trackedChanges`, `forms`, or `none`),
   * whether it is enforced, whether formatting is limited to styles, and
   * whether a password takes it off. Null when the file has none.
   */
  documentProtection() {
    const part = 'word/settings.xml';
    if (!this.pkg.has(part)) return null;
    const m = /<w:documentProtection\b([^>]*?)\/?>/.exec(this.pkg.text(part));
    if (!m) return null;
    const a = {};
    for (const [, k, v] of m[1].matchAll(/(?:w:)?(\w+)="([^"]*)"/g)) a[k] = v;
    const on = (v) => v === '1' || v === 'true' || v === 'on';
    return { edit: a.edit || 'none', enforced: on(a.enforcement), formatting: on(a.formatting), hasPassword: wordHasPassword(a), attrs: a };
  }

  /**
   * Write `<w:documentProtection>`, or take it out (`null`). Word's own
   * shape: `w:edit`, `w:formatting="1"` when formatting is limited,
   * `w:enforcement`, and — for a password — Word's SHA-512 hash, salt and
   * spin count. Stop Protection writes it back unenforced with no password,
   * which is what Word leaves, so the pane remembers the settings. The
   * element goes where the schema puts it, after the tracked-changes
   * settings and before the default tab stop and the rest.
   */
  setDocumentProtection(spec) {
    const part = 'word/settings.xml';
    if (!this.pkg.has(part)) {
      if (!spec) return this;
      this.pkg.addPart(part, Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="' + WORD_NS + '"></w:settings>', 'utf8'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      this.pkg.addRelationshipTo(this.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
    }
    let settings = this.pkg.text(part).replace(/<w:documentProtection\b[^>]*?(?:\/>|>[\s\S]*?<\/w:documentProtection>)/, '');
    if (spec) {
      const a = { 'w:edit': spec.edit || 'readOnly' };
      if (spec.formatting) a['w:formatting'] = '1';
      a['w:enforcement'] = spec.enforced ? '1' : '0';
      if (spec.enforced && spec.password) Object.assign(a, wordProtectionAttrs(spec.password));
      const element = '<w:documentProtection' + Object.entries(a).map(([k, v]) => ` ${k}="${esc(String(v))}"`).join('') + '/>';
      const later = /<w:(?:autoFormatOverride|styleLockTheme|styleLockQFSet|defaultTabStop|autoHyphenation|consecutiveHyphenLimit|hyphenationZone|doNotHyphenateCaps|showEnvelope|summaryLength|clickAndTypeStyle|defaultTableStyle|evenAndOddHeaders|bookFoldRevPrinting|bookFoldPrinting|bookFoldPrintingSheets|drawingGrid\w*|displayHorizontalDrawingGridEvery|displayVerticalDrawingGridEvery|doNotUseMarginsForDrawingGridOrigin|doNotShadeFormData|noPunctuationKerning|characterSpacingControl|printTwoOnOne|strictFirstAndLastChars|noLineBreaksAfter|noLineBreaksBefore|savePreviewPicture|doNotValidateAgainstSchema|saveInvalidXml|ignoreMixedContent|alwaysShowPlaceholderText|doNotDemarcateInvalidXml|saveXmlDataOnly|useXSLTWhenSaving|saveThroughXslt|showXMLTags|alwaysMergeEmptyNamespace|updateFields|hdrShapeDefaults|footnotePr|endnotePr|compat|docVars|rsids|mathPr|attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|schemaLibrary|shapeDefaults|doNotEmbedSmartTags|decimalSymbol|listSeparator)\b|<w1[45]:|<\/w:settings>/.exec(settings);
      settings = later ? settings.slice(0, later.index) + element + settings.slice(later.index) : settings;
    }
    this.pkg.write_(part, settings);
    this.dirty = true;
    return this;
  }

  /**
   * Does `password` take the protection off? True when it has none.
   */
  checkProtectionPassword(password) {
    const p = this.documentProtection();
    return !p || checkWordPassword(password, p.attrs);
  }

  /**
   * The parts of the document anyone may edit while it is protected: each
   * `w:permStart`/`w:permEnd` pair, as the EDIT-space paragraphs (see
   * `editParagraphs`) it touches, `from`..`to`. `group` is the editor group
   * (`everyone`), `user` a named editor; Word's Exceptions list. A region
   * that starts or ends partway into a paragraph counts the whole paragraph.
   */
  permissions() {
    const { body } = this._body();
    const paras = this.editParagraphs();
    const startAt = (offset) => {
      const i = paras.findIndex((p) => p.end > offset);
      return i < 0 ? paras.length - 1 : i;
    };
    const endAt = (offset) => {
      let at = -1;
      for (let i = 0; i < paras.length && paras[i].start < offset; i++) at = i;
      return at;
    };
    const starts = new Map();
    for (const m of body.matchAll(/<w:permStart\b([^>]*?)\/?>/g)) {
      const a = attrs(m[1]);
      starts.set(a['w:id'], { id: a['w:id'], group: a['w:edGrp'] || null, user: a['w:ed'] || null, offset: m.index });
    }
    const out = [];
    for (const m of body.matchAll(/<w:permEnd\b([^>]*?)\/?>/g)) {
      const id = attrs(m[1])['w:id'];
      const s = starts.get(id);
      if (!s) continue;
      const from = startAt(s.offset);
      const to = endAt(m.index + m[0].length);
      if (to >= from) out.push({ id: s.id, group: s.group, user: s.user, from, to });
    }
    return out;
  }

  /**
   * Mark paragraphs `from`..`to` (EDIT-space) as a region `group` may edit
   * while the document is protected: `w:permStart` after the first one's
   * properties, `w:permEnd` at the last one's end. Word's Exceptions →
   * Everyone. Answers the new id.
   */
  addPermission(from, to = from, { group = 'everyone' } = {}) {
    let maxId = 0;
    for (const m of this.xml.matchAll(/<w:perm(?:Start|End)\b[^>]*\bw:id="(\d+)"/g)) maxId = Math.max(maxId, Number(m[1]));
    const id = maxId + 1;
    const openUp = (p) => (/^<w:p\b[^>]*\/>$/.test(p.xml) ? p.open + '</w:p>' : p.xml);
    const last = this.editParagraph(Math.max(from, to));
    const first = this.editParagraph(Math.min(from, to));
    if (!first || !last) throw new Error('no paragraph there');
    const lastXml = openUp(last);
    this._spliceBody(last.start, last.end, lastXml.slice(0, lastXml.length - '</w:p>'.length) + '<w:permEnd w:id="' + id + '"/></w:p>');
    const head = this.editParagraph(Math.min(from, to));
    const headXml = openUp(head);
    const headLen = head.open.length + (head.pPr ? head.pPr.length : 0);
    this._spliceBody(head.start, head.end, headXml.slice(0, headLen) + '<w:permStart w:id="' + id + '" w:edGrp="' + esc(group) + '"/>' + headXml.slice(headLen));
    this.dirty = true;
    return id;
  }

  /**
   * Take out every region that touches paragraphs `from`..`to` (all of
   * them with no range): unticking Everyone for the selection. Answers
   * how many went.
   */
  removePermissions(from = null, to = from) {
    const lo = from == null ? -Infinity : Math.min(from, to);
    const hi = from == null ? Infinity : Math.max(from, to);
    const gone = this.permissions().filter((r) => r.to >= lo && r.from <= hi).map((r) => r.id);
    if (!gone.length) return 0;
    const ids = new Set(gone);
    const { prefix, body, suffix } = this._body();
    const next = body.replace(/<w:perm(?:Start|End)\b([^>]*?)\/>/g, (whole, a) => (ids.has(attrs(a)['w:id']) ? '' : whole));
    this.xml = prefix + next + suffix;
    this.dirty = true;
    return gone.length;
  }

  /**
   * Pictures embedded in one paragraph, as data URIs — with, for a picture
   * in a `wp:anchor`, where it floats and how the text treats it (see
   * `anchorLayout`), which is what lets the page wrap words round it.
   *
   * `w:drawing` wraps either `wp:inline` (flows with the text) or `wp:anchor`
   * (floats at a position). Both are rendered as a BLOCK under the paragraph's
   * text — an honest simplification, stated rather than hidden: true float
   * layout means wrapping text around a box, and nearly every image in a real
   * business letter is a logo or a signature scan sitting in a paragraph of its
   * own, where the difference is invisible. The XML is preserved verbatim
   * either way, so a file we cannot lay out perfectly still round-trips.
   */
  _paragraphImages(paragraphXml) {
    if (!paragraphXml.includes('<w:drawing') && !paragraphXml.includes('<v:imagedata')) return [];
    const out = [];
    const rels = new Map(this.pkg.rels(this.mainPart).map((r) => [r.Id, r.Target]));
    const vml = this._paragraphVmlPictures(paragraphXml, rels);
    for (const m of String(paragraphXml).matchAll(/<w:drawing\b[^>]*>([\s\S]*?)<\/w:drawing>/g)) {
      const inner = m[1];
      const extent = /<wp:extent\b([^>]*)\/>/.exec(inner);
      const ext = extent ? attrs(extent[1]) : {};
      const blip = /<a:blip\b([^>]*)\/?>/.exec(inner);
      // No blip means this drawing is not a PICTURE — a chart or a shape,
      // which `_paragraphRichDrawings` owns. Reporting it here as an image
      // with a null href made every consumer carry a ghost to filter out.
      if (!blip) continue;
      // A group's pictures are the group's — `_paragraphGroups` draws them.
      if (/<a:graphicData\b[^>]*wordprocessingGroup/.test(inner)) continue;
      const relId = attrs(blip[1])['r:embed'] ?? attrs(blip[1]).embed ?? null;
      const namePr = /<wp:docPr\b([^>]*)\/?>/.exec(inner);
      const target = relId ? rels.get(relId) : null;
      const part = target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null;
      const bytes = part && this.pkg.has(part) ? this.pkg.read(part) : null;
      const pr = namePr ? attrs(namePr[1]) : {};
      out.push({
        name: namePr ? pr.name ?? null : null,
        // Its alt text and title, as the file keeps them.
        ...(pr.descr != null ? { descr: unesc(pr.descr) } : {}),
        ...(pr.title != null ? { title: unesc(pr.title) } : {}),
        part,
        // EMU -> px; a missing extent falls back to something visible.
        widthPx: ext.cx ? Number(ext.cx) / 9525 : 96,
        heightPx: ext.cy ? Number(ext.cy) / 9525 : 96,
        href: bytes ? toDataUri(bytes, part) : null,
        ...anchorLayout(inner),
        ...arrangeOf(m[0]),
        // Insert → 3D Models: the model kept beside the picture, and the view it is drawn at.
        ...(/<r3d:model\b/.test(inner) ? { model3d: { view: model3dView(inner) } } : {}),
      });
    }
    // VML pictures come after the DrawingML ones, whose places the picture
    // handles count by; they are drawn but not picked.
    return out.concat(vml);
  }

  /**
   * A paragraph's VML pictures — `w:pict` with `v:imagedata`, as older Words
   * wrote every picture and Word still writes a signature line — sized from
   * the shape's style. A text box or a watermark is not a picture, and the
   * fallback of an AlternateContent is the DrawingML picture's twin.
   */
  _paragraphVmlPictures(paragraphXml, rels) {
    const xml = String(paragraphXml);
    if (!xml.includes('<v:imagedata')) return [];
    const fallbacks = [...xml.matchAll(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g)].map((f) => [f.index, f.index + f[0].length]);
    const out = [];
    // A VML picture, or an embedded object drawn as one (Insert → Object).
    for (const m of xml.matchAll(/<w:(pict|object)\b[^>]*>[\s\S]*?<\/w:\1>/g)) {
      const pict = m[0];
      if (fallbacks.some(([a, b]) => m.index >= a && m.index < b)) continue;
      if (pict.includes('<w:txbxContent') || WATERMARK_P.test(pict)) continue;
      const data = /<v:imagedata\b([^>]*)\/?>/.exec(pict);
      if (!data) continue;
      const relId = attrs(data[1])['r:id'] ?? null;
      const target = relId ? rels.get(relId) : null;
      const part = target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null;
      const bytes = part && this.pkg.has(part) ? this.pkg.read(part) : null;
      const style = /<v:shape\b[^>]*\bstyle="([^"]*)"/.exec(pict)?.[1] ?? '';
      const dim = (name) => { const d = new RegExp('(?:^|;)\\s*' + name + ':\\s*([\\d.]+)(pt|px|in|cm)?').exec(style); return d ? Number(d[1]) * ({ pt: 96 / 72, px: 1, in: 96, cm: 96 / 2.54 })[d[2] || 'pt'] : null; };
      const sig = /<o:signatureline\b([^>]*)\/?>/.exec(pict);
      const sa = sig ? attrs(sig[1]) : null;
      out.push({
        name: attrs(/<v:shape\b([^>]*)>/.exec(pict)?.[1] ?? '').alt ?? null,
        part,
        widthPx: dim('width') ?? 96,
        heightPx: dim('height') ?? 96,
        href: bytes ? toDataUri(bytes, part) : null,
        vml: true,
        // Insert → Signature Line: who is asked to sign it.
        ...(sa ? { kind: 'signatureLine', signatureLine: { signer: unesc(sa['o:suggestedsigner'] ?? ''), title: unesc(sa['o:suggestedsigner2'] ?? ''), email: unesc(sa['o:suggestedsigneremail'] ?? '') } } : {}),
        // Insert → Object: what program the document is for, and where it is kept.
        ...(() => {
          const ole = /<o:OLEObject\b([^>]*)>/.exec(pict);
          if (!ole) return {};
          const oa = attrs(ole[1]);
          const t = oa['r:id'] ? rels.get(oa['r:id']) : null;
          return { kind: 'object', object: { progId: oa.ProgID ?? null, part: t ? OoxmlPackage.resolveTarget(this.mainPart, t) : null } };
        })(),
      });
    }
    return out;
  }

  /**
   * A picture's size: the drawing's extent and the picture's own transform,
   * both in EMU, both from the pixels the page measured. Everything else
   * about the drawing — where it sits, how the words treat it — is untouched.
   */
  setImageSize(index, imageIndex, { widthPx, heightPx }) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const w = Math.round(Number(widthPx));
    const h = Math.round(Number(heightPx));
    if (!(w > 0) || !(h > 0)) throw new Error('a picture needs a positive width and height');
    const drawings = [...p.xml.matchAll(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g)].filter((m) => /<a:blip\b/.test(m[0]));
    const d = drawings[imageIndex];
    if (!d) throw new Error('no picture ' + imageIndex + ' in paragraph ' + index);
    const cx = w * PX_TO_EMU;
    const cy = h * PX_TO_EMU;
    let drawing = d[0].replace(/<wp:extent\b[^>]*\/>/, () => '<wp:extent cx="' + cx + '" cy="' + cy + '"/>');
    // The picture's own transform: the first a:ext inside pic:spPr.
    drawing = drawing.replace(/(<pic:spPr\b[\s\S]*?<a:ext\b)[^>]*(\/>)/, (m, p1, p2) => (p1 ?? '') + ' cx="' + cx + '" cy="' + cy + '"' + (p2 ?? ''));
    const xml = p.xml.slice(0, d.index) + drawing + p.xml.slice(d.index + d[0].length);
    this._spliceBody(p.start, p.end, xml);
    return this;
  }

  /** A picture in a paragraph: its drawing, the relationship it names and the part that names. */
  _pictureAt(index, imageIndex) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const drawings = [...p.xml.matchAll(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g)].filter((m) => /<a:blip\b/.test(m[0]));
    const d = drawings[imageIndex];
    if (!d) throw new Error('no picture ' + imageIndex + ' in paragraph ' + index);
    const relId = attrs(/<a:blip\b([^>]*)\/?>/.exec(d[0])[1])['r:embed'] ?? null;
    const target = relId ? this.pkg.rels(this.mainPart).find((r) => r.Id === relId)?.Target : null;
    return { p, d, relId, part: target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null };
  }

  /** Edit in Image: a picture's bytes and type, to edit in a window of its own. */
  pictureSource(index, imageIndex) {
    const at = this._pictureAt(index, imageIndex);
    if (!at.part || !this.pkg.has(at.part)) throw new Error('That picture\'s file is missing');
    return { data: this.pkg.read(at.part), contentType: pictureType(at.part), name: at.part.split('/').pop() };
  }

  /** Before a picture is replaced: its part joins what an undo step keeps. */
  preparePicture(index, imageIndex) {
    const at = this._pictureAt(index, imageIndex);
    if (at.part) this._undoParts.add(at.part);
    return this;
  }

  /**
   * Edit in Image, saved: the picture's bytes replaced by the edited
   * picture's, the drawing's place, size and wrapping untouched: in the
   * picture's own part when nothing else points at it and it is the same
   * kind, in a new part when something does.
   */
  replacePicture(index, imageIndex, { data, contentType = 'image/png', alt = null }) {
    const at = this._pictureAt(index, imageIndex);
    const bytes = Buffer.isBuffer(data) ? data : data instanceof Uint8Array ? Buffer.from(data) : Buffer.from(String(data ?? ''), 'base64');
    if (!bytes.length) throw new Error('the picture has no bytes');
    const ext = /jpe?g/i.test(contentType) ? 'jpeg' : 'png';
    let uses = 0;
    for (const r of this.pkg.partNames().filter((n) => /(^|\/)_rels\/[^/]*\.rels$/.test(n))) {
      const from = r.replace(/(^|\/)_rels\/([^/]*)\.rels$/, '$1$2');
      for (const x of this.pkg.rels(from)) if (x.TargetMode !== 'External' && x.Target && OoxmlPackage.resolveTarget(from, x.Target) === at.part) uses += 1;
    }
    let drawing = at.d[0];
    const same = ext === 'png' ? /\.png$/i.test(at.part || '') : /\.jpe?g$/i.test(at.part || '');
    if (at.part && uses === 1 && same) {
      this._undoParts.add(at.part);
      this.pkg.write_(at.part, bytes);
    } else {
      const suffix = ext === 'jpeg' ? 'jpg' : 'png';
      let n = 1;
      while (this.pkg.has('word/media/rutba' + n + '.' + suffix)) n += 1;
      this.pkg.addPart('word/media/rutba' + n + '.' + suffix, bytes, contentType);
      const rId = this._addRel(IMAGE_REL_TYPE, 'media/rutba' + n + '.' + suffix);
      drawing = drawing.replace(/(<a:blip\b[^>]*\br:embed=")[^"]*(")/, (m, a, b) => a + rId + b);
    }
    // Its alt text and title written again with it, when the picture says what it shows (a QR Code's text).
    if (alt) drawing = withAltText(drawing, alt);
    const p = this.editParagraph(index);
    const xml = p.xml.slice(0, at.d.index) + drawing + p.xml.slice(at.d.index + at.d[0].length);
    this._spliceBody(p.start, p.end, xml);
    return this;
  }

  /** A picture that is a 3D model: its drawing, the model's part, the picture's part and the view. */
  _model3dAt(index, imageIndex) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const drawings = [...p.xml.matchAll(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g)].filter((m) => /<a:blip\b/.test(m[0]));
    const d = drawings[imageIndex];
    const tag = d ? /<r3d:model\b[^>]*\/>/.exec(d[0])?.[0] : null;
    if (!tag) throw new Error('That is not a 3D model');
    const rels = new Map(this.pkg.rels(this.mainPart).map((r) => [r.Id, r.Target]));
    const partOf = (id) => { const t = id ? rels.get(id) : null; return t ? OoxmlPackage.resolveTarget(this.mainPart, t) : null; };
    return { p, d, tag, model: partOf(attrs(tag.slice(10))['r:embed']), picture: partOf(attrs(/<a:blip\b([^>]*)\/?>/.exec(d[0])[1])['r:embed']), view: model3dView(d[0]) };
  }

  /** A 3D model's .glb, for drawing it again. */
  model3dSource(index, imageIndex) {
    const at = this._model3dAt(index, imageIndex);
    if (!at.model || !this.pkg.has(at.model)) throw new Error('That 3D model\'s file is missing');
    return { data: this.pkg.read(at.model), view: at.view };
  }

  /**
   * Before a 3D model is drawn again: its picture's part joins what an undo
   * step keeps, so Undo brings the old picture back with the old view.
   */
  prepareModel3d(index, imageIndex) {
    const at = this._model3dAt(index, imageIndex);
    if (at.picture) this._undoParts.add(at.picture);
    return this;
  }

  /**
   * 3D Model Views, a turn, Reset: the model's picture replaced by the one
   * drawn at `view` — in its own part when nothing else points at it, in a
   * new one when something does — and the view kept.
   */
  setModel3dView(index, imageIndex, { png, view = {} }) {
    const at = this._model3dAt(index, imageIndex);
    const bytes = Buffer.isBuffer(png) ? png : png instanceof Uint8Array ? Buffer.from(png) : Buffer.from(String(png ?? ''), 'base64');
    if (!bytes.length) throw new Error('the 3D model\'s picture has no bytes');
    let uses = 0;
    for (const r of this.pkg.partNames().filter((n) => /(^|\/)_rels\/[^/]*\.rels$/.test(n))) {
      const from = r.replace(/(^|\/)_rels\/([^/]*)\.rels$/, '$1$2');
      for (const x of this.pkg.rels(from)) if (x.TargetMode !== 'External' && x.Target && OoxmlPackage.resolveTarget(from, x.Target) === at.picture) uses += 1;
    }
    let drawing = at.d[0];
    if (at.picture && uses === 1 && /\.png$/i.test(at.picture)) {
      this._undoParts.add(at.picture);
      this.pkg.write_(at.picture, bytes);
    } else {
      let n = 1;
      while (this.pkg.has('word/media/rutba' + n + '.png')) n += 1;
      this.pkg.addPart('word/media/rutba' + n + '.png', bytes, 'image/png');
      const rId = this._addRel(IMAGE_REL_TYPE, 'media/rutba' + n + '.png');
      drawing = drawing.replace(/(<a:blip\b[^>]*\br:embed=")[^"]*(")/, (m, a, b) => a + rId + b);
    }
    drawing = drawing.replace(/<r3d:model\b[^>]*\/>/, (tag) => model3dTag(attrs(tag.slice(10))['r:embed'], view));
    const p = this.editParagraph(index);
    const xml = p.xml.slice(0, at.d.index) + drawing + p.xml.slice(at.d.index + at.d[0].length);
    this._spliceBody(p.start, p.end, xml);
    return this;
  }

  /**
   * How a picture sits in its paragraph: in the line, or floating with the
   * text wrapping round it, or behind or in front of it. Rewrites the
   * picture's drawing between `wp:inline` and `wp:anchor` in place; the
   * picture itself — the blip, the size, the name — is untouched, so the
   * file round-trips whichever way it went. `wrap` is one of inline,
   * square, tight, topAndBottom, behind, front; `hAlign` left, center or
   * right, relative to the margins.
   */
  setImageLayout(index, imageIndex, { wrap = 'inline', hAlign = 'left' } = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const drawings = [...p.xml.matchAll(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g)].filter((m) => /<a:blip\b/.test(m[0]));
    const d = drawings[imageIndex];
    if (!d) throw new Error('no picture ' + imageIndex + ' in paragraph ' + index);
    const inner = d[0];
    const extent = /<wp:extent\b[^>]*\/>/.exec(inner)?.[0] ?? '<wp:extent cx="914400" cy="914400"/>';
    const docPr = /<wp:docPr\b[^>]*\/>|<wp:docPr\b[^>]*>[\s\S]*?<\/wp:docPr>/.exec(inner)?.[0] ?? '<wp:docPr id="1" name="Picture"/>';
    const graphic = /<a:graphic\b[\s\S]*<\/a:graphic>/.exec(inner)?.[0];
    if (!graphic) throw new Error('the picture has no graphic');
    const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
    let drawing;
    if (wrap === 'inline') {
      drawing = '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" ' + WP + '>' + extent + docPr + '<wp:cNvGraphicFramePr/>' + graphic + '</wp:inline></w:drawing>';
    } else {
      const align = { left: 'left', center: 'center', centre: 'center', right: 'right' }[hAlign] || 'left';
      // Word wants a wrap polygon with wrapTight; a square is what it draws
      // for a rectangular picture anyway.
      const wrapXml = wrap === 'square' || wrap === 'tight' ? '<wp:wrapSquare wrapText="bothSides"/>'
        : wrap === 'topAndBottom' ? '<wp:wrapTopAndBottom/>'
          : '<wp:wrapNone/>';
      const behind = wrap === 'behind' ? '1' : '0';
      drawing = '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="' + behind + '" locked="0" layoutInCell="1" allowOverlap="1" ' + WP + '>'
        + '<wp:simplePos x="0" y="0"/>'
        + '<wp:positionH relativeFrom="margin"><wp:align>' + align + '</wp:align></wp:positionH>'
        + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        + extent + '<wp:effectExtent l="0" t="0" r="0" b="0"/>' + wrapXml + docPr + '<wp:cNvGraphicFramePr/>' + graphic
        + '</wp:anchor></w:drawing>';
    }
    const xml = p.xml.slice(0, d.index) + drawing + p.xml.slice(d.index + inner.length);
    this._spliceBody(p.start, p.end, xml);
    return this;
  }

  /** Paragraph styles resolved from word/styles.xml, flattened, in CSS px. */
  paragraphStyles() {
    const part = 'word/styles.xml';
    return readParagraphStyles(this.pkg.has(part) ? this.pkg.text(part) : null, { ...this.themeFonts(), colours: this.themeColours() });
  }

  /** Character styles resolved from word/styles.xml — what a `w:rStyle` gives a run. */
  characterStyles() {
    const part = 'word/styles.xml';
    return readCharacterStyles(this.pkg.has(part) ? this.pkg.text(part) : null, { ...this.themeFonts(), colours: this.themeColours() });
  }

  /** The theme part, by the main part's relationship, or the first there is — or null. */
  themePart() {
    const rel = this.pkg.rels(this.mainPart).find((r) => /\/relationships\/theme$/.test(r.Type));
    if (rel) {
      const dir = this.mainPart.slice(0, this.mainPart.lastIndexOf('/') + 1);
      const target = rel.Target.startsWith('/') ? rel.Target.slice(1) : dir + rel.Target;
      if (this.pkg.has(target)) return target;
    }
    return this.pkg.partNames().find((n) => /^word\/theme\/theme\d*\.xml$/.test(n)) || null;
  }

  /**
   * Design → Themes, Colours, Fonts and Effects: the theme part replaced —
   * written where the document keeps it, or made with its relationship and
   * content type for a document that had none. The heading and body faces
   * and the theme colours the styles and runs name are read afresh.
   */
  setThemePart(xml) {
    let part = this.themePart();
    if (!part) {
      part = 'word/theme/theme1.xml';
      this.pkg.addPart(part, Buffer.from(String(xml), 'utf8'), 'application/vnd.openxmlformats-officedocument.theme+xml');
      this._addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme', 'theme/theme1.xml');
    } else {
      this.pkg.write_(part, Buffer.from(String(xml), 'utf8'));
    }
    this._themeFonts = null;
    this._themeColours = null;
    this.dirty = true;
    return part;
  }

  /**
   * The theme's heading and body faces. Word names nearly every font through
   * these two slots, so a reader that ignores the theme shows every document
   * in Calibri. Cached; Design's theme choices clear it (`setThemePart`).
   */
  themeFonts() {
    if (this._themeFonts) return this._themeFonts;
    const part = this.pkg.partNames().find((n) => /^word\/theme\/theme\d*\.xml$/.test(n));
    this._themeFonts = readThemeFonts(part ? this.pkg.text(part) : null);
    return this._themeFonts;
  }

  /** Numbering definitions from word/numbering.xml: numId -> levels. */
  numberingDefs() {
    const part = 'word/numbering.xml';
    return readNumberingDefs(this.pkg.has(part) ? this.pkg.text(part) : null);
  }

  /**
   * Ensure a bullet and a decimal-number list definition exist, returning the
   * two numIds a paragraph's `<w:numPr>` points at.
   *
   * This is the WRITE half of numbering — `numberingDefs()` above is the read
   * half. The list button in the editor toggles a paragraph into a list, and a
   * list needs a definition to point at: this makes one. It is careful to be a
   * no-op-shaped operation whenever it can — a document that already carries a
   * suitable bullet or decimal definition reuses it rather than growing a
   * duplicate, so toggling the same list on and off never bloats numbering.xml.
   *
   * Only called when a list is actually applied, so a document that never gets a
   * list keeps no numbering.xml and round-trips byte-identical. When the part is
   * absent it is created — with its content-type override and a numbering
   * relationship on the main document — exactly as Word would have written them.
   *
   * @returns {{bullet: string, number: string, outline: string}} the numIds to write into numPr
   */
  ensureListNumbering() {
    const part = 'word/numbering.xml';
    const has = this.pkg.has(part);
    const xml = has ? this.pkg.text(part) : null;
    const found = this._classifyNumbering(xml);

    let bulletId = found.bullet;
    let numberId = found.number;
    let outlineId = found.outline;
    if (bulletId && numberId && outlineId) return { bullet: bulletId, number: numberId, outline: outlineId };

    let nextAbstract = found.maxAbstract + 1;
    let nextNum = found.maxNum + 1;
    const abstracts = [];
    const nums = [];

    if (!bulletId) {
      const aId = nextAbstract++;
      const nId = nextNum++;
      abstracts.push(bulletAbstract(aId));
      nums.push(numDef(nId, aId));
      bulletId = String(nId);
    }
    if (!numberId) {
      const aId = nextAbstract++;
      const nId = nextNum++;
      abstracts.push(numberAbstract(aId));
      nums.push(numDef(nId, aId));
      numberId = String(nId);
    }
    if (!outlineId) {
      const aId = nextAbstract++;
      const nId = nextNum++;
      abstracts.push(outlineAbstract(aId));
      nums.push(numDef(nId, aId));
      outlineId = String(nId);
    }

    if (!has) {
      const body =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:numbering xmlns:w="' + WORD_NS + '">' + abstracts.join('') + nums.join('') + '</w:numbering>';
      this.pkg.addPart(part, body, NUMBERING_CT);
      this._ensureNumberingRel();
    } else {
      this.pkg.write_(part, this._spliceNumbering(xml, abstracts.join(''), nums.join('')));
    }
    return { bullet: bulletId, number: numberId, outline: outlineId };
  }

  /**
   * The numId of one of Home → Multilevel List's library lists ('outlineParen',
   * 'outlineRoman', 'legal'): the one the document has already, found by its
   * name, or a new definition and number written for it. Word's own three
   * come from `ensureListNumbering`.
   */
  /**
   * The paragraph styles in a list by their own `w:numPr` (or a style they
   * are based on): style id → `{ numId, level }`, the level the style's own,
   * else the level that names the style (`w:pStyle` in the definition), as
   * Word reads a heading linked to a multilevel list.
   */
  styleNumbering() {
    // A part changes only by write_, which puts a new buffer in its place, so
    // the buffers themselves say whether the map is still current: decoding
    // both parts per paragraph took a minute on a long manual.
    const stylesData = this.pkg.has('word/styles.xml') ? this.pkg.read('word/styles.xml') : null;
    const numberingData = this.pkg.has('word/numbering.xml') ? this.pkg.read('word/numbering.xml') : null;
    if (this._styleNumberingFor && this._styleNumberingFor.styles === stylesData && this._styleNumberingFor.numbering === numberingData) return this._styleNumberingMap;
    const styles = stylesData ? stylesData.toString('utf8') : '';
    const numbering = numberingData ? numberingData.toString('utf8') : '';
    const own = {};
    const based = {};
    for (const m of styles.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
      const a = attrs(m[1]);
      if (a['w:type'] && a['w:type'] !== 'paragraph') continue;
      const id = a['w:styleId'];
      if (!id) continue;
      based[id] = /<w:basedOn\b[^>]*w:val="([^"]*)"/.exec(m[2])?.[1] ?? null;
      const numPr = /<w:numPr\b[^>]*>([\s\S]*?)<\/w:numPr>/.exec(m[2]);
      if (!numPr) continue;
      const numId = /<w:numId\b[^>]*w:val="([^"]*)"/.exec(numPr[1])?.[1];
      const ilvl = /<w:ilvl\b[^>]*w:val="([^"]*)"/.exec(numPr[1])?.[1];
      own[id] = { numId: numId ?? null, level: ilvl != null ? Number(ilvl) || 0 : null };
    }
    // The level a definition gives a style it names.
    const named = {};
    const absOf = {};
    for (const m of numbering.matchAll(/<w:num\b([^>]*)>([\s\S]*?)<\/w:num>/g)) absOf[attrs(m[1])['w:numId']] = /<w:abstractNumId\b[^>]*w:val="([^"]*)"/.exec(m[2])?.[1];
    for (const m of numbering.matchAll(/<w:abstractNum\b([^>]*)>([\s\S]*?)<\/w:abstractNum>/g)) {
      const absId = attrs(m[1])['w:abstractNumId'];
      for (const lvl of m[2].matchAll(/<w:lvl\b([^>]*)>([\s\S]*?)<\/w:lvl>/g)) {
        const linked = /<w:pStyle\b[^>]*w:val="([^"]*)"/.exec(lvl[2])?.[1];
        if (linked) named[absId + '|' + linked] = Number(attrs(lvl[1])['w:ilvl']) || 0;
      }
    }
    const map = {};
    for (const id of Object.keys(based)) {
      let at = id;
      const seen = new Set();
      while (at && !own[at] && !seen.has(at)) { seen.add(at); at = based[at]; }
      const found = at ? own[at] : null;
      if (!found || !found.numId || found.numId === '0') continue;
      map[id] = { numId: found.numId, level: found.level ?? named[absOf[found.numId] + '|' + id] ?? named[absOf[found.numId] + '|' + at] ?? 0 };
    }
    this._styleNumberingFor = { styles: stylesData, numbering: numberingData };
    this._styleNumberingMap = map;
    return map;
  }

  /**
   * Home → Multilevel List → Define New Multilevel List: a list of one's own,
   * level by level, each `{ format, text, start, legal, indentTw, hangingTw,
   * style }` — `text` with %1 to %9 for the levels' numbers, `style` a
   * paragraph style the level is linked to, so every paragraph of that style
   * (Heading 1, Heading 2) is numbered by it, as Word links a heading to a
   * list. Written named, as Word names a list; a style is linked to one list
   * at a time. Returns the new numId.
   */
  defineList({ name = null, levels = [] } = {}) {
    const FORMATS = ['decimal', 'decimalZero', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman', 'bullet', 'none'];
    if (!Array.isArray(levels) || !levels.length) throw new Error('A list needs at least one level.');
    const catalogue = this.paragraphStyles();
    const given = levels.slice(0, 9).map((l, i) => {
      const format = l.format ?? 'decimal';
      if (!FORMATS.includes(format)) throw new Error(`"${format}" is not a number style Word knows.`);
      const text = String(l.text ?? (format === 'bullet' ? '•' : '%' + (i + 1) + '.'));
      if (text.length > 60) throw new Error('A level\'s number text is too long.');
      const start = Math.max(0, Math.min(32767, Math.round(Number(l.start ?? 1))));
      if (!Number.isFinite(start)) throw new Error('A level starts at a whole number.');
      const twips = (v, d) => Math.max(0, Math.min(31680, Math.round(Number(v ?? d) || 0)));
      if (l.style != null && !catalogue[l.style]) throw new Error(`There is no paragraph style "${l.style}" to link a level to.`);
      return { format, text, start, legal: Boolean(l.legal), indentTw: twips(l.indentTw, 720 * (i + 1)), hangingTw: twips(l.hangingTw, 360), style: l.style ?? null };
    });
    const linkedStyles = given.map((l) => l.style).filter(Boolean);
    if (new Set(linkedStyles).size !== linkedStyles.length) throw new Error('A style can be linked to one level only.');
    // The rest of the nine levels, as Word fills a list it was given fewer of.
    const FMT = ['decimal', 'lowerLetter', 'lowerRoman'];
    for (let i = given.length; i < 9; i++) given.push({ format: FMT[i % 3], text: '%' + (i + 1) + '.', start: 1, legal: false, indentTw: 720 * (i + 1), hangingTw: 360, style: null });
    const part = 'word/numbering.xml';
    if (!this.pkg.has(part)) this.ensureListNumbering();
    // A style moves to the new list: the old lists stop naming it.
    let xml = this.pkg.text(part);
    for (const id of linkedStyles) xml = xml.split('<w:pStyle w:val="' + esc(id) + '"/>').join('');
    const found = this._classifyNumbering(xml);
    const aId = found.maxAbstract + 1;
    const nId = found.maxNum + 1;
    const title = String(name || '').trim() || 'Rutba list ' + nId;
    let abs = '<w:abstractNum w:abstractNumId="' + aId + '"><w:multiLevelType w:val="multilevel"/><w:name w:val="' + esc(title) + '"/>';
    given.forEach((l, i) => {
      abs += '<w:lvl w:ilvl="' + i + '"><w:start w:val="' + l.start + '"/><w:numFmt w:val="' + l.format + '"/>'
        + (l.style ? '<w:pStyle w:val="' + esc(l.style) + '"/>' : '') + (l.legal ? '<w:isLgl/>' : '')
        + '<w:lvlText w:val="' + esc(l.text) + '"/><w:lvlJc w:val="left"/>'
        + '<w:pPr><w:ind w:left="' + l.indentTw + '" w:hanging="' + l.hangingTw + '"/></w:pPr></w:lvl>';
    });
    abs += '</w:abstractNum>';
    this.pkg.write_(part, this._spliceNumbering(xml, abs, numDef(nId, aId)));
    // Each linked style numbered by the new list, at its level.
    if (linkedStyles.length) {
      let styles = this.pkg.text('word/styles.xml');
      given.forEach((l, i) => { if (l.style) styles = withStyleNumPr(styles, l.style, '<w:numPr>' + (i ? '<w:ilvl w:val="' + i + '"/>' : '') + '<w:numId w:val="' + nId + '"/></w:numPr>'); });
      this.pkg.write_('word/styles.xml', styles);
    }
    return String(nId);
  }

  ensureListDefinition(style) {
    if (!LIST_LIBRARY[style]) {
      const ids = this.ensureListNumbering();
      return ids[style] ?? ids.number;
    }
    const part = 'word/numbering.xml';
    if (!this.pkg.has(part)) this.ensureListNumbering();
    const xml = this.pkg.text(part);
    const name = LIST_LIBRARY[style].name;
    const abs = [...xml.matchAll(/<w:abstractNum\b([^>]*)>([\s\S]*?)<\/w:abstractNum>/g)].find((m) => m[2].includes('<w:name w:val="' + name + '"/>'));
    if (abs) {
      const absId = attrs(abs[1])['w:abstractNumId'];
      const num = [...xml.matchAll(/<w:num\b([^>]*)>([\s\S]*?)<\/w:num>/g)].find((m) => new RegExp('<w:abstractNumId\\b[^>]*\\bw:val="' + absId + '"').test(m[2]));
      if (num) return String(attrs(num[1])['w:numId']);
    }
    const found = this._classifyNumbering(xml);
    const aId = found.maxAbstract + 1;
    const nId = found.maxNum + 1;
    this.pkg.write_(part, this._spliceNumbering(xml, libraryAbstract(aId, style), numDef(nId, aId)));
    return String(nId);
  }

  /**
   * Which numIds already carry a bullet or a decimal level-0 definition, plus the
   * highest ids in use — everything `ensureListNumbering` needs to decide whether
   * to reuse or to mint fresh ids that cannot collide.
   */
  _classifyNumbering(xml) {
    const out = { bullet: null, number: null, outline: null, maxNum: 0, maxAbstract: -1 };
    if (!xml) return out;

    // A `<w:num>` points at a `<w:abstractNum>`; the abstract's level-0 numFmt
    // (its first, since level 0 is written first) is what says bullet vs number,
    // and a second level whose text carries the first's number — "%1.%2." —
    // is what says multilevel.
    const absFmt = new Map();
    const absOutline = new Set();
    for (const m of xml.matchAll(/<w:abstractNum\b([^>]*)>([\s\S]*?)<\/w:abstractNum>/g)) {
      const id = attrs(m[1])['w:abstractNumId'];
      if (id !== undefined) out.maxAbstract = Math.max(out.maxAbstract, Number(id));
      const fmt = /<w:numFmt\b[^>]*\bw:val="([^"]*)"/.exec(m[2]);
      absFmt.set(String(id), fmt ? fmt[1] : 'decimal');
      const lvl1 = /<w:lvl w:ilvl="1"[^>]*>([\s\S]*?)<\/w:lvl>/.exec(m[2]);
      if (lvl1 && /<w:lvlText\b[^>]*\bw:val="%1\.%2\.?"/.test(lvl1[1])) absOutline.add(String(id));
    }
    for (const m of xml.matchAll(/<w:num\b([^>]*)>([\s\S]*?)<\/w:num>/g)) {
      const numId = attrs(m[1])['w:numId'];
      if (numId === undefined) continue;
      out.maxNum = Math.max(out.maxNum, Number(numId));
      const absId = /<w:abstractNumId\b[^>]*\bw:val="([^"]*)"/.exec(m[2]);
      const fmt = absId ? absFmt.get(absId[1]) : undefined;
      if (fmt === 'bullet') { if (!out.bullet) out.bullet = String(numId); }
      else if (fmt === 'decimal' && absId && absOutline.has(absId[1])) { if (!out.outline) out.outline = String(numId); }
      else if (fmt === 'decimal') { if (!out.number) out.number = String(numId); }
    }
    return out;
  }

  /** Splice new abstractNums (before the first `<w:num>`) and nums (at the end). */
  _spliceNumbering(xml, abstractsXml, numsXml) {
    let out = xml;
    if (abstractsXml) {
      const firstNum = /<w:num\b/.exec(out);
      out = firstNum
        ? out.slice(0, firstNum.index) + abstractsXml + out.slice(firstNum.index)
        : out.replace('</w:numbering>', () => abstractsXml + '</w:numbering>');
    }
    if (numsXml) out = out.replace('</w:numbering>', () => numsXml + '</w:numbering>');
    return out;
  }

  /** Point the main document at word/numbering.xml, creating its .rels if needed. */
  _ensureNumberingRel() {
    const relsPath = OoxmlPackage.relsPathFor(this.mainPart);
    const xml = this.pkg.has(relsPath) ? this.pkg.text(relsPath) : null;
    if (xml && (/Target="numbering\.xml"/.test(xml) || xml.includes('Type="' + NUMBERING_REL_TYPE + '"'))) return;
    this._addRel(NUMBERING_REL_TYPE, 'numbering.xml');
  }

  /**
   * Add one relationship from the main document, creating its .rels part if
   * the file never had one, and return the fresh rId. The numbering, styles
   * and image writers all reach parts through this — a target with no
   * relationship is a part Word will never look at.
   */
  _addRel(type, target, { external = false } = {}) {
    const relsPath = OoxmlPackage.relsPathFor(this.mainPart);
    const mode = external ? ' TargetMode="External"' : '';
    if (!this.pkg.has(relsPath)) {
      this.pkg.addPart(relsPath,
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + type + '" Target="' + esc(target) + '"' + mode + '/>' +
        '</Relationships>');
      return 'rId1';
    }
    const xml = this.pkg.text(relsPath);
    const ids = [...xml.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]));
    const next = 'rId' + ((ids.length ? Math.max(...ids) : 0) + 1);
    const rel = '<Relationship Id="' + next + '" Type="' + type + '" Target="' + esc(target) + '"' + mode + '/>';
    this.pkg.write_(relsPath, xml.replace('</Relationships>', () => rel + '</Relationships>'));
    return next;
  }

  /**
   * Mint a link token for a URL — the hyperlink relationship (External, the
   * way a docx points outside itself) plus the attribute string a
   * `<w:hyperlink>` wrapper carries. The token is what a run's `link` field
   * holds; `renderRuns` writes it back verbatim.
   */
  makeLink(url) {
    const target = String(url);
    if (!/^(https?:\/\/|mailto:)/i.test(target)) {
      throw new Error('a link must start http://, https:// or mailto: — got ' + target);
    }
    const rId = this._addRel(HYPERLINK_REL_TYPE, target, { external: true });
    return ' r:id="' + rId + '" w:history="1"';
  }

  /**
   * What a link token points at, for display: the relationship's URL, or
   * `#anchor` for an internal `w:anchor` link. Null when the token resolves
   * to nothing — a dangling id in a damaged file.
   */
  linkTarget(token) {
    const anchor = /\bw:anchor="([^"]*)"/.exec(String(token));
    if (anchor) return '#' + unesc(anchor[1]);
    const id = /\br:id="([^"]*)"/.exec(String(token));
    if (!id) return null;
    const rel = this.pkg.rels(this.mainPart).find((r) => r.Id === id[1]);
    return rel ? rel.Target : null;
  }

  /**
   * Give a document with NO styles part the standard catalogue, so picking
   * "Heading 1" has somewhere to point. A file that already has a styles part
   * is left completely alone — its catalogue is its own, and rewriting an
   * existing styles.xml restyles every paragraph that references it (the
   * append-never-rewrite rule). Returns whether anything was written.
   */
  ensureParagraphStyles() {
    const part = 'word/styles.xml';
    if (this.pkg.has(part)) return false;
    this.pkg.addPart(part, STANDARD_STYLES_XML, STYLES_CT);
    this._addRel(STYLES_REL_TYPE, 'styles.xml');
    return true;
  }

  /**
   * Review → Language → Set As Default: the language every run without one
   * of its own is proofed in — `<w:lang>` in the stylesheet's
   * `w:docDefaults`, the floor of every style chain, as Word keeps it. The
   * rest of the defaults and the catalogue are left as they were; a document
   * with no styles part is given the standard one first.
   */
  setDefaultLanguage(tag) {
    langElement(null, tag);
    this.ensureParagraphStyles();
    const part = 'word/styles.xml';
    let xml = this.pkg.text(part);
    if (!/<w:docDefaults\b/.test(xml)) {
      xml = xml.replace(/<w:styles\b[^>]*>/, (open) => open + '<w:docDefaults></w:docDefaults>');
    } else if (/<w:docDefaults\b[^>]*\/>/.test(xml)) {
      xml = xml.replace(/<w:docDefaults\b[^>]*\/>/, () => '<w:docDefaults></w:docDefaults>');
    }
    const defaults = /<w:docDefaults\b[^>]*>[\s\S]*?<\/w:docDefaults>/.exec(xml);
    let inner = defaults[0];
    // rPrDefault leads docDefaults; its rPr may be missing, bare or empty.
    if (/<w:rPrDefault\b[^>]*\/>/.test(inner)) inner = inner.replace(/<w:rPrDefault\b[^>]*\/>/, () => '<w:rPrDefault></w:rPrDefault>');
    if (!/<w:rPrDefault\b/.test(inner)) inner = inner.replace(/^<w:docDefaults\b[^>]*>/, (open) => open + '<w:rPrDefault></w:rPrDefault>');
    inner = inner.replace(/(<w:rPrDefault\b[^>]*>)([\s\S]*?)(<\/w:rPrDefault>)/, (m, open, body, close) => {
      let rPr = /<w:rPr\b[^>]*\/>/.test(body) ? body.replace(/<w:rPr\b[^>]*\/>/, () => '<w:rPr></w:rPr>') : body;
      if (!/<w:rPr\b/.test(rPr)) rPr = '<w:rPr></w:rPr>' + rPr;
      rPr = rPr.replace(/(<w:rPr\b[^>]*>)([\s\S]*?)(<\/w:rPr>)/, (whole, o, props, c) => {
        const existing = /<w:lang\b([^>]*)\/>/.exec(props);
        const element = langElement(existing ? existing[1] : null, tag);
        if (existing) return o + props.replace(existing[0], () => element) + c;
        // lang sits ahead of the East Asian layout and the rest that close rPr.
        const tail = /<w:(?:eastAsianLayout|specVanish|oMath)\b/.exec(props);
        return tail ? o + props.slice(0, tail.index) + element + props.slice(tail.index) + c : o + props + element + c;
      });
      return open + rPr + close;
    });
    this.pkg.write_(part, xml.slice(0, defaults.index) + inner + xml.slice(defaults.index + defaults[0].length));
    this.dirty = true;
  }

  /**
   * The "Caption" style, written once — Word's own on a document that never
   * had one: italic, 9pt, a little space after so two captions in a row do
   * not run together. `ensureParagraphStyles` above only ever writes the
   * WHOLE part fresh, for a document that has none at all; this instead adds
   * one STYLE to an existing styles.xml, the way `ensureListNumbering` adds
   * one numbering definition to an existing numbering.xml rather than
   * replacing the file — an existing catalogue is a template author's own
   * and is never rewritten, only ever added to.
   */
  _ensureCaptionStyle() {
    this.ensureParagraphStyles();
    const part = 'word/styles.xml';
    const xml = this.pkg.text(part);
    if (/<w:style\b[^>]*\bw:styleId="Caption"/.test(xml)) return;
    const style = '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/>'
      + '<w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:i/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>';
    this.pkg.write_(part, xml.replace('</w:styles>', () => style + '</w:styles>'));
  }

  /**
   * Home → Styles → Modify Style, and Update Heading 1 to Match Selection:
   * one paragraph style's look changed in word/styles.xml, so every
   * paragraph that has the style follows. Each field is changed only when
   * given; null takes the style's own setting off, so it falls back to the
   * style it is based on.
   *
   *   fontName       the face, as rFonts ascii and hAnsi (a theme font goes)
   *   sizePt         the size in points (half points kept)
   *   bold, italic   true or false
   *   colour         'RRGGBB' or '#RRGGBB' (a theme colour goes)
   *   spaceBeforePt  space above in points
   *   spaceAfterPt   space below in points
   *
   * A style the file does not define yet, but the standard catalogue does
   * (Heading 1 in a file that has only Normal), is added first, as Word adds
   * a built-in style the first time it is changed. Any other unknown id is
   * refused. Only this one style element is rewritten.
   */
  modifyStyle(styleId, spec = {}) {
    const id = String(styleId || '');
    if (!id) throw new Error('no style named');
    this.ensureParagraphStyles();
    const part = 'word/styles.xml';
    let xml = this.pkg.text(part);
    let at = styleElementOf(xml, id);
    if (!at) {
      const standard = styleElementOf(STANDARD_STYLES_XML, id);
      if (!standard) throw new Error('this document has no paragraph style "' + id + '"');
      xml = xml.replace('</w:styles>', () => standard[0] + '</w:styles>');
      at = styleElementOf(xml, id);
    }
    let style = at[0];
    if (/\/>$/.test(style)) style = style.replace(/\/>$/, '>') + '</w:style>';
    const open = /^<w:style\b[^>]*>/.exec(style)[0];
    let inner = style.slice(open.length, style.length - '</w:style>'.length);

    const has = (k) => Object.prototype.hasOwnProperty.call(spec, k) && spec[k] !== undefined;
    // The run properties.
    let rPr = takeStyleChild(inner, 'rPr');
    inner = rPr.rest;
    let r = rPr.inner;
    if (has('fontName')) {
      const face = spec.fontName == null ? '' : String(spec.fontName).trim();
      r = setStyleChild(r, 'rFonts', face ? '<w:rFonts w:ascii="' + esc(face) + '" w:hAnsi="' + esc(face) + '" w:cs="' + esc(face) + '"/>' : null, STYLE_RPR_ORDER);
    }
    if (has('sizePt')) {
      const half = spec.sizePt == null ? null : Math.max(2, Math.round(Number(spec.sizePt) * 2));
      if (spec.sizePt != null && !Number.isFinite(half)) throw new Error('a size in points, please');
      r = setStyleChild(r, 'sz', half ? '<w:sz w:val="' + half + '"/>' : null, STYLE_RPR_ORDER);
      r = setStyleChild(r, 'szCs', half ? '<w:szCs w:val="' + half + '"/>' : null, STYLE_RPR_ORDER);
    }
    // Off, when the style it is based on turns it on, is said outright.
    const basedOn = /<w:basedOn\b[^>]*\bw:val="([^"]*)"/.exec(inner)?.[1] ?? null;
    const base = basedOn ? readParagraphStyles(xml)[basedOn] || {} : {};
    for (const [key, tag] of [['bold', 'b'], ['italic', 'i']]) {
      if (!has(key)) continue;
      const on = Boolean(spec[key]);
      const off = !on && base[key] ? ' w:val="0"' : null;
      r = setStyleChild(r, tag, on ? '<w:' + tag + '/>' : off ? '<w:' + tag + off + '/>' : null, STYLE_RPR_ORDER);
      r = setStyleChild(r, tag + 'Cs', on ? '<w:' + tag + 'Cs/>' : off ? '<w:' + tag + 'Cs' + off + '/>' : null, STYLE_RPR_ORDER);
    }
    if (has('colour')) {
      const hex = spec.colour == null ? '' : String(spec.colour).replace(/^#/, '').toUpperCase();
      if (hex && !/^[0-9A-F]{6}$/.test(hex)) throw new Error('a colour as six hex digits, please');
      r = setStyleChild(r, 'color', hex ? '<w:color w:val="' + hex + '"/>' : null, STYLE_RPR_ORDER);
    }
    // The paragraph's spacing: before and after, the line spacing kept.
    let pPr = takeStyleChild(inner, 'pPr');
    inner = pPr.rest;
    let p = pPr.inner;
    if (has('spaceBeforePt') || has('spaceAfterPt')) {
      const now = /<w:spacing\b([^>]*?)\/?>/.exec(p);
      const attrsNow = {};
      if (now) for (const m of now[1].matchAll(/(w:\w+)="([^"]*)"/g)) attrsNow[m[1]] = m[2];
      for (const [key, name] of [['spaceBeforePt', 'before'], ['spaceAfterPt', 'after']]) {
        if (!has(key)) continue;
        delete attrsNow['w:' + name + 'Lines'];
        delete attrsNow['w:' + name + 'Autospacing'];
        if (spec[key] == null) delete attrsNow['w:' + name];
        else attrsNow['w:' + name] = String(Math.max(0, Math.round(Number(spec[key]) * 20)));
      }
      const pairs = Object.entries(attrsNow);
      p = setStyleChild(p, 'spacing', pairs.length ? '<w:spacing ' + pairs.map(([k, v]) => k + '="' + v + '"').join(' ') + '/>' : null, STYLE_PPR_ORDER);
    }
    // Back in the schema's order: pPr, then rPr, then the table parts.
    const pXml = p ? '<w:pPr>' + p + '</w:pPr>' : '';
    const rXml = r ? '<w:rPr>' + r + '</w:rPr>' : '';
    const later = /<w:(?:tblPr|trPr|tcPr|tblStylePr)\b/.exec(inner);
    inner = later ? inner.slice(0, later.index) + pXml + rXml + inner.slice(later.index) : inner + pXml + rXml;
    xml = xml.slice(0, at.index) + open + inner + '</w:style>' + xml.slice(at.index + at[0].length);
    this.pkg.write_(part, xml);
    this.dirty = true;
    return this;
  }

  /**
   * Page setup — orientation, paper size, margin presets — by editing the
   * body's `w:sectPr` in place. Everything not named rides through: header
   * and footer distances, the gutter, section type, header references.
   *
   *   orientation  'portrait' | 'landscape'
   *   size         'A4' | 'Letter' | 'Legal'
   *   margins      'normal' | 'narrow' | 'wide', or {top,right,bottom,left} twips
   *
   * Width and height are stored already-swapped for landscape (with
   * `w:orient` as the label), which is how Word writes it — the parser
   * reports the same way, so the two agree by construction.
   */
  /**
   * Set or clear the page borders: `<w:pgBorders>` in the body's
   * `w:sectPr`, where the schema puts it — after the margins, before the
   * line numbering, page numbering and columns. Sides come as
   * { top, left, bottom, right } of { style, widthPx, colour, spacePt } and
   * `offsetFrom` 'page' (the default, Word's own: 24 pt in from the edge)
   * or 'text' (out from the text by the space). null, or no sides, takes
   * the element off.
   */
  setPageBorders(borders) {
    const { prefix, body, suffix } = this._body();
    const at = mainSectPr(body);
    if (!at) throw new Error('this document has no section properties to border');
    let sectPr = at[0];
    if (/^<w:sectPr\b[^>]*\/>$/.test(sectPr)) sectPr = sectPr.replace(/\/>$/, '>') + '</w:sectPr>';
    sectPr = sectPr.replace(/<w:pgBorders\b[^>]*\/>|<w:pgBorders\b[^>]*>[\s\S]*?<\/w:pgBorders>/, '');
    const sides = ['top', 'left', 'bottom', 'right'].filter((s) => borders && borders[s]);
    if (sides.length) {
      const offsetFrom = borders.offsetFrom === 'text' ? 'text' : 'page';
      const xml = '<w:pgBorders w:offsetFrom="' + offsetFrom + '">' + sides.map((s) => {
        const b = borders[s];
        const sz = Math.max(2, Math.round((Number(b.widthPx) || 1) * 6));
        const colour = b.colour ? String(b.colour).replace('#', '').toUpperCase() : 'auto';
        const space = b.spacePt === undefined ? (offsetFrom === 'page' ? 24 : 4) : Math.max(0, Math.round(Number(b.spacePt) || 0));
        return '<w:' + s + ' w:val="' + (b.style || 'single') + '" w:sz="' + sz + '" w:space="' + space + '" w:color="' + colour + '"/>';
      }).join('') + '</w:pgBorders>';
      // After the last child the schema puts before it; failing one, before
      // the first it puts after; failing both, at the end.
      let before = -1;
      for (const m of sectPr.matchAll(/<w:(?:headerReference|footerReference|footnotePr|endnotePr|type|pgSz|pgMar|paperSrc)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:(?:footnotePr|endnotePr)>)/g)) {
        before = m.index + m[0].length;
      }
      const later = /<w:(?:lnNumType|pgNumType|cols|formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/.exec(sectPr);
      sectPr = before >= 0
        ? sectPr.slice(0, before) + xml + sectPr.slice(before)
        : later
          ? sectPr.slice(0, later.index) + xml + sectPr.slice(later.index)
          : sectPr.replace('</w:sectPr>', () => xml + '</w:sectPr>');
    }
    this.xml = prefix + body.slice(0, at.index) + sectPr + body.slice(at.index + at[0].length) + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Line numbering — Layout → Line Numbers: `<w:lnNumType>` in the section,
   * after the page borders where the schema puts it. { countBy, restart
   * ('continuous' | 'newPage' | 'newSection'), start, distancePx }; null
   * takes it off.
   */
  setLineNumbers(spec) {
    const { prefix, body, suffix } = this._body();
    const at = mainSectPr(body);
    if (!at) throw new Error('this document has no section properties to number');
    let sectPr = at[0];
    if (/^<w:sectPr\b[^>]*\/>$/.test(sectPr)) sectPr = sectPr.replace(/\/>$/, '>') + '</w:sectPr>';
    sectPr = sectPr.replace(/<w:lnNumType\b[^>]*\/>|<w:lnNumType\b[^>]*>[\s\S]*?<\/w:lnNumType>/, '');
    if (spec) {
      const countBy = Math.max(1, Math.round(Number(spec.countBy) || 1));
      const restart = ['continuous', 'newPage', 'newSection'].includes(spec.restart) ? spec.restart : 'continuous';
      const start = Math.max(1, Math.round(Number(spec.start) || 1));
      const distance = spec.distancePx != null ? ' w:distance="' + Math.max(0, Math.round(Number(spec.distancePx) * 15)) + '"' : '';
      const xml = '<w:lnNumType w:countBy="' + countBy + '"' + (start !== 1 ? ' w:start="' + start + '"' : '') + distance + ' w:restart="' + restart + '"/>';
      let before = -1;
      for (const m of sectPr.matchAll(/<w:(?:headerReference|footerReference|footnotePr|endnotePr|type|pgSz|pgMar|paperSrc|pgBorders)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:(?:footnotePr|endnotePr|pgBorders)>)/g)) {
        before = m.index + m[0].length;
      }
      const later = /<w:(?:pgNumType|cols|formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/.exec(sectPr);
      sectPr = before >= 0
        ? sectPr.slice(0, before) + xml + sectPr.slice(before)
        : later
          ? sectPr.slice(0, later.index) + xml + sectPr.slice(later.index)
          : sectPr.replace('</w:sectPr>', () => xml + '</w:sectPr>');
    }
    this.xml = prefix + body.slice(0, at.index) + sectPr + body.slice(at.index + at[0].length) + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Layout → Columns: `<w:cols>` in the section, after the page numbering
   * where the schema puts it (see the `later` regex below, which already
   * knew that before this wrote anything there). `{ count, spaceTwips =
   * 720, separator = false, widths }`; `widths` — one per column, in
   * twips — is how Word's own Left and Right presets write two columns of
   * different widths (`w:equalWidth="0"` plus a `w:col` each); leaving it
   * out shares the content width equally, the ordinary case. `count` 1, or
   * null, takes the element off — Word never writes `w:cols` for one column.
   * `rtl` turns the section right to left (`w:bidi`), its columns flowing
   * from the right, or back.
   */
  setPageSetup({ orientation, size, margins, columns, rtl } = {}) {
    const PAPER = { A4: [11906, 16838], Letter: [12240, 15840], Legal: [12240, 20160], A3: [16838, 23811], A5: [8391, 11906] };
    const MARGIN_PRESETS = {
      normal: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
      narrow: { top: 720, right: 720, bottom: 720, left: 720 },
      wide: { top: 1440, right: 2880, bottom: 1440, left: 2880 },
    };

    const { prefix, body, suffix } = this._body();
    const at = mainSectPr(body);
    if (!at) throw new Error('this document has no section properties to set up');
    let sectPr = at[0];
    if (/^<w:sectPr\b[^>]*\/>$/.test(sectPr)) {
      sectPr = sectPr.replace(/\/>$/, '>') + '</w:sectPr>';
    }

    const setChildAttrs = (tag, changes, { before = null } = {}) => {
      const one = new RegExp('<w:' + tag + '\\b([^>]*?)\\/?>');
      const m = one.exec(sectPr);
      let attrsXml = m ? m[1] : '';
      for (const [name, value] of Object.entries(changes)) {
        const attrRe = new RegExp('\\s*\\b' + name + '="[^"]*"');
        attrsXml = attrsXml.replace(attrRe, '');
        if (value !== null) attrsXml += ' ' + name + '="' + value + '"';
      }
      const element = '<w:' + tag + attrsXml + '/>';
      if (m) { sectPr = sectPr.replace(one, () => element); return; }
      const anchor = before ? new RegExp('<w:' + before + '\\b').exec(sectPr) : null;
      sectPr = anchor
        ? sectPr.slice(0, anchor.index) + element + sectPr.slice(anchor.index)
        : sectPr.replace('</w:sectPr>', () => element + '</w:sectPr>');
    };

    if (orientation !== undefined || size !== undefined) {
      // Current dimensions, normalised to portrait, so size and orientation
      // compose in either order and idempotently.
      const current = parseSection(at[0]);
      const currentTwips = [Math.round(current.widthPx * 15), Math.round(current.heightPx * 15)];
      const portrait = size !== undefined
        ? (PAPER[size] ?? (() => { throw new Error('unknown paper size: ' + size); })())
        : [Math.min(...currentTwips), Math.max(...currentTwips)];
      const landscape = (orientation ?? current.orientation) === 'landscape';
      setChildAttrs('pgSz', {
        'w:w': String(landscape ? portrait[1] : portrait[0]),
        'w:h': String(landscape ? portrait[0] : portrait[1]),
        'w:orient': landscape ? 'landscape' : null,
      }, { before: 'pgMar' });
    }

    if (margins !== undefined) {
      const preset = typeof margins === 'string' ? MARGIN_PRESETS[margins] : margins;
      if (!preset) throw new Error('unknown margin preset: ' + margins);
      const changes = {};
      for (const side of ['top', 'right', 'bottom', 'left']) {
        if (preset[side] !== undefined) changes['w:' + side] = String(Math.max(0, Math.round(preset[side])));
      }
      setChildAttrs('pgMar', changes);
    }

    if (rtl !== undefined) {
      sectPr = sectPr.replace(/<w:bidi\b[^>]*\/>|<w:bidi\b[^>]*>\s*<\/w:bidi>/g, '');
      if (rtl) {
        // Before what the schema puts after it: rtlGutter, docGrid, printerSettings, a recorded change.
        const after = /<w:(?:rtlGutter|docGrid|printerSettings|sectPrChange)\b/.exec(sectPr);
        sectPr = after ? sectPr.slice(0, after.index) + '<w:bidi/>' + sectPr.slice(after.index) : sectPr.replace('</w:sectPr>', () => '<w:bidi/></w:sectPr>');
      }
    }

    if (columns !== undefined) {
      sectPr = sectPr.replace(/<w:cols\b[^>]*\/>|<w:cols\b[^>]*>[\s\S]*?<\/w:cols>/, '');
      const count = columns ? Math.max(1, Math.min(12, Math.round(Number(columns.count) || 1))) : 1;
      if (columns && count > 1) {
        const spaceTwips = Math.max(0, Math.round(Number(columns.spaceTwips ?? 720)));
        const sep = columns.separator ? ' w:sep="1"' : '';
        const widths = Array.isArray(columns.widths) && columns.widths.length === count ? columns.widths : null;
        const xml = widths
          ? '<w:cols w:num="' + count + '" w:space="' + spaceTwips + '"' + sep + ' w:equalWidth="0">' +
            widths.map((w, i) => '<w:col w:w="' + Math.max(1, Math.round(Number(w) || 0)) + '"' + (i < widths.length - 1 ? ' w:space="' + spaceTwips + '"' : '') + '/>').join('') +
            '</w:cols>'
          : '<w:cols w:num="' + count + '" w:space="' + spaceTwips + '"' + sep + '/>';
        // Before the last child the schema puts before `w:cols` (through
        // `w:pgNumType`); failing that, before the first it puts after.
        let before = -1;
        for (const m of sectPr.matchAll(/<w:(?:headerReference|footerReference|footnotePr|endnotePr|type|pgSz|pgMar|paperSrc|pgBorders|lnNumType|pgNumType)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:(?:footnotePr|endnotePr|pgBorders)>)/g)) {
          before = m.index + m[0].length;
        }
        const later = /<w:(?:formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/.exec(sectPr);
        sectPr = before >= 0
          ? sectPr.slice(0, before) + xml + sectPr.slice(before)
          : later
            ? sectPr.slice(0, later.index) + xml + sectPr.slice(later.index)
            : sectPr.replace('</w:sectPr>', () => xml + '</w:sectPr>');
      }
    }

    this.xml = prefix + body.slice(0, at.index) + sectPr + body.slice(at.index + at[0].length) + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Charts and preset shapes in one paragraph — raw. A picture rides
   * `_paragraphImages`; everything else a `w:drawing` can hold that we know
   * how to SHOW comes out here as xml plus its box, for the doc-view backend
   * to turn into paint (this layer stays format-only, so the drawing
   * package's arrow keeps pointing the right way).
   */
  _paragraphRichDrawings(paragraphXml) {
    if (!paragraphXml.includes('<w:drawing')) return [];
    const out = [];
    const rels = new Map(this.pkg.rels(this.mainPart).map((r) => [r.Id, r.Target]));
    for (const m of String(paragraphXml).matchAll(/<w:drawing\b[^>]*>([\s\S]*?)<\/w:drawing>/g)) {
      const inner = m[1];
      if (/<a:blip\b/.test(inner)) continue; // a picture — _paragraphImages has it
      if (/<a:graphicData\b[^>]*wordprocessingGroup/.test(inner)) continue; // a group — _paragraphGroups
      const place = { ...anchorLayout(inner), ...arrangeOf(m[0]) };
      const extent = /<wp:extent\b([^>]*)\/>/.exec(inner);
      const ext = extent ? attrs(extent[1]) : {};
      const widthPx = ext.cx ? Math.round(Number(ext.cx) / 9525) : null;
      const heightPx = ext.cy ? Math.round(Number(ext.cy) / 9525) : null;
      const namePr = /<wp:docPr\b([^>]*)\/?>/.exec(inner);
      const name = namePr ? (attrs(namePr[1])['name'] ?? null) : null;

      const chartRef = /<c:chart\b[^>]*\br:id="([^"]+)"/.exec(inner);
      if (chartRef) {
        const target = rels.get(chartRef[1]);
        const part = target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null;
        if (part && this.pkg.has(part)) {
          out.push({ ...place, kind: 'chart', name, widthPx, heightPx, chartXml: this.pkg.text(part) });
        }
        continue;
      }
      // Ink, as Word keeps it: its InkML read and drawn as the freeform it is.
      const inkRef = /<w14:contentPart\b[^>]*\br:id="([^"]+)"/.exec(inner);
      if (inkRef) {
        const target = rels.get(inkRef[1]);
        const part = target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null;
        const box = /<wp:extent\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(inner);
        const strokes = part && this.pkg.has(part) && box ? inkPaths(this.pkg.text(part), Number(box[1]), Number(box[2])) : [];
        if (strokes.length) out.push({ ...place, kind: 'shape', ink: true, name, widthPx, heightPx, shapeXml: inkShapeXml(strokes, Number(box[1]), Number(box[2])) });
        continue;
      }
      // The fallback a Word without ink is given: the content part above is drawn instead.
      if (inkFallback(paragraphXml, m.index)) continue;
      const wsp = /<wps:wsp\b[\s\S]*?<\/wps:wsp>/.exec(inner);
      // A shape with a text box is a TEXT box — `_paragraphTextBoxes` draws
      // it with its words; painting the frame here too would double it.
      if (wsp && !/<wps:txbx\b/.test(wsp[0])) out.push({ ...place, kind: 'shape', name, widthPx, heightPx, shapeXml: wsp[0] });
    }
    return out;
  }

  /**
   * The text boxes anchored in a paragraph: each one's frame — size, fill,
   * outline, position, wrap, its insets and where its words sit — and its
   * paragraphs, decorated like the body's (style, alignment, indents,
   * shading, runs, pictures).
   *
   * A box the edit space lists (see `editParagraphs`) names its paragraphs'
   * indices in `blocks`: the page draws those, and the caret types in them.
   * `paragraphs` is still read for everyone who draws without an address —
   * the printout, a box the edit space leaves opaque.
   *
   * Only the `mc:Choice` of an AlternateContent is read; the VML fallback
   * repeats the same words for older Words and would show them twice.
   * `base` is the paragraph's offset in the body, which is how a box is
   * matched to its paragraphs in the edit space.
   */
  _paragraphTextBoxes(paragraphXml, base = null) {
    const xml = String(paragraphXml);
    if (!xml.includes('<w:txbxContent')) return [];
    const colours = this.themeColours();
    const fallbacks = [...xml.matchAll(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g)].map((f) => [f.index, f.index + f[0].length]);
    const inFallback = (at) => fallbacks.some(([a, b]) => at >= a && at < b);
    const units = findDrawings(xml).map((d) => ({ start: d.start, xml: d.xml, drawing: true }));
    for (const m of xml.matchAll(/<w:pict\b[^>]*>[\s\S]*?<\/w:pict>/g)) {
      if (!inFallback(m.index) && m[0].includes('<w:txbxContent')) units.push({ start: m.index, xml: m[0], drawing: false });
    }
    units.sort((a, b) => a.start - b.start);
    const out = [];
    for (const unit of units) {
      const inner = unit.xml;
      const open = /<w:txbxContent\b[^>]*>/.exec(inner);
      if (!open) continue;
      const d = unit.drawing ? readDrawing(inner) : null;
      if (d && d.kind === 'group') continue; // `_paragraphGroups` draws a group's boxes
      const close = inner.indexOf('</w:txbxContent>', open.index);
      const content = inner.slice(open.index + open[0].length, close < 0 ? inner.length : close);
      const extent = /<wp:extent\b([^>]*)\/>/.exec(inner);
      const ext = extent ? attrs(extent[1]) : {};
      let widthPx = ext.cx ? Math.round(Number(ext.cx) / 9525) : null;
      let heightPx = ext.cy ? Math.round(Number(ext.cy) / 9525) : null;
      if (widthPx === null) {
        // VML: <v:shape style="width:451.3pt;height:38.4pt">
        const style = /<v:(?:shape|rect)\b[^>]*\bstyle="([^"]*)"/.exec(inner);
        const dim = (name) => { const dm = new RegExp('(?:^|;)\\s*' + name + ':\\s*([\\d.]+)(pt|px|in|cm)?').exec(style?.[1] ?? ''); return dm ? Math.round(Number(dm[1]) * ({ pt: 96 / 72, px: 1, in: 96, cm: 96 / 2.54 })[dm[2] || 'pt']) : null; };
        widthPx = dim('width');
        heightPx = dim('height');
      }
      const namePr = /<wp:docPr\b([^>]*)\/?>/.exec(inner);
      const layout = anchorLayout(inner);
      const hAlign = layout.hAlign ?? null;
      const spPr = /<wps:spPr\b[^>]*>([\s\S]*?)<\/wps:spPr>/.exec(inner)?.[1] ?? '';
      const line = /<a:ln\b[^>]*>([\s\S]*?)<\/a:ln>/.exec(spPr);
      const fill = colourOf(spPr.replace(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/, ''), colours);
      const vmlFill = /<v:(?:shape|rect)\b[^>]*\bfillcolor="([^"]*)"/.exec(inner);
      const paragraphs = this._liteParagraphs(content);
      const body = /<wps:bodyPr\b/.test(inner) ? readBodyPr(inner) : null;
      const look = readShapeLook(inner);
      const at = base != null ? base + unit.start + open.index : null;
      const blocks = at != null ? this._boxIndex?.get(at) ?? null : null;
      out.push({
        ...(d ? { id: d.id, relativeHeight: d.relativeHeight, rot: d.rot, flipH: d.flipH, flipV: d.flipV, hidden: d.hidden } : {}),
        kind: 'textbox',
        name: namePr ? (attrs(namePr[1])['name'] ?? null) : null,
        widthPx, heightPx, hAlign,
        anchored: layout.anchored, wrap: layout.wrap ?? null, wrapSide: layout.wrapSide ?? null,
        dist: layout.dist ?? null, behind: Boolean(layout.behind),
        vRel: layout.vRel ?? null, vOffsetPx: layout.vOffsetPx ?? null, vAlign: layout.vAlign ?? null,
        hRel: layout.hRel ?? null, hOffsetPx: layout.hOffsetPx ?? null,
        fill: fill ?? (vmlFill ? vmlFill[1] : null),
        line: line ? colourOf(line[1], colours) : null,
        ...(line ? { lineWidthPx: Math.round((look.lineWidthPx ?? 1) * 100) / 100 } : {}),
        ...(body ? { insets: body.insets, vAnchor: body.anchor, vert: body.vert, autoFit: body.autoFit, warp: body.warp } : {}),
        ...(blocks && blocks.length ? { blocks } : {}),
        paragraphs,
      });
    }
    return out;
  }

  /**
   * The paragraphs of a fragment that is DISPLAYED, never edited — a text
   * box, a footnote — decorated the way body blocks are (style, alignment,
   * indent, spacing, decor, runs, pictures) but with no index and no
   * address: the caret cannot go there, so nothing here needs to rebuild.
   */
  _liteParagraphs(fragment) {
    const paragraphs = [];
    for (const p of String(fragment).matchAll(/<w:p\b[^>]*\/>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)) {
      const px = p[0];
      const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(px);
      const style = /<w:pStyle\b[^>]*w:val="([^"]*)"/.exec(pPr ? pPr[0] : '');
      const jc = /<w:jc\b[^>]*w:val="([^"]*)"/.exec(pPr ? pPr[0] : '');
      const ind = /<w:ind\b([^>]*?)\/?>/.exec(pPr ? pPr[0] : '');
      const left = ind ? (/\bw:left="(-?\d+)"/.exec(ind[1]) || /\bw:start="(-?\d+)"/.exec(ind[1])) : null;
      paragraphs.push({
        text: textOf(px),
        style: style ? style[1] : null,
        align: jc ? jc[1] : null,
        indentPx: left ? twipsToPx(Number(left[1])) : null,
        spacing: readDirectSpacing(pPr ? pPr[0] : ''),
        decor: readParagraphDecor(pPr ? pPr[0] : ''),
        runs: parseRuns(px),
        images: this._paragraphImages(px),
      });
    }
    return paragraphs;
  }

  /**
   * The document's footnotes and endnotes, by id, each as displayed
   * paragraphs. Word's separator "notes" (type separator/continuationSeparator)
   * are the rule between body and notes, not notes, and are left out. The
   * NUMBERS are not here: a note is numbered by where its reference falls in
   * the body, which is the view's business. Cached — no edit writes the part.
   */
  notes() {
    // Cached against the parts' own text, so an inserted note, an edited
    // one, or an undo that puts a part back is seen the next time.
    const key = ['word/footnotes.xml', 'word/endnotes.xml'].map((p) => (this.pkg.has(p) ? this.pkg.text(p) : '')).join(' ');
    if (this._notes && this._notesKey === key) return this._notes;
    this._notesKey = key;
    const read = (part, tag) => {
      if (!this.pkg.has(part)) return [];
      const xml = this.pkg.text(part);
      const out = [];
      for (const m of xml.matchAll(new RegExp('<w:' + tag + '\\b([^>]*)>([\\s\\S]*?)</w:' + tag + '>', 'g'))) {
        const a = attrs(m[1]);
        if (a['w:type'] && a['w:type'] !== 'normal') continue;
        if (a['w:id'] === undefined) continue;
        out.push({ id: String(a['w:id']), paragraphs: this._liteParagraphs(m[2]) });
      }
      return out;
    };
    this._notes = { footnotes: read('word/footnotes.xml', 'footnote'), endnotes: read('word/endnotes.xml', 'endnote') };
    return this._notes;
  }

  /**
   * Make the notes part real (with Word's two separator entries) and put it
   * on the undo list — BEFORE the edit's snapshot, so undoing the very first
   * footnote restores an empty part rather than leaving an orphaned note.
   */
  registerNoteUndo(kind) {
    const spec = NOTE_PARTS[kind];
    if (!spec) throw new Error('a note is a footnote or an endnote');
    if (!this.pkg.has(spec.part)) {
      this.pkg.addPart(spec.part, emptyNotesXml(kind), spec.ct);
      this._addRel(spec.rel, spec.target);
    }
    this._undoParts.add(spec.part);
    return this;
  }

  /**
   * Add a footnote or endnote — its words, in the part — and return its id.
   * The REFERENCE in the body is the view's to place: it is one run in one
   * paragraph, and the view knows where the caret is. The note's paragraph
   * wears the note style, and its mark is superscript outright, so it reads
   * right even in a file whose stylesheet never heard of footnotes.
   */
  addNote(kind, text) {
    const body = String(text ?? '').trim();
    if (!body) throw new Error('a ' + kind + ' needs some words');
    this.registerNoteUndo(kind);
    const spec = NOTE_PARTS[kind];
    const xml = this.pkg.text(spec.part);
    let id = 0;
    for (const m of xml.matchAll(new RegExp('<w:' + kind + '\\b[^>]*\\bw:id="(-?\\d+)"', 'g'))) id = Math.max(id, Number(m[1]));
    id += 1;
    const entry = '<w:' + kind + ' w:id="' + id + '"><w:p><w:pPr><w:pStyle w:val="' + spec.textStyle + '"/></w:pPr>'
      + '<w:r><w:rPr><w:rStyle w:val="' + spec.refStyle + '"/><w:vertAlign w:val="superscript"/></w:rPr><w:' + kind + 'Ref/></w:r>'
      + renderRun(null, ' ' + body) + '</w:p></w:' + kind + '>';
    this.pkg.write_(spec.part, xml.replace('</w:' + kind + 's>', () => entry + '</w:' + kind + 's>'));
    this.dirty = true;
    return String(id);
  }

  /**
   * Replace a note's words. The first paragraph keeps its properties and its
   * mark; everything after the mark is the new text, as one plain run.
   */
  setNoteText(kind, id, text) {
    const body = String(text ?? '').trim();
    if (!body) throw new Error('a ' + kind + ' needs some words');
    this.registerNoteUndo(kind);
    const spec = NOTE_PARTS[kind];
    const xml = this.pkg.text(spec.part);
    const m = new RegExp('(<w:' + kind + '\\b[^>]*\\bw:id="' + String(id).replace(/[^-\d]/g, '') + '"[^>]*>)([\\s\\S]*?)(</w:' + kind + '>)').exec(xml);
    if (!m) throw new Error('no ' + kind + ' with id ' + id);
    const firstP = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/.exec(m[2]);
    const pPr = (firstP && /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>/.exec(firstP[1])?.[0]) || '<w:pPr><w:pStyle w:val="' + spec.textStyle + '"/></w:pPr>';
    const mark = (firstP && new RegExp('<w:r\\b[^>]*>(?:(?!</w:r>)[\\s\\S])*?<w:' + kind + 'Ref\\b[^>]*/>[\\s\\S]*?</w:r>').exec(firstP[1])?.[0])
      || '<w:r><w:rPr><w:rStyle w:val="' + spec.refStyle + '"/><w:vertAlign w:val="superscript"/></w:rPr><w:' + kind + 'Ref/></w:r>';
    const rebuilt = m[1] + '<w:p>' + pPr + mark + renderRun(null, ' ' + body) + '</w:p>' + m[3];
    this.pkg.write_(spec.part, xml.replace(m[0], () => rebuilt));
    this.dirty = true;
    return this;
  }

  /**
   * The theme's colour scheme — accent1 and friends — resolved to hex, for a
   * shape fill named by scheme slot. Cached like the fonts.
   */
  themeColours() {
    if (this._themeColours) return this._themeColours;
    const part = this.pkg.partNames().find((n) => /^word\/theme\/theme\d*\.xml$/.test(n));
    this._themeColours = readThemeColours(part ? this.pkg.text(part) : null);
    return this._themeColours;
  }

  /**
   * Insert a chart AFTER a table, drawn from that table's figures — the data
   * lives in the chart part itself (`literal` caches), because a document
   * has no workbook to reference. The part, its content type, its
   * relationship and the inline drawing all wire here.
   */
  insertChartAfterTable(tableStart, { kind = 'column', title = null, categories = [], series = [], widthPx = 480, heightPx = 288 } = {}) {
    if (!['column', 'bar', 'line', 'area', 'pie', 'doughnut'].includes(kind)) throw new Error('unknown chart kind: ' + kind);
    if (!series.length || !series.some((s) => (s.values ?? []).some((v) => Number.isFinite(v)))) {
      throw new Error('a chart needs at least one numeric series');
    }
    const parts = this._tableParts(tableStart);

    let n = 1;
    while (this.pkg.has('word/charts/rutba-chart' + n + '.xml')) n += 1;
    const partName = 'word/charts/rutba-chart' + n + '.xml';
    this.pkg.addPart(partName, chartPartXml({
      kind, literal: true, title: title || undefined,
      categories: { values: categories },
      series: series.map((s) => ({ name: s.name, values: s.values })),
    }), CHART_CT);
    const rId = this._addRel(CHART_REL_TYPE, 'charts/rutba-chart' + n + '.xml');

    const cx = Math.max(1, Math.round(widthPx)) * 9525;
    const cy = Math.max(1, Math.round(heightPx)) * 9525;
    const id = this._nextDrawingId();
    const drawing =
      '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + id + '" name="' + esc(String(title ?? 'Chart')) + '"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="' + rId + '"/>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing>';
    this._spliceBody(parts.end, parts.end, '<w:p><w:r>' + drawing + '</w:r></w:p>');
    return this;
  }

  /**
   * Insert a preset shape as its own paragraph — the same honest placement
   * pictures take. Word draws the real `prstGeom`; our painter draws the
   * same preset through the drawing commons, so the two agree on what was
   * asked for even where they rasterise differently.
   */
  insertShapeParagraph(index, { preset, widthPx = 160, heightPx = 100, fill = '1F5F8B', outline = null } = {}) {
    const PRESETS = [
      'rect', 'roundRect', 'ellipse', 'triangle', 'diamond',
      'rightArrow', 'leftArrow', 'upArrow', 'downArrow',
      'pentagon', 'hexagon', 'star5', 'plus', 'chevron', 'parallelogram', 'trapezoid', 'line',
    ];
    if (!PRESETS.includes(preset)) throw new Error('unknown shape preset: ' + preset);
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const hex = (v) => {
      const h = String(v).replace(/^#/, '').toUpperCase();
      if (!/^[0-9A-F]{6}$/.test(h)) throw new Error('a shape colour must be #RRGGBB: ' + v);
      return h;
    };

    const cx = Math.max(1, Math.round(widthPx)) * 9525;
    const cy = Math.max(1, Math.round(heightPx)) * 9525;
    const id = this._nextDrawingId();
    const fillXml = fill == null
      ? '<a:noFill/>'
      : '<a:solidFill><a:srgbClr val="' + hex(fill) + '"/></a:solidFill>';
    const lineXml = outline == null
      ? (preset === 'line' ? '<a:ln w="19050"><a:solidFill><a:srgbClr val="' + hex(fill ?? '1F5F8B') + '"/></a:solidFill></a:ln>' : '')
      : '<a:ln w="9525"><a:solidFill><a:srgbClr val="' + hex(outline) + '"/></a:solidFill></a:ln>';
    const drawing =
      '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + id + '" name="' + esc(preset) + '"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:cNvSpPr/>' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="' + preset + '"><a:avLst/></a:prstGeom>' +
      (preset === 'line' ? '<a:noFill/>' : fillXml) +
      lineXml +
      '</wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing>';
    this._spliceBody(p.end, p.end, '<w:p><w:r>' + drawing + '</w:r></w:p>');
    return this;
  }

  /* ── what a paste brings into the package (office-formats/html-paste.js) ── */

  /** A picture's bytes made a part of the package, and the id of the relationship to it. `ext` is for a kind only a copy between documents brings. */
  addPicture(bytes, contentType, ext = IMAGE_EXTENSIONS[contentType]) {
    if (!ext) throw new Error('unsupported image type: ' + contentType + ' (png, jpeg, gif, bmp or webp)');
    let n = 1;
    while (this.pkg.has('word/media/rutba' + n + '.' + ext)) n += 1;
    this.pkg.addPart('word/media/rutba' + n + '.' + ext, bytes, contentType);
    return this._addRel(IMAGE_REL_TYPE, 'media/rutba' + n + '.' + ext);
  }

  /** A link token (see `makeLink`) for each address, all written at once: address → token. */
  addLinks(urls) {
    const out = new Map();
    const rels = [];
    let next = 0;
    for (const url of new Set([...urls].map(String))) {
      if (!next) {
        const token = this.makeLink(url);
        out.set(url, token);
        next = Number(/r:id="rId(\d+)"/.exec(token)[1]) + 1;
        continue;
      }
      if (!/^(https?:\/\/|mailto:)/i.test(url)) throw new Error('a link must start http://, https:// or mailto:, not ' + url);
      const id = 'rId' + next++;
      rels.push('<Relationship Id="' + id + '" Type="' + HYPERLINK_REL_TYPE + '" Target="' + esc(url) + '" TargetMode="External"/>');
      out.set(url, ' r:id="' + id + '" w:history="1"');
    }
    if (rels.length) {
      const relsPath = OoxmlPackage.relsPathFor(this.mainPart);
      this.pkg.write_(relsPath, this.pkg.text(relsPath).replace('</Relationships>', () => rels.join('') + '</Relationships>'));
    }
    // A minimal document may not have declared the prefix the links are written with.
    const open = /<w:document\b[^>]*>/.exec(this.xml);
    if (out.size && open && !/\bxmlns:r=/.test(open[0])) {
      this.xml = this.xml.slice(0, open.index) + open[0].replace(/^<w:document\b/, () => '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"') + this.xml.slice(open.index + open[0].length);
      this.dirty = true;
    }
    return out;
  }

  /**
   * List definitions put in beside the document's own. `write` is given the
   * first abstract list and the first list number that are free, and returns
   * the xml of its `{ abstracts, nums }`.
   */
  addNumbering(write) {
    const part = 'word/numbering.xml';
    const has = this.pkg.has(part);
    const xml = has ? this.pkg.text(part) : null;
    const found = this._classifyNumbering(xml);
    const { abstracts, nums } = write({ abstract: found.maxAbstract + 1, num: found.maxNum + 1 });
    if (has) this.pkg.write_(part, this._spliceNumbering(xml, abstracts, nums));
    else {
      this.pkg.addPart(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<w:numbering xmlns:w="' + WORD_NS + '">' + abstracts + nums + '</w:numbering>', NUMBERING_CT);
    }
    this._ensureNumberingRel();
    return this;
  }

  /**
   * The id of this document's own style for a heading of level `n`, whatever
   * its language calls the id. One the document has not got is added as Word
   * adds a built-in style the first time it is used: the standard one, or
   * `fallback` for a level the standard catalogue leaves out.
   */
  headingStyleId(n, fallback) {
    this.ensureParagraphStyles();
    const styles = this.paragraphStyles();
    const own = Object.keys(styles).find((id) => String(styles[id]?.name ?? '').toLowerCase() === 'heading ' + n);
    if (own) return own;
    const id = 'Heading' + n;
    const part = 'word/styles.xml';
    const xml = this.pkg.text(part);
    if (!styleElementOf(xml, id)) {
      const style = styleElementOf(STANDARD_STYLES_XML, id)?.[0] ?? fallback;
      this.pkg.write_(part, xml.replace('</w:styles>', () => style + '</w:styles>'));
    }
    return id;
  }

  /** The room a page leaves for its text: { width, height } in twips. */
  textRoom() {
    const { body } = this._body();
    const sectPr = mainSectPr(body)?.[0] ?? null;
    const sz = sectPr ? attrs(firstElement(sectPr, 'w:pgSz') ?? '') : {};
    const mar = sectPr ? attrs(firstElement(sectPr, 'w:pgMar') ?? '') : {};
    const at = (name) => Math.abs(Number(mar['w:' + name] ?? 1440)) || 0;
    return { width: this._contentWidthTwips(), height: Math.max(1440, (Number(sz['w:h']) || 16838) - at('top') - at('bottom')) };
  }

  /**
   * Whole paragraphs and tables given as their XML, put in after paragraph
   * `index`, before it, or in its place. Returns how many more paragraphs
   * there are for it, the ones in table cells among them.
   */
  insertBlocksXml(index, xml, { before = false, replace = false } = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const was = this.editParagraphs().length;
    this._spliceBody(before || replace ? p.start : p.end, replace ? p.end : before ? p.start : p.end, xml);
    return this.editParagraphs().length - was;
  }

  /** The next free `wp:docPr` id — Word wants them unique within the document. */
  _nextDrawingId() {
    let max = 0;
    for (const m of this.xml.matchAll(/<(?:wp:docPr|wps:cNvPr|pic:cNvPr|wpg:cNvPr)\b[^>]*\bid="(\d+)"/g)) {
      max = Math.max(max, Number(m[1]));
    }
    return max + 1;
  }

  /* ── floating drawings: text boxes, Arrange, groups ─────────────────────── */

  /**
   * Declare on `<w:document>` the namespaces a floating drawing writes —
   * markup compatibility, the drawing canvases, DrawingML, VML — each only
   * if it is missing, the way Word declares all of them on every document.
   */
  ensureDrawingNamespaces() {
    const open = /<w:document\b[^>]*>/.exec(this.xml);
    if (!open) return false;
    let tag = open[0];
    // Ink's content part is Word 2010's (w14), named in a choice that requires wpi.
    for (const [prefix, uri] of Object.entries({ ...DRAWING_NS, w14: W14_NS, wpi: WPI_NS })) {
      if (!new RegExp('\\sxmlns:' + prefix + '=').test(tag)) tag = tag.replace(/^<w:document\b/, () => '<w:document xmlns:' + prefix + '="' + uri + '"');
    }
    if (tag === open[0]) return false;
    this.xml = this.xml.slice(0, open.index) + tag + this.xml.slice(open.index + open[0].length);
    this.dirty = true;
    return true;
  }

  /**
   * Every drawing on the page, in document order — what the Selection Pane
   * lists and the Arrange commands act on: its id and name, what it is, the
   * paragraph that holds it, whether it floats and how, its place in the
   * z-order, its size and its turn, and a text box's first words.
   */
  drawings() {
    const { body } = this._body();
    if (!body.includes('<w:drawing')) return [];
    const paras = this.editParagraphs().filter((p) => !p.box);
    const out = [];
    let k = 0;
    for (const d of findDrawings(body)) {
      while (k < paras.length && paras[k].end <= d.start) k += 1;
      // The innermost paragraph holding it: body paragraphs and cell
      // paragraphs are listed in document order and never overlap.
      let block = -1;
      for (let i = k; i < paras.length && paras[i].start <= d.start; i++) {
        if (d.end <= paras[i].end) { block = paras[i].index; break; }
      }
      const info = readDrawing(d.xml);
      const layout = anchorLayout(d.xml);
      const words = info.kind === 'textbox' ? textOf((/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/.exec(d.xml) || [])[1] || '') : null;
      out.push({
        ...info, ...layout, block,
        ...(info.kind === 'group' ? { members: groupMembers(d.xml).members.map((m) => ({ id: m.id, name: m.name, kind: m.kind })) } : {}),
        ...(words != null ? { text: words.slice(0, 120) } : {}),
      });
    }
    return out;
  }

  /** One drawing's span in the body, by its id — or a sentence saying there is none. */
  _drawingById(id) {
    const { body } = this._body();
    const hit = findDrawings(body).find((d) => d.id === Number(id));
    if (!hit) throw new Error('there is no drawing ' + id + ' in this document');
    return hit;
  }

  /** The highest place in the z-order a drawing holds now. */
  _topZ() {
    let top = Z_BASE;
    for (const m of this.xml.matchAll(/<wp:anchor\b[^>]*\brelativeHeight="(\d+)"/g)) top = Math.max(top, Number(m[1]));
    return top;
  }

  /**
   * Rewrite one drawing through `fn(xml, info)`; a text box's VML twin is
   * written again from what the box has become.
   */
  _rewriteDrawing(id, fn) {
    const d = this._drawingById(id);
    const next = fn(d.xml, readDrawing(d.xml));
    if (next === d.xml) return this;
    const { prefix, body, suffix } = this._body();
    let out = body.slice(0, d.start) + next + body.slice(d.end);
    if (d.alternate) {
      const unitEnd = d.unitEnd + (next.length - d.xml.length);
      const unit = out.slice(d.unitStart, unitEnd);
      const fb = /<mc:Fallback\b[^>]*>[\s\S]*<\/mc:Fallback>/.exec(unit);
      if (fb && fb[0].includes('<w:txbxContent') && /<wps:txbx\b/.test(next)) {
        let twin = null;
        try { twin = fallbackFor(next, this.themeColours()); } catch { twin = null; }
        if (twin) out = out.slice(0, d.unitStart) + unit.slice(0, fb.index) + '<mc:Fallback>' + twin + '</mc:Fallback>' + unit.slice(fb.index + fb[0].length) + out.slice(unitEnd);
      }
    }
    this.xml = prefix + out + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Change one drawing the way Word's Arrange and Format commands do, each
   * only if it is given:
   *   wrap        'inline' | 'square' | 'tight' | 'through' | 'topAndBottom' |
   *               'behind' | 'front' — In Line with Text through In Front of Text
   *   side        which side the words take: bothSides, left, right, largest
   *   h, v        { rel, align } or { rel, offsetPx } — Position and Align
   *   widthPx, heightPx   the size
   *   relativeHeight      a place in the z-order
   *   rot, flipH, flipV   Rotate
   *   name, hidden        the Selection Pane's name and eye
   *   fill, line          a shape's fill ('#RRGGBB' or null) and outline
   *                       ({ colour, widthPx } or null)
   *   insets, vAnchor, vert, autoFit   a text box's margins, vertical
   *                       alignment, text direction and "resize to fit text"
   *   warp                WordArt's Transform: a preset ('textArchUp'…) the
   *                       box's words are laid along, or null for straight
   */
  updateDrawing(id, patch = {}) {
    return this._rewriteDrawing(id, (xml, info) => {
      let out = xml;
      if (patch.wrap !== undefined) {
        if (patch.wrap === 'inline') {
          if (info.anchored) out = toInline(out);
        } else {
          const behind = patch.wrap === 'behind';
          const wrap = patch.wrap === 'behind' || patch.wrap === 'front' ? 'none' : patch.wrap;
          if (!['square', 'tight', 'through', 'topAndBottom', 'none'].includes(wrap)) throw new Error('unknown wrap: ' + patch.wrap);
          const side = patch.side || (/<wp:wrap(?:Square|Tight|Through)\b[^>]*\bwrapText="([^"]*)"/.exec(out)?.[1]) || 'bothSides';
          if (!info.anchored) {
            out = toAnchor(out, {
              wrap, side, behind, relativeHeight: this._topZ() + Z_STEP,
              h: patch.h || { rel: 'column', offsetPx: 0 }, v: patch.v || { rel: 'paragraph', offsetPx: 0 },
            });
          } else {
            out = withWrap(out, wrap, side);
            out = withAnchorAttrs(out, { behindDoc: behind ? '1' : '0' });
          }
        }
      }
      const anchored = /<wp:anchor\b/.test(out);
      if (anchored && patch.h) out = withPosition(out, 'H', patch.h);
      if (anchored && patch.v) out = withPosition(out, 'V', patch.v);
      if (anchored && patch.relativeHeight != null) out = withAnchorAttrs(out, { relativeHeight: String(Math.max(0, Math.round(patch.relativeHeight))) });
      if (patch.widthPx != null || patch.heightPx != null) {
        const w = patch.widthPx ?? info.widthPx ?? 96;
        const h = patch.heightPx ?? info.heightPx ?? 96;
        if (!(w > 0) || !(h > 0)) throw new Error('a drawing needs a positive width and height');
        out = withExtent(out, w, h);
      }
      if (patch.rot !== undefined || patch.flipH !== undefined || patch.flipV !== undefined) {
        out = withTransform(out, { rot: patch.rot, flipH: patch.flipH, flipV: patch.flipV });
      }
      if (patch.name !== undefined || patch.hidden !== undefined) out = withDocPr(out, { name: patch.name, hidden: patch.hidden });
      if (patch.fill !== undefined) out = withShapeFill(out, patch.fill == null ? null : patch.fill);
      if (patch.line !== undefined) out = withShapeLine(out, patch.line == null ? { none: true } : patch.line);
      if (patch.insets !== undefined || patch.vAnchor !== undefined || patch.vert !== undefined || patch.autoFit !== undefined || patch.warp !== undefined) {
        if (patch.warp !== undefined && info.kind !== 'textbox') throw new Error('Only a text box has words to transform.');
        out = withBodyPr(out, { insets: patch.insets, anchor: patch.vAnchor, vert: patch.vert, autoFit: patch.autoFit, warp: patch.warp });
      }
      return out;
    });
  }

  /**
   * Bring Forward, Send Backward, Bring to Front, Send to Back — the
   * floating drawings' order, which Word keeps in each anchor's
   * `relativeHeight`: the chosen ones move, the others keep their order,
   * and only the drawings whose place changed are rewritten.
   */
  orderDrawings(ids, how) {
    const chosen = new Set((Array.isArray(ids) ? ids : [ids]).map(Number));
    const floating = this.drawings().filter((d) => d.anchored);
    if (!floating.some((d) => chosen.has(d.id))) throw new Error('Bring Forward and Send Backward move floating drawings — choose a wrap other than In Line with Text first.');
    const order = floating
      .map((d, i) => ({ id: d.id, z: d.relativeHeight ?? Z_BASE, i }))
      .sort((a, b) => a.z - b.z || a.i - b.i);
    const list = order.map((d) => d.id);
    let next;
    if (how === 'front') next = [...list.filter((id) => !chosen.has(id)), ...list.filter((id) => chosen.has(id))];
    else if (how === 'back') next = [...list.filter((id) => chosen.has(id)), ...list.filter((id) => !chosen.has(id))];
    else if (how === 'forward' || how === 'backward') {
      next = list.slice();
      const up = how === 'forward';
      const idx = next.map((id, i) => (chosen.has(id) ? i : -1)).filter((i) => i >= 0);
      for (const i of up ? idx.reverse() : idx) {
        let j = i;
        // Past the next one that is not chosen, as Word steps one place.
        const k = up ? j + 1 : j - 1;
        if (k < 0 || k >= next.length || chosen.has(next[k])) continue;
        [next[j], next[k]] = [next[k], next[j]];
        j = k;
      }
    } else throw new Error('unknown order: ' + how);
    // Heights as Word spaces them, rewritten only where they changed.
    const current = new Map(order.map((d) => [d.id, d.z]));
    next.forEach((id, i) => {
      const z = Z_BASE + (i + 1) * Z_STEP;
      if (current.get(id) !== z) this.updateDrawing(id, { relativeHeight: z });
    });
    return this;
  }

  /**
   * A drawing's run moved to another paragraph — its anchor, which Word
   * moves with a floating drawing dragged down the page. The drawing lands
   * at the paragraph's start; a run that held nothing else goes with it.
   */
  moveDrawing(id, toIndex) {
    const d = this._drawingById(id);
    const target = this.editParagraph(toIndex);
    if (!target) throw new Error('no paragraph at index ' + toIndex);
    if (target.box) throw new Error('a drawing cannot be anchored inside a text box');
    if (target.start <= d.start && d.end <= target.end) return this;
    const { prefix, body, suffix } = this._body();
    const unit = body.slice(d.unitStart, d.unitEnd);
    const run = d.runStart >= 0 ? body.slice(d.runStart, d.runEnd) : null;
    const rest = run ? run.slice(0, d.unitStart - d.runStart) + run.slice(d.unitEnd - d.runStart) : '';
    const bare = !run || /^<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*\/>|<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>)?\s*<\/w:r>$/.test(rest);
    const [cutFrom, cutTo] = run && bare ? [d.runStart, d.runEnd] : [d.unitStart, d.unitEnd];
    const moved = '<w:r>' + unit + '</w:r>';
    const openTag = /<w:p\b[^>]*?>/.exec(target.xml)[0];
    const pPr = /^<w:p\b[^>]*?>\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/.exec(target.xml);
    let at = target.start + (pPr ? pPr[0].length : openTag.length);
    let out;
    if (target.xml.endsWith('/>') && /^<w:p\b[^>]*\/>$/.test(target.xml)) {
      // An empty paragraph written short: open it to take the run.
      const opened = target.xml.replace(/\/>$/, '>') + moved + '</w:p>';
      out = cutFrom < target.start
        ? body.slice(0, cutFrom) + body.slice(cutTo, target.start) + opened + body.slice(target.end)
        : body.slice(0, target.start) + opened + body.slice(target.end, cutFrom) + body.slice(cutTo);
    } else if (at <= cutFrom) {
      out = body.slice(0, at) + moved + body.slice(at, cutFrom) + body.slice(cutTo);
    } else {
      out = body.slice(0, cutFrom) + body.slice(cutTo, at) + moved + body.slice(at);
    }
    this.xml = prefix + out + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * A drawing taken out of the document — its run, when the run held
   * nothing else. The paragraph stays, unless `emptyParagraph` asks for a
   * drawing in the line to go as a picture does: with the paragraph it
   * leaves holding nothing, when that is neither the body's last nor a
   * table cell's.
   */
  removeDrawing(id, { emptyParagraph = false } = {}) {
    const d = this._drawingById(id);
    const { prefix, body, suffix } = this._body();
    const run = d.runStart >= 0 ? body.slice(d.runStart, d.runEnd) : null;
    const rest = run ? run.slice(0, d.unitStart - d.runStart) + run.slice(d.unitEnd - d.runStart) : '';
    const bare = !run || /^<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*\/>|<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>)?\s*<\/w:r>$/.test(rest);
    let [from, to] = run && bare ? [d.runStart, d.runEnd] : [d.unitStart, d.unitEnd];
    if (emptyParagraph) {
      const open = Math.max(body.lastIndexOf('<w:p>', from), body.lastIndexOf('<w:p ', from));
      const close = body.indexOf('</w:p>', to);
      const inCell = (body.slice(0, open).match(/<w:tc\b/g) || []).length > (body.slice(0, open).match(/<\/w:tc>/g) || []).length;
      const left = open >= 0 && close >= 0 ? body.slice(open, from) + body.slice(to, close) : null;
      const empty = left != null && !/<w:r\b|<w:hyperlink\b|<m:oMath/.test(left.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, ''));
      const paragraphs = (body.match(/<w:p[ >]/g) || []).length;
      if (empty && !inCell && paragraphs > 1) [from, to] = [open, close + '</w:p>'.length];
    }
    this.xml = prefix + body.slice(0, from) + body.slice(to) + suffix;
    this.dirty = true;
    return this;
  }

  /**
   * Insert → Text Box: a floating text box, written as Word 2010 and later
   * write one (see drawings.js `textBoxRun`), anchored at the start of
   * paragraph `index`. `paragraphs` are its words: `{ text, bold, italic,
   * sizePt, colour, align, font }` each. Answers the new box's id.
   */
  insertTextBox(index, spec = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (p.box) throw new Error('a text box cannot go inside another text box');
    if (p.container) throw new Error('A text box goes beside the words, not in a table cell — move the caret out of the table first.');
    if (p.structural) throw new Error('A text box cannot be anchored in this paragraph — it is part of a field or a content control.');
    this.ensureDrawingNamespaces();
    const id = this._nextDrawingId();
    const words = (spec.paragraphs && spec.paragraphs.length ? spec.paragraphs : [{ text: '' }]).map((w) => {
      const rPr = [
        w.font ? '<w:rFonts w:ascii="' + esc(w.font) + '" w:hAnsi="' + esc(w.font) + '"/>' : '',
        w.bold ? '<w:b/>' : '', w.italic ? '<w:i/>' : '',
        w.colour ? '<w:color w:val="' + String(w.colour).replace('#', '').toUpperCase() + '"/>' : '',
        w.sizePt ? '<w:sz w:val="' + Math.round(w.sizePt * 2) + '"/><w:szCs w:val="' + Math.round(w.sizePt * 2) + '"/>' : '',
      ].join('');
      const pPr = [
        w.style ? '<w:pStyle w:val="' + esc(w.style) + '"/>' : '',
        '<w:spacing w:after="' + (w.afterTwips ?? 0) + '" w:line="' + (w.lineTwips ?? 240) + '" w:lineRule="auto"/>',
        w.align ? '<w:jc w:val="' + (w.align === 'justify' ? 'both' : w.align) + '"/>' : '',
      ].join('');
      const run = w.text ? '<w:r>' + (rPr ? '<w:rPr>' + rPr + '</w:rPr>' : '') + '<w:t xml:space="preserve">' + esc(w.text) + '</w:t></w:r>' : '';
      return '<w:p><w:pPr>' + pPr + (rPr ? '<w:rPr>' + rPr + '</w:rPr>' : '') + '</w:pPr>' + run + '</w:p>';
    }).join('');
    const run = textBoxRun({
      id,
      name: spec.name || 'Text Box ' + id,
      widthPx: spec.widthPx ?? 240, heightPx: spec.heightPx ?? 96,
      h: spec.h || { rel: 'column', offsetPx: 0 }, v: spec.v || { rel: 'paragraph', offsetPx: 0 },
      wrap: spec.wrap || 'square', behind: Boolean(spec.behind),
      relativeHeight: this._topZ() + Z_STEP,
      fill: spec.fill === undefined ? 'FFFFFF' : spec.fill == null ? null : String(spec.fill).replace('#', ''),
      line: spec.line === undefined ? '000000' : spec.line == null ? null : String(spec.line).replace('#', ''),
      lineWidthPx: spec.lineWidthPx ?? 1,
      insets: spec.insets || { l: 9.6, t: 4.8, r: 9.6, b: 4.8 },
      anchor: spec.vAnchor || 'top', vert: spec.vert || 'horz', autoFit: Boolean(spec.autoFit),
      paragraphs: words,
    });
    const fresh = this.editParagraph(index);
    const openTag = /<w:p\b[^>]*?>/.exec(fresh.xml)[0];
    if (/^<w:p\b[^>]*\/>$/.test(fresh.xml)) {
      this._spliceBody(fresh.start, fresh.end, fresh.xml.replace(/\/>$/, '>') + run + '</w:p>');
    } else {
      const lead = /^<w:p\b[^>]*?>\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/.exec(fresh.xml);
      const at = fresh.start + (lead ? lead[0].length : openTag.length);
      this._spliceBody(at, at, run);
    }
    return id;
  }

  /**
   * Draw → Pen and Highlighter: each stroke a freeform floating in front of
   * the words where it was drawn on its page — `points` in px from the
   * page's top-left corner — named "Ink N", anchored in paragraph `index`
   * (one on that page). A smooth path through the points, boxed to hold the
   * stroke's width. Answers the strokes' drawing ids.
   */
  insertInk(index, strokes = []) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (p.box || p.container || p.structural) throw new Error('Ink is anchored in a paragraph of the body.');
    this.ensureDrawingNamespaces();
    const EMU = 9525;
    const taken = new Set([...this.xml.matchAll(/<wp:docPr\b[^>]*\bname="Ink (\d+)"/g)].map((m) => Number(m[1])));
    let n = 1;
    let id = this._nextDrawingId();
    let z = this._topZ();
    const ids = [];
    let runs = '';
    for (const s of strokes) {
      const pts = (s.points || []).map(([x, y]) => [Number(x) || 0, Number(y) || 0]);
      if (!pts.length) continue;
      if (pts.length === 1) pts.push([pts[0][0] + 0.5, pts[0][1]]);
      const pad = Math.max(0.25, Number(s.width) || 1) * (96 / 72) / 2 + 1;
      const xs = pts.map((q) => q[0]);
      const ys = pts.map((q) => q[1]);
      const box = { x: Math.min(...xs) - pad, y: Math.min(...ys) - pad };
      box.w = Math.max(1, Math.max(...xs) + pad - box.x);
      box.h = Math.max(1, Math.max(...ys) + pad - box.y);
      const at = (q) => '<a:pt x="' + Math.round((q[0] - box.x) * EMU) + '" y="' + Math.round((q[1] - box.y) * EMU) + '"/>';
      let path = '<a:moveTo>' + at(pts[0]) + '</a:moveTo>';
      for (let i = 1; i < pts.length - 1; i++) path += '<a:quadBezTo>' + at(pts[i]) + at([(pts[i][0] + pts[i + 1][0]) / 2, (pts[i][1] + pts[i + 1][1]) / 2]) + '</a:quadBezTo>';
      path += '<a:lnTo>' + at(pts[pts.length - 1]) + '</a:lnTo>';
      while (taken.has(n)) n += 1;
      taken.add(n);
      z += Z_STEP;
      // The stroke as Word keeps ink: an InkML part, its points where they are on the page.
      let k = 1;
      while (this.pkg.has('word/ink/ink' + k + '.xml')) k += 1;
      this.pkg.addPart('word/ink/ink' + k + '.xml', inkmlXml([{ ...s, points: pts, highlighter: s.cap === 'sq' }]), INK_CT);
      this.willEditPart(OoxmlPackage.relsPathFor(this.mainPart));
      const inkRel = this._addRel(INK_REL, 'ink/ink' + k + '.xml');
      runs += floatingShapeRun({
        ink: { rId: inkRel },
        id, name: 'Ink ' + n, widthPx: box.w, heightPx: box.h,
        h: { rel: 'page', offsetPx: box.x }, v: { rel: 'page', offsetPx: box.y },
        relativeHeight: z, path,
        line: { colour: s.color || '#000000', widthPx: Math.max(0.25, Number(s.width) || 1) * (96 / 72), alpha: s.alpha, cap: s.cap === 'sq' ? 'sq' : 'rnd' },
      });
      ids.push(id);
      id += 1;
    }
    if (runs) this._putRunsInParagraph(index, runs);
    return ids;
  }

  /** Ink to Shape: a rectangle, oval or triangle floating where it was drawn on its page (px), outlined in the pen's colour. */
  insertFloatingShape(index, { preset = 'rect', x = 0, y = 0, width = 100, height = 60, colour = '#000000', widthPt = 1 } = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    this.ensureDrawingNamespaces();
    const id = this._nextDrawingId();
    this._putRunsInParagraph(index, floatingShapeRun({
      id, name: 'Shape ' + id, widthPx: Math.max(1, width), heightPx: Math.max(1, height),
      h: { rel: 'page', offsetPx: x }, v: { rel: 'page', offsetPx: y },
      relativeHeight: this._topZ() + Z_STEP, preset,
      line: { colour, widthPx: Math.max(0.25, Number(widthPt) || 1) * (96 / 72) },
    }));
    return id;
  }

  /**
   * Insert → SmartArt: a diagram as one Word group of shapes, in a
   * paragraph of its own after paragraph `index` — wrapped top and bottom,
   * centred on the column — named `name` and its id, as "Basic Process 12".
   * `shapes` are the layout's (px, from the group's top-left corner, in
   * drawing order): a node a filled preset holding its words, an arrow
   * filled, a ring or a line edged. Word opens it as a group, every word
   * editable; it is not a SmartArt part. Answers the group's id.
   */
  insertDiagram(index, { name = 'Diagram', shapes = [] } = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (p.box || p.container || p.structural) throw new Error('A diagram goes in the body, after a paragraph of its own — move the caret out of the box or the table first.');
    if (!shapes.length) throw new Error('a diagram needs at least one shape');
    this.ensureDrawingNamespaces();
    // The group's box is the shapes' own: a layout centred in a taller box leaves no band above it.
    const x0 = Math.min(...shapes.map((s) => s.x));
    const y0 = Math.min(...shapes.map((s) => s.y));
    shapes = shapes.map((s) => ({ ...s, x: s.x - x0, y: s.y - y0 }));
    const w = Math.max(1, ...shapes.map((s) => s.x + s.w));
    const h = Math.max(1, ...shapes.map((s) => s.y + s.h));
    const id = this._nextDrawingId();
    const names = { roundRect: 'Rectangle: Rounded Corners', rect: 'Rectangle', ellipse: 'Oval', chevron: 'Arrow: Chevron', rightArrow: 'Arrow: Right', line: 'Straight Connector' };
    const members = shapes.map((s, i) => diagramMemberXml({
      id: id + 1 + i, name: (names[s.preset] || 'Shape') + ' ' + (id + 1 + i),
      preset: s.preset, x: s.x, y: s.y, w: s.w, h: s.h,
      fill: s.fill || null, line: s.line || null, lineWidthPx: (s.lineWidth ?? 1) * (96 / 72), text: s.text || '', sizePt: s.size || 18,
    }));
    const cx = Math.round(w * EMU_PER_PX);
    const cy = Math.round(h * EMU_PER_PX);
    const drawing = anchorXml({
      open: '<w:drawing>',
      extent: '<wp:extent cx="' + cx + '" cy="' + cy + '"/>',
      effectExtent: '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
      docPr: '<wp:docPr id="' + id + '" name="' + esc(name + ' ' + id) + '"/>',
      frame: '<wp:cNvGraphicFramePr/>',
      graphic: groupGraphic(members, { cx, cy }),
    }, { wrap: 'topAndBottom', relativeHeight: this._topZ() + Z_STEP, h: { rel: 'column', align: 'center' }, v: { rel: 'paragraph', offsetPx: 0 }, dist: { t: 0, b: 0, l: 114300, r: 114300 } });
    this._spliceBody(p.end, p.end, '<w:p><w:pPr><w:spacing w:after="160"/></w:pPr><w:r>' + drawing + '</w:r></w:p>');
    return id;
  }

  /** Runs put at the start of a paragraph, after its properties — where a floating drawing's anchor goes. */
  _putRunsInParagraph(index, runs) {
    const fresh = this.editParagraph(index);
    if (/^<w:p\b[^>]*\/>$/.test(fresh.xml)) {
      this._spliceBody(fresh.start, fresh.end, fresh.xml.replace(/\/>$/, '>') + runs + '</w:p>');
      return;
    }
    const openTag = /<w:p\b[^>]*?>/.exec(fresh.xml)[0];
    const lead = /^<w:p\b[^>]*?>\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/.exec(fresh.xml);
    const at = fresh.start + (lead ? lead[0].length : openTag.length);
    this._spliceBody(at, at, runs);
  }

  /** The edit-space paragraphs of a text box, by the box's id — where the caret goes in it. */
  textBoxBlocks(id) {
    const d = this._drawingById(id);
    return this.editParagraphs().filter((p) => p.box && p.box.content > d.start && p.box.content < d.end).map((p) => p.index);
  }

  /**
   * Group: the floating drawings named, gathered into one `wpg:wgp` group
   * the way Word writes it, anchored in the paragraph of the first. `rects`
   * says where each one stands on the page, in px (`{ id, x, y, w, h }`), the
   * group's own box is theirs together, and `place` is where that box stands
   * from the anchor — `{ h: { rel, offsetPx }, v: { rel, offsetPx } }` — which
   * only the page can know, since the paragraphs' places are its layout.
   */
  groupDrawings(ids, { rects = [], place = null } = {}) {
    const list = (ids || []).map(Number);
    if (list.length < 2) throw new Error('Select two or more drawings to group them.');
    const all = this.drawings();
    const chosen = list.map((id) => all.find((d) => d.id === id));
    if (chosen.some((d) => !d)) throw new Error('one of those drawings is not in this document');
    if (chosen.some((d) => !d.anchored)) throw new Error('A drawing in line with the text cannot be grouped — give each one a wrap first (Layout → Wrap Text).');
    if (chosen.some((d) => d.kind === 'chart' || d.kind === 'canvas' || d.kind === 'other')) throw new Error('Only pictures, shapes, text boxes and groups can be grouped.');
    const byId = new Map(rects.map((r) => [Number(r.id), r]));
    const boxes = chosen.map((d) => byId.get(d.id) || { x: d.hOffsetPx || 0, y: d.vOffsetPx || 0, w: d.widthPx || 96, h: d.heightPx || 96 });
    const x0 = Math.min(...boxes.map((b) => b.x));
    const y0 = Math.min(...boxes.map((b) => b.y));
    const x1 = Math.max(...boxes.map((b) => b.x + b.w));
    const y1 = Math.max(...boxes.map((b) => b.y + b.h));
    const cx = Math.max(1, Math.round((x1 - x0) * EMU_PER_PX));
    const cy = Math.max(1, Math.round((y1 - y0) * EMU_PER_PX));
    const { body } = this._body();
    const spans = findDrawings(body);
    // Members in their order on the page, the lowest first: in a group the
    // later member is drawn over the earlier, as a higher relativeHeight was.
    const stacked = chosen.map((d, i) => ({ d, b: boxes[i] })).sort((p, q) => (p.d.relativeHeight ?? 0) - (q.d.relativeHeight ?? 0));
    const members = stacked.map(({ d, b }) => {
      const span = spans.find((s) => s.id === d.id);
      return memberXml(span.xml, { x: (b.x - x0) * EMU_PER_PX, y: (b.y - y0) * EMU_PER_PX, cx: b.w * EMU_PER_PX, cy: b.h * EMU_PER_PX });
    });
    const first = chosen[0];
    const id = this._nextDrawingId();
    const wrap = first.behind ? 'none' : first.wrap || 'square';
    const graphic = groupGraphic(members, { cx, cy });
    const drawing = anchorXml({
      open: '<w:drawing>',
      extent: '<wp:extent cx="' + cx + '" cy="' + cy + '"/>',
      effectExtent: '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
      docPr: '<wp:docPr id="' + id + '" name="Group ' + id + '"/>',
      frame: '<wp:cNvGraphicFramePr/>',
      graphic,
    }, {
      wrap, side: first.wrapSide || 'bothSides', behind: first.behind,
      relativeHeight: Math.max(...chosen.map((d) => d.relativeHeight || Z_BASE)),
      h: place?.h || { rel: first.hRel || 'column', offsetPx: x0 },
      v: place?.v || { rel: first.vRel || 'paragraph', offsetPx: y0 },
    });
    this.ensureDrawingNamespaces();
    // Take the members out, last first so the earlier offsets hold, then
    // put the group where the first one was.
    const anchorBlock = first.block;
    for (const d of [...chosen].sort((a, b) => spans.find((s) => s.id === b.id).start - spans.find((s) => s.id === a.id).start)) this.removeDrawing(d.id);
    const target = this.editParagraph(anchorBlock);
    const lead = /^<w:p\b[^>]*?>\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/.exec(target.xml);
    const run = '<w:r>' + drawing + '</w:r>';
    if (/^<w:p\b[^>]*\/>$/.test(target.xml)) this._spliceBody(target.start, target.end, target.xml.replace(/\/>$/, '>') + run + '</w:p>');
    else this._spliceBody(target.start + lead[0].length, target.start + lead[0].length, run);
    return id;
  }

  /**
   * Ungroup: each member of a group a floating drawing of its own again,
   * where it stood in the group, anchored where the group was. `place` is
   * where the group's box stands from its anchor, in px — the page's to say
   * when the group is aligned rather than offset.
   */
  ungroupDrawing(id, { place = null } = {}) {
    const d = this._drawingById(id);
    const info = readDrawing(d.xml);
    if (info.kind !== 'group') throw new Error('That drawing is not a group.');
    const layout = anchorLayout(d.xml);
    const g = groupMembers(d.xml);
    const sx = (g.ext.cx || 1) / (g.chExt.cx || 1);
    const sy = (g.ext.cy || 1) / (g.chExt.cy || 1);
    const h0 = place?.h ?? { rel: layout.hRel || 'column', offsetPx: layout.hOffsetPx || 0 };
    const v0 = place?.v ?? { rel: layout.vRel || 'paragraph', offsetPx: layout.vOffsetPx || 0 };
    const taken = new Set([...this.xml.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1])));
    let fresh = this._nextDrawingId();
    const runs = g.members.map((m, i) => {
      let mid = m.id;
      if (mid == null || taken.has(mid)) mid = fresh++;
      taken.add(mid);
      const widthPx = (m.cx * sx) / EMU_PER_PX;
      const heightPx = (m.cy * sy) / EMU_PER_PX;
      const xPx = ((m.x - g.chOff.x) * sx) / EMU_PER_PX;
      const yPx = ((m.y - g.chOff.y) * sy) / EMU_PER_PX;
      const drawing = memberToDrawing(m, {
        id: mid, widthPx, heightPx,
        h: { rel: h0.rel, offsetPx: (h0.offsetPx || 0) + xPx },
        v: { rel: v0.rel, offsetPx: (v0.offsetPx || 0) + yPx },
        wrap: layout.wrap || 'square', side: layout.wrapSide || 'bothSides', behind: layout.behind,
        relativeHeight: (info.relativeHeight || Z_BASE) + i,
      });
      return '<w:r>' + drawing + '</w:r>';
    }).join('');
    const { prefix, body, suffix } = this._body();
    const run = d.runStart >= 0 ? body.slice(d.runStart, d.runEnd) : null;
    const rest = run ? run.slice(0, d.unitStart - d.runStart) + run.slice(d.unitEnd - d.runStart) : '';
    const bare = !run || /^<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*\/>|<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>)?\s*<\/w:r>$/.test(rest);
    const [from, to] = run && bare ? [d.runStart, d.runEnd] : [d.unitStart, d.unitEnd];
    // Runs where the group's run was — or, when the group shared its run, after it.
    const insert = run && bare ? runs : '</w:r>' + runs + '<w:r>';
    this.xml = prefix + body.slice(0, from) + insert + body.slice(to) + suffix;
    this.dirty = true;
    return g.members.length;
  }

  /**
   * A group's members, to draw: each one's box inside the group (px, in the
   * group's own drawn size), what it is, and what it shows — a picture's
   * bytes, a shape's XML, a text box's look and paragraphs (and, when the
   * edit space lists them, their indices).
   */
  _paragraphGroups(paragraphXml, base = null) {
    const out = [];
    const rels = new Map(this.pkg.rels(this.mainPart).map((r) => [r.Id, r.Target]));
    const colours = this.themeColours();
    for (const d of findDrawings(String(paragraphXml))) {
      const info = readDrawing(d.xml);
      if (info.kind !== 'group') continue;
      const g = groupMembers(d.xml);
      const W = info.widthPx || 1;
      const H = info.heightPx || 1;
      const sx = W / Math.max(1, g.chExt.cx);
      const sy = H / Math.max(1, g.chExt.cy);
      const members = g.members.map((m) => {
        const box = { xPx: (m.x - g.chOff.x) * sx, yPx: (m.y - g.chOff.y) * sy, widthPx: m.cx * sx, heightPx: m.cy * sy, rot: m.rot, flipH: m.flipH, flipV: m.flipV };
        if (m.kind === 'picture') {
          const relId = /<a:blip\b[^>]*\br:embed="([^"]*)"/.exec(m.xml)?.[1];
          const target = relId ? rels.get(relId) : null;
          const part = target ? OoxmlPackage.resolveTarget(this.mainPart, target) : null;
          const bytes = part && this.pkg.has(part) ? this.pkg.read(part) : null;
          return { ...box, kind: 'picture', id: m.id, name: m.name, href: bytes ? toDataUri(bytes, part) : null };
        }
        if (m.kind === 'textbox') {
          const open = /<w:txbxContent\b[^>]*>/.exec(m.xml);
          const content = open ? m.xml.slice(open.index + open[0].length, m.xml.indexOf('</w:txbxContent>', open.index)) : '';
          const at = base != null && open ? base + d.start + d.xml.indexOf(m.xml) + open.index : null;
          const blocks = at != null ? this._boxIndex?.get(at) ?? null : null;
          const spPr = /<wps:spPr\b[^>]*>([\s\S]*?)<\/wps:spPr>/.exec(m.xml)?.[1] ?? '';
          const line = /<a:ln\b[^>]*>([\s\S]*?)<\/a:ln>/.exec(spPr);
          const bodyPr = readBodyPr(m.xml);
          // A shape holding words — an oval, a rounded box, a chevron — is
          // painted as its shape, and its words drawn over it.
          const prst = /<a:prstGeom\b[^>]*\bprst="([^"]+)"/.exec(spPr)?.[1] ?? 'rect';
          return {
            ...box, kind: 'textbox', id: m.id, name: m.name,
            ...(prst !== 'rect' ? { geom: prst, shapeXml: m.xml.replace(/<wps:txbx\b[\s\S]*?<\/wps:txbx>/, '') } : {}),
            fill: colourOf(spPr.replace(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/, ''), colours), line: line ? colourOf(line[1], colours) : null,
            insets: bodyPr.insets, vAnchor: bodyPr.anchor, vert: bodyPr.vert, warp: bodyPr.warp,
            paragraphs: this._liteParagraphs(content), ...(blocks && blocks.length ? { blocks } : {}),
          };
        }
        return { ...box, kind: m.kind, id: m.id, name: m.name, shapeXml: m.kind === 'shape' ? m.xml : null };
      });
      out.push({ ...anchorLayout(d.xml), ...arrangeOf(d.xml), kind: 'group', name: info.name, widthPx: W, heightPx: H, members });
    }
    return out;
  }

  /**
   * Insert a picture as its OWN paragraph after an edit-space paragraph —
   * the ribbon's Insert picture.
   *
   * Its own paragraph rather than an inline run at the caret, deliberately:
   * the painter has always drawn images as a block under the paragraph's
   * text, so an inline insert would LOOK block-placed anyway, and a run the
   * caret cannot land in would complicate every offset in the address space.
   * This way the picture behaves like the logo in a real letter — a
   * paragraph of its own that typing cannot damage (the rebuilders keep
   * drawing runs).
   *
   * The bytes become `word/media/rutbaN.ext` with a relationship and a
   * per-part content type; the run is a standard `wp:inline` picture with
   * its namespaces declared inline, so it lands correctly even in a minimal
   * document whose root declares only `xmlns:w`.
   */
  insertImageParagraph(index, { name = 'Picture', contentType, data, widthPx, heightPx, model3d = null, descr = null, title = null }) {
    const ext = IMAGE_EXTENSIONS[contentType];
    if (!ext) {
      throw new Error('unsupported image type: ' + contentType + ' (png, jpeg, gif, bmp or webp)');
    }
    // Bytes come as a Buffer, as the Uint8Array a file dialog's read hands
    // over the IPC, or as base64 text — never as the digits of an array.
    const bytes = Buffer.isBuffer(data) ? data : data instanceof Uint8Array ? Buffer.from(data) : Buffer.from(String(data), 'base64');
    if (!bytes.length) throw new Error('the image has no bytes');
    const w = Math.round(Number(widthPx));
    const h = Math.round(Number(heightPx));
    if (!(w > 0) || !(h > 0)) throw new Error('an image needs a positive width and height');

    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);

    const rId = this.addPicture(bytes, contentType);

    const cx = w * PX_TO_EMU;
    const cy = h * PX_TO_EMU;
    const id = this._nextDrawingId();
    const label = esc(String(name));
    // Its alt text (and title), as Word keeps them on the drawing's docPr and the picture's cNvPr.
    const alt = (descr != null ? ' descr="' + esc(String(descr)) + '"' : '') + (title != null ? ' title="' + esc(String(title)) + '"' : '');
    // Insert → 3D Models: the .glb kept beside the picture, named from the picture's cNvPr with its view.
    let modelExt = '';
    if (model3d) {
      const glb = Buffer.isBuffer(model3d.data) ? model3d.data : model3d.data instanceof Uint8Array ? Buffer.from(model3d.data) : Buffer.from(String(model3d.data ?? ''), 'base64');
      if (glb.length < 12 || glb.toString('latin1', 0, 4) !== 'glTF') throw new Error('a 3D model is kept as a binary glTF (.glb)');
      let m = 1;
      while (this.pkg.has('word/media/model' + m + '.glb')) m += 1;
      this.pkg.addPart('word/media/model' + m + '.glb', glb, 'model/gltf-binary');
      const modelRel = this._addRel(MODEL3D_REL, 'media/model' + m + '.glb');
      modelExt = '<a:extLst><a:ext uri="' + MODEL3D_URI + '">' + model3dTag(modelRel, model3d.view) + '</a:ext></a:extLst>';
    }
    const drawing =
      '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + id + '" name="' + label + '"' + alt + '/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + label + '"' + alt + (modelExt ? '>' + modelExt + '</pic:cNvPr>' : '/>') + '<pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rId + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>' +
      '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
    this._spliceBody(p.end, p.end, '<w:p><w:r>' + drawing + '</w:r></w:p>');
    return this;
  }

  /**
   * Insert → Signature Line: a paragraph after `index` holding a signature
   * line as Word writes one — a VML picture shape carrying
   * `o:signatureline` (the suggested signer, title and e-mail, instructions,
   * whether the date is shown) — so Word offers to sign it. `png` is the
   * picture of the line, drawn by the window; `widthPx`/`heightPx` its size.
   */
  insertSignatureLineParagraph(index, { png, widthPx = 256, heightPx = 128, signer = '', title = '', email = '', instructions = '', showDate = true, allowComments = false } = {}) {
    const bytes = Buffer.isBuffer(png) ? png : png instanceof Uint8Array ? Buffer.from(png) : Buffer.from(String(png ?? ''), 'base64');
    if (!bytes.length) throw new Error('the signature line has no picture');
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    let n = 1;
    while (this.pkg.has('word/media/rutba' + n + '.png')) n += 1;
    this.pkg.addPart('word/media/rutba' + n + '.png', bytes, 'image/png');
    const rId = this._addRel(IMAGE_REL_TYPE, 'media/rutba' + n + '.png');
    const g = randomBytes(16).toString('hex').toUpperCase();
    const guid = '{' + g.slice(0, 8) + '-' + g.slice(8, 12) + '-' + g.slice(12, 16) + '-' + g.slice(16, 20) + '-' + g.slice(20, 32) + '}';
    const pt = (px) => Math.round((Number(px) * 72) / 96 * 10) / 10;
    const shapeId = '_x0000_i' + (1025 + this._nextDrawingId());
    const type = this.xml.includes('id="_x0000_t75"') ? '' : SHAPETYPE_75;
    const sig = '<o:signatureline v:ext="edit" id="' + guid + '" provid="{00000000-0000-0000-0000-000000000000}"'
      + ' o:suggestedsigner="' + esc(String(signer)) + '" o:suggestedsigner2="' + esc(String(title)) + '" o:suggestedsigneremail="' + esc(String(email)) + '"'
      + (instructions ? ' signinginstructionsset="t" o:signinginstructions="' + esc(String(instructions)) + '"' : '')
      + (allowComments ? ' allowcomments="t"' : '') + ' issignatureline="t"' + (showDate ? ' showsigndate="t"' : ' showsigndate="f"') + '/>';
    const pict = '<w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + type
      + '<v:shape id="' + shapeId + '" type="#_x0000_t75" alt="Signature line for ' + esc(String(signer || 'the signer')) + '" style="width:' + pt(widthPx) + 'pt;height:' + pt(heightPx) + 'pt">'
      + '<v:imagedata r:id="' + rId + '" o:title=""/><o:lock v:ext="edit" ungrouping="t" rotation="t" cropping="t" verticies="t" text="t" grouping="t"/>'
      + sig + '</v:shape></w:pict>';
    this._spliceBody(p.end, p.end, '<w:p><w:r>' + pict + '</w:r></w:p>');
    return this;
  }

  /**
   * Insert → Object: an Office document embedded as Word embeds one — the
   * file whole in `word/embeddings`, related as a package, and in a new
   * paragraph after `index` a `w:object` whose VML picture shows `icon`
   * (PNG bytes) and whose `o:OLEObject` names its program and the file.
   */
  insertObjectParagraph(index, { data, ext, name = 'Object', icon, widthPx = 128, heightPx = 120 } = {}) {
    const kinds = {
      docx: ['Word.Document.12', 'Microsoft_Word_Document', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
      xlsx: ['Excel.Sheet.12', 'Microsoft_Excel_Worksheet', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
      pptx: ['PowerPoint.Show.12', 'Microsoft_PowerPoint_Presentation', 'application/vnd.openxmlformats-officedocument.presentationml.presentation'],
    };
    const kind = kinds[String(ext || '').toLowerCase()];
    if (!kind) throw new Error('a .' + ext + ' file is not a document this embeds (Word, Excel or PowerPoint)');
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const file = Buffer.isBuffer(data) ? data : Buffer.from(data);
    const png = Buffer.isBuffer(icon) ? icon : Buffer.from(icon);
    let n = 1;
    while (this.pkg.has('word/embeddings/' + kind[1] + n + '.' + ext)) n += 1;
    this.pkg.addPart('word/embeddings/' + kind[1] + n + '.' + ext, file, kind[2]);
    const pkgRel = this._addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/package', 'embeddings/' + kind[1] + n + '.' + ext);
    let m = 1;
    while (this.pkg.has('word/media/rutba' + m + '.png')) m += 1;
    this.pkg.addPart('word/media/rutba' + m + '.png', png, 'image/png');
    const imgRel = this._addRel(IMAGE_REL_TYPE, 'media/rutba' + m + '.png');
    const pt = (px) => Math.round((Number(px) * 72) / 96 * 10) / 10;
    const shapeId = '_x0000_i' + (1025 + this._nextDrawingId());
    const type = this.xml.includes('id="_x0000_t75"') ? '' : SHAPETYPE_75;
    const objectId = '_' + String(1700000000 + Math.floor(Math.random() * 99999999));
    const object = '<w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
      + ' w:dxaOrig="' + Math.round(widthPx * 15) + '" w:dyaOrig="' + Math.round(heightPx * 15) + '">' + type
      + '<v:shape id="' + shapeId + '" type="#_x0000_t75" alt="' + esc(String(name)) + '" style="width:' + pt(widthPx) + 'pt;height:' + pt(heightPx) + 'pt" o:ole=""><v:imagedata r:id="' + imgRel + '" o:title=""/></v:shape>'
      + '<o:OLEObject Type="Embed" ProgID="' + kind[0] + '" ShapeID="' + shapeId + '" DrawAspect="Icon" ObjectID="' + objectId + '" r:id="' + pkgRel + '"><o:FieldCodes>\\s</o:FieldCodes></o:OLEObject></w:object>';
    this._spliceBody(p.end, p.end, '<w:p><w:r>' + object + '</w:r></w:p>');
    return this;
  }

  /**
   * The nth picture out of a paragraph — its run, so a paragraph of words
   * keeps them; a paragraph that held only the picture goes with it, unless
   * it is the body's last, which is left empty. The media part stays in the
   * package, unreferenced and harmless, as an undone insert leaves it.
   */
  removeImage(index, imageIndex = 0) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const xml = p.xml;
    let seen = -1;
    let hit = null;
    for (const m of xml.matchAll(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g)) {
      if (!/<a:blip\b/.test(m[0])) continue;
      seen += 1;
      if (seen === Number(imageIndex)) { hit = m; break; }
    }
    if (!hit) throw new Error('no picture ' + imageIndex + ' in paragraph ' + index);
    const runOpen = Math.max(xml.lastIndexOf('<w:r>', hit.index), xml.lastIndexOf('<w:r ', hit.index));
    const runClose = xml.indexOf('</w:r>', hit.index + hit[0].length);
    if (runOpen < 0 || runClose < 0) throw new Error('the picture is not in a run');
    const without = xml.slice(0, runOpen) + xml.slice(runClose + '</w:r>'.length);
    const empty = !/<w:r\b/.test(without.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, ''));
    if (empty && this.editParagraphCount() > 1 && !p.container) {
      this._spliceBody(p.start, p.end, '');
    } else {
      this._spliceBody(p.start, p.end, empty ? p.open + (p.pPr || '') + '</w:p>' : without);
    }
    return this;
  }

  /**
   * Headers and footers, by reference type.
   *
   * Read from the section properties rather than by globbing `word/header*.xml`:
   * a part with no reference to it belongs to a section that was deleted, and
   * painting it would show the reader a header the document does not use.
   */
  headerFooters() {
    const section = this.section();
    return readHeadersAndFooters(this.pkg, this.mainPart, section.sectPrXml);
  }

  /**
   * The document's comments, read-only, each anchored to the edit-space
   * paragraph its range starts in (−1 when the anchor is nowhere the caret
   * can go — inside a content control, say). Comments are margin voices, not
   * body content: nothing here edits them, and paragraphs carrying their
   * anchors stay structural so an edit cannot orphan a range.
   */
  comments() {
    if (!this.pkg.has('word/comments.xml')) return [];
    const xml = this.pkg.text('word/comments.xml');
    const out = [];
    for (const m of xml.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
      const a = attrs(m[1]);
      if (a['w:id'] === undefined) continue;
      out.push({
        id: String(a['w:id']),
        author: unesc(a['w:author'] ?? ''),
        date: a['w:date'] ?? null,
        text: textOf(m[2]),
      });
    }
    if (out.length) {
      const paras = this.editParagraphs();
      for (const c of out) {
        const anchor = new RegExp('<w:comment(?:RangeStart|Reference)\\b[^>]*\\bw:id="' + c.id + '"');
        c.blockIndex = paras.findIndex((p) => anchor.test(p.xml));
      }
    }
    return out;
  }

  /**
   * Make the comments part real (empty if need be) and put it on the undo
   * list — BEFORE the edit's snapshot is taken, so undoing the very first
   * comment restores an empty part rather than leaving an orphaned voice.
   */
  registerCommentUndo() {
    if (!this.pkg.has('word/comments.xml')) {
      this.pkg.addPart('word/comments.xml', EMPTY_COMMENTS_XML, COMMENTS_CT);
      this._addRel(COMMENTS_REL_TYPE, 'comments.xml');
    }
    this._undoParts.add('word/comments.xml');
    // The parts Word keeps beside it — replies and resolved state, durable
    // ids, dates — go on the list too, so an undone delete puts them back.
    for (const name of COMMENT_COMPANIONS) if (this.pkg.has(name)) this._undoParts.add(name);
    return this;
  }

  /**
   * Review → Delete: comments, with their replies and every mark they left.
   *
   * A comment is more than its entry in the comments part: the text carries
   * its range marks and the run holding its reference, and Word keeps three
   * more parts beside it — the replies and resolved state (commentsExtended),
   * the durable ids (commentsIds) and the dates (commentsExtensible). Each
   * comment goes from all of them, and a reply goes with the comment it
   * answers, as Word deletes a thread. A reference that shares its run with
   * words loses only the reference; a run that held nothing else goes whole.
   *
   * @param {Array<string|number>} ids  the comments to delete
   * @returns {number} how many comments went, replies included
   */
  deleteComments(ids) {
    const part = 'word/comments.xml';
    if (!this.pkg.has(part)) return 0;
    this.registerCommentUndo();
    const commentsXml = this.pkg.text(part);
    const entries = [...commentsXml.matchAll(/<w:comment\b([^>]*?)(?:\/>|>([\s\S]*?)<\/w:comment>)/g)].map((m) => ({
      xml: m[0],
      id: String(attrs(m[1])['w:id'] ?? ''),
      paraIds: [...(m[2] || '').matchAll(/\bw14:paraId="([0-9A-Fa-f]+)"/g)].map((p) => p[1].toUpperCase()),
    }));
    const doomed = new Set(ids.map(String).filter((id) => entries.some((e) => e.id === id)));
    if (!doomed.size) return 0;

    // A thread's replies, and replies to them: commentsExtended ties a
    // reply's paragraph to the paragraph of the comment it answers.
    const extPart = 'word/commentsExtended.xml';
    const parentOf = new Map();
    if (this.pkg.has(extPart)) {
      for (const m of this.pkg.text(extPart).matchAll(/<w15:commentEx\b([^>]*)\/>/g)) {
        const a = attrs(m[1]);
        if (a['w15:paraId'] && a['w15:paraIdParent']) parentOf.set(String(a['w15:paraId']).toUpperCase(), String(a['w15:paraIdParent']).toUpperCase());
      }
    }
    for (let grew = true; grew;) {
      grew = false;
      const gonePara = new Set(entries.filter((e) => doomed.has(e.id)).flatMap((e) => e.paraIds));
      for (const e of entries) {
        if (doomed.has(e.id)) continue;
        if (e.paraIds.some((p) => gonePara.has(parentOf.get(p)))) { doomed.add(e.id); grew = true; }
      }
    }
    const goneEntries = entries.filter((e) => doomed.has(e.id));
    const goneParas = new Set(goneEntries.flatMap((e) => e.paraIds));

    let nextComments = commentsXml;
    for (const e of goneEntries) nextComments = nextComments.replace(e.xml, () => '');
    this.pkg.write_(part, nextComments);

    if (this.pkg.has(extPart)) {
      const ext = this.pkg.text(extPart).replace(/<w15:commentEx\b([^>]*)\/>/g, (m, a) =>
        goneParas.has(String(attrs(a)['w15:paraId'] ?? '').toUpperCase()) ? '' : m);
      this.pkg.write_(extPart, ext);
    }
    const durable = new Set();
    const idsPart = 'word/commentsIds.xml';
    if (this.pkg.has(idsPart)) {
      const xml = this.pkg.text(idsPart).replace(/<w16cid:commentId\b([^>]*)\/>/g, (m, a) => {
        const at = attrs(a);
        if (!goneParas.has(String(at['w16cid:paraId'] ?? '').toUpperCase())) return m;
        if (at['w16cid:durableId']) durable.add(String(at['w16cid:durableId']).toUpperCase());
        return '';
      });
      this.pkg.write_(idsPart, xml);
    }
    const extensiblePart = 'word/commentsExtensible.xml';
    if (this.pkg.has(extensiblePart) && durable.size) {
      const xml = this.pkg.text(extensiblePart).replace(/<w16cex:commentExtensible\b([^>]*?)(?:\/>|>[\s\S]*?<\/w16cex:commentExtensible>)/g, (m, a) =>
        durable.has(String(attrs(a)['w16cex:durableId'] ?? '').toUpperCase()) ? '' : m);
      this.pkg.write_(extensiblePart, xml);
    }

    // The marks in the text: the range, and the reference with its run.
    let xml = this.xml;
    for (const id of doomed) {
      xml = xml.replace(new RegExp('<w:commentRange(?:Start|End)\\b[^>]*\\bw:id="' + id + '"[^>]*\\/>', 'g'), () => '');
      for (let at; (at = xml.search(new RegExp('<w:commentReference\\b[^>]*\\bw:id="' + id + '"[^>]*\\/>'))) >= 0;) {
        const ref = /^<w:commentReference\b[^>]*\/>/.exec(xml.slice(at))[0];
        const runStart = Math.max(xml.lastIndexOf('<w:r>', at), xml.lastIndexOf('<w:r ', at));
        const runEnd = xml.indexOf('</w:r>', at);
        const run = runStart >= 0 && runEnd > at ? xml.slice(runStart, runEnd + '</w:r>'.length) : null;
        const onlyReference = run && !/<w:(?:t|tab|br|cr|drawing|pict|object|sym|fldChar|instrText|footnoteReference|endnoteReference)\b/.test(run.replace(ref, ''));
        xml = onlyReference
          ? xml.slice(0, runStart) + xml.slice(runEnd + '</w:r>'.length)
          : xml.slice(0, at) + xml.slice(at + ref.length);
      }
    }
    if (xml !== this.xml) {
      this.xml = xml;
      this.dirty = true;
    }
    return goneEntries.length;
  }

  /**
   * Add a comment anchored to the END of one edit-space paragraph — a point
   * comment (`w:commentReference` with no range), which is what keeps the
   * paragraph EDITABLE: a range start would make it structural, and a
   * comment that freezes the text it discusses would hardly be worth adding.
   * The reference run has no `w:t`, so every rebuild carries it whole.
   *
   * Commenting is allowed on structural paragraphs too: nothing here
   * rebuilds them — the reference splices in before the closing tag — and a
   * locked field paragraph is exactly the kind a colleague wants to remark
   * on.
   */
  addComment(index, { author = '', text, offset = null, toIndex = null, toOffset = null }) {
    const body = String(text ?? '').trim();
    if (!body) throw new Error('a comment needs some words');
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    // Words to anchor it to (Review → New Comment over a selection): the
    // comment's range marks go round them, as Word writes them.
    const last = toIndex == null ? index : Number(toIndex);
    if (offset != null && toOffset != null && (last > index || Number(toOffset) > Number(offset))) {
      const done = this._addRangeComment(index, Number(offset), last, Number(toOffset), { author, text: body });
      if (done) return this;
    }

    this.registerCommentUndo();
    const part = 'word/comments.xml';
    const xml = this.pkg.text(part);
    let id = 0;
    for (const m of xml.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g)) id = Math.max(id, Number(m[1]));
    id += 1;

    const stamp = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    const entry = '<w:comment w:id="' + id + '" w:author="' + esc(String(author)) + '" w:date="' + stamp + '">'
      + '<w:p>' + renderRun(null, body) + '</w:p></w:comment>';
    this.pkg.write_(part, xml.replace('</w:comments>', () => entry + '</w:comments>'));

    const reference = '<w:r><w:commentReference w:id="' + id + '"/></w:r>';
    if (/^<w:p\b[^>]*\/>$/.test(p.xml)) {
      this._spliceBody(p.start, p.end, p.open + reference + '</w:p>');
    } else {
      this._spliceBody(p.end - '</w:p>'.length, p.end - '</w:p>'.length, reference);
    }
    return this;
  }

  /**
   * A comment over some words: from `offset` in paragraph `index` to
   * `toOffset` in paragraph `toIndex` (edit-space indices). The words' runs
   * carry the comment (runs.js `comments`), so the marks are written round
   * them and stay round them through later edits; the reference follows the
   * last paragraph's words. False, with nothing written, when either end is
   * in a paragraph that cannot be rebuilt (a complex field, a control): the
   * caller then anchors the comment at the paragraph as before.
   */
  _addRangeComment(index, offset, toIndex, toOffset, { author, text }) {
    const firstP = this.editParagraph(index);
    const lastP = this.editParagraph(toIndex);
    if (!firstP || !lastP || firstP.structural || lastP.structural) return false;
    this.registerCommentUndo();
    const part = 'word/comments.xml';
    const xml = this.pkg.text(part);
    let id = 0;
    for (const m of xml.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g)) id = Math.max(id, Number(m[1]));
    for (const m of this.xml.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\bw:id="(\d+)"/g)) id = Math.max(id, Number(m[1]));
    id += 1;
    const stamp = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    const entry = '<w:comment w:id="' + id + '" w:author="' + esc(String(author)) + '" w:date="' + stamp + '">'
      + '<w:p>' + renderRun(null, text) + '</w:p></w:comment>';
    this.pkg.write_(part, xml.replace('</w:comments>', () => entry + '</w:comments>'));

    const key = String(id);
    const across = toIndex > index;
    const first = this.editParagraph(index);
    this._setRuns(first, withComment(first.runs, offset, across ? Infinity : toOffset, key), across ? { noEnd: [key] } : null);
    if (across) {
      const lastNow = this.editParagraph(toIndex);
      this._setRuns(lastNow, withComment(lastNow.runs, 0, toOffset, key), { noStart: [key] });
    }
    const end = this.editParagraph(toIndex);
    const reference = '<w:r><w:commentReference w:id="' + id + '"/></w:r>';
    if (/^<w:p\b[^>]*\/>$/.test(end.xml)) this._spliceBody(end.start, end.end, end.open + reference + '</w:p>');
    else this._spliceBody(end.end - '</w:p>'.length, end.end - '</w:p>'.length, reference);
    return true;
  }

  /**
   * The DEFAULT header and footer as an editing panel sees them: whether one
   * exists, its paragraph texts, and whether it carries structure (a PAGE
   * field, a content control) that text editing would flatten — in which case
   * it can be looked at but not edited this way.
   */
  bandInfo() {
    const bands = this.headerFooters();
    const info = (bucket) => {
      const band = bucket.default ?? null;
      if (!band) return { exists: false, lines: [], structural: false };
      return {
        exists: true,
        lines: band.paragraphs.map((p) => p.text),
        structural: BAND_STRUCTURE.test(this.pkg.text(band.part).replace(BAND_PAGE_FIELD, '')),
      };
    };
    return { header: info(bands.headers), footer: info(bands.footers) };
  }

  /**
   * Pre-register a band for undo: the part's CURRENT xml must be in the
   * snapshot taken before the edit, and the snapshot is taken before
   * `setBandText` runs — so the caller announces the target first.
   */
  registerBandUndo(which) {
    const bands = this.headerFooters();
    const band = (which === 'header' ? bands.headers : bands.footers).default;
    if (band) this._undoParts.add(band.part);
    return this;
  }

  /**
   * The watermark: faint words across every page, as Word keeps them — a
   * WordArt shape (a VML text path) in the default header's first
   * paragraph, rotated, in a fill colour, behind the body. Text sets or
   * replaces it; null takes it out and leaves the header's words alone. A
   * document with no header gets one for it.
   */
  setWatermark(text, { colour = 'silver', rotation = 315 } = {}) {
    const words = text == null ? '' : String(text).trim();
    let band = this.headerFooters().headers.default ?? null;
    if (!band) {
      if (!words) return this;
      this._addBand('header', '<w:p/>');
      band = this.headerFooters().headers.default;
    }
    let xml = this.pkg.text(band.part);
    // Whatever paragraph was the watermark's goes; the words stay.
    xml = xml.replace(/<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, (p) => (WATERMARK_P.test(p) ? '' : p));
    if (words) {
      const root = /<w:hdr\b[^>]*>/.exec(xml);
      if (!root) throw new Error('unrecognised header part: ' + band.part);
      let open = root[0];
      if (!/\bxmlns:v=/.test(open)) open = open.replace(/>$/, () => ' xmlns:v="' + VML_NS + '">');
      if (!/\bxmlns:o=/.test(open)) open = open.replace(/>$/, () => ' xmlns:o="' + VML_OFFICE_NS + '">');
      xml = xml.slice(0, root.index) + open + watermarkParagraph(words, colour, rotation) + xml.slice(root.index + root[0].length);
    }
    if (!/<w:p\b/.test(xml)) xml = xml.replace(/<\/w:hdr>/, '<w:p/></w:hdr>');
    this.pkg.write_(band.part, xml);
    this._undoParts.add(band.part);
    return this;
  }

  /**
   * Design → Watermark → Picture watermark: a picture behind the body on
   * every page, as Word keeps one — a VML picture in the default header's
   * first paragraph, centred on the margins, washed out to a pale copy
   * unless `washout` is false. It replaces a watermark of words, and words
   * replace it (`setWatermark`). Its size is the picture's own, shrunk to
   * fit inside the margins, as Word's Auto scale has it, or `scale` times
   * that. A document with no header gets one for it.
   */
  setPictureWatermark(data, { contentType = 'image/png', widthPx = 400, heightPx = 300, washout = true, scale = null, name = 'Watermark' } = {}) {
    const ext = IMAGE_EXTENSIONS[contentType];
    if (!ext) throw new Error('A watermark picture is a PNG, a JPEG, a GIF, a BMP or a WebP.');
    const bytes = Buffer.isBuffer(data) ? data : data instanceof Uint8Array ? Buffer.from(data) : Buffer.from(String(data ?? ''), 'base64');
    if (!bytes.length) throw new Error('the picture has no bytes');
    let band = this.headerFooters().headers.default ?? null;
    if (!band) {
      this._addBand('header', '<w:p/>');
      band = this.headerFooters().headers.default;
    }
    const relsPath = OoxmlPackage.relsPathFor(band.part);
    if (this.pkg.has(relsPath)) this._undoParts.add(relsPath);
    let n = 1;
    while (this.pkg.has('word/media/watermark' + n + '.' + ext)) n += 1;
    this.pkg.addPart('word/media/watermark' + n + '.' + ext, bytes, contentType);
    const rId = this.pkg.addRelationshipTo(band.part, IMAGE_REL_TYPE, 'media/watermark' + n + '.' + ext);
    // Inside the margins, the picture's shape kept.
    const s = this.section();
    const roomW = Math.max(48, (s.widthPx || 794) - (s.margins?.left ?? 96) - (s.margins?.right ?? 96));
    const roomH = Math.max(48, (s.heightPx || 1123) - (s.margins?.top ?? 96) - (s.margins?.bottom ?? 96));
    const w0 = Math.max(1, Number(widthPx) || 400);
    const h0 = Math.max(1, Number(heightPx) || 300);
    const fit = Number(scale) > 0 ? Number(scale) : Math.min(1, roomW / w0, roomH / h0);
    const pt = (px) => Math.round(px * fit * 0.75 * 100) / 100;
    let xml = this.pkg.text(band.part);
    xml = xml.replace(/<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, (p) => (WATERMARK_P.test(p) ? '' : p));
    const root = /<w:hdr\b[^>]*>/.exec(xml);
    if (!root) throw new Error('unrecognised header part: ' + band.part);
    let open = root[0];
    if (!/\bxmlns:v=/.test(open)) open = open.replace(/>$/, () => ' xmlns:v="' + VML_NS + '">');
    if (!/\bxmlns:o=/.test(open)) open = open.replace(/>$/, () => ' xmlns:o="' + VML_OFFICE_NS + '">');
    if (!/\bxmlns:r=/.test(open)) open = open.replace(/>$/, () => ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
    xml = xml.slice(0, root.index) + open + pictureWatermarkParagraph(rId, { widthPt: pt(w0), heightPt: pt(h0), washout: washout !== false, title: name }) + xml.slice(root.index + root[0].length);
    this.pkg.write_(band.part, xml);
    this._undoParts.add(band.part);
    return this;
  }

  /**
   * Replace the default header's or footer's text, line per paragraph —
   * creating the band, its content type, its relationship and its
   * `sectPr` reference when the document never had one.
   *
   * An existing band keeps each paragraph's `w:pPr` and its first run's
   * formatting, index-aligned, so a centred bold letterhead stays centred
   * and bold when its wording changes; extra lines take the last
   * paragraph's shape. A band carrying a field or a control refuses: the
   * page-number field a text edit would flatten is the band's most common
   * intelligence.
   */
  setBandText(which, lines) {
    if (which !== 'header' && which !== 'footer') {
      throw new Error("a band is 'header' or 'footer', not " + which);
    }
    const texts = (Array.isArray(lines) ? lines : [String(lines ?? '')]).map((l) => String(l));
    const bands = this.headerFooters();
    const existing = (which === 'header' ? bands.headers : bands.footers).default ?? null;
    // The width between the margins, where a line's right-hand tab stop goes.
    const sect = this.section().sectPrXml || '';
    const margin = (side) => Number(new RegExp('<w:pgMar\\b[^>]*\\bw:' + side + '="(-?\\d+)"').exec(sect)?.[1] ?? 1440);
    const widthTwips = Math.max(1440, Number(/<w:pgSz\b[^>]*\bw:w="(\d+)"/.exec(sect)?.[1] ?? 11906) - margin('left') - margin('right'));

    if (existing) {
      const xml = this.pkg.text(existing.part);
      if (BAND_STRUCTURE.test(xml.replace(BAND_PAGE_FIELD, ''))) {
        throw new Error('This ' + which + ' carries a field or a content control — editing it as text would flatten that.');
      }
      // The watermark's paragraph is the band's shape, not its words: it
      // stays first, and the lines follow it.
      const all = [...xml.matchAll(/<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g)].map((m) => m[0]);
      const watermark = all.find((p) => WATERMARK_P.test(p)) || '';
      const olds = all.filter((p) => !WATERMARK_P.test(p));
      const shape = (i) => {
        const src = olds[Math.min(i, olds.length - 1)] ?? null;
        if (!src) return { pPr: '', rPr: null };
        const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(src);
        return { pPr: pPr ? pPr[0] : '', rPr: firstRunProps(src) };
      };
      const body = texts.map((t, i) => bandParagraphXml(t, { ...shape(i), widthTwips })).join('') || '<w:p/>';
      const root = /^([\s\S]*?<w:(?:hdr|ftr)\b[^>]*>)[\s\S]*(<\/w:(?:hdr|ftr)>[\s\S]*)$/.exec(xml);
      if (!root) throw new Error('unrecognised ' + which + ' part: ' + existing.part);
      this.pkg.write_(existing.part, root[1] + watermark + body + root[2]);
      this._undoParts.add(existing.part);
      return this;
    }

    // No band yet: a part, a content type, a relationship, a reference.
    return this._addBand(which, texts.map((t) => bandParagraphXml(t, { widthTwips })).join('') || '<w:p/>');
  }

  /** A new default band around the paragraphs given: its part, content type, relationship and `sectPr` reference. */
  _addBand(which, body) {
    const tag = which === 'header' ? 'hdr' : 'ftr';
    let n = 1;
    while (this.pkg.has('word/' + which + n + '.xml')) n += 1;
    const partName = 'word/' + which + n + '.xml';
    this.pkg.addPart(partName,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:' + tag + ' xmlns:w="' + WORD_NS + '">' + body + '</w:' + tag + '>',
      which === 'header' ? HEADER_CT : FOOTER_CT);
    const rId = this._addRel(which === 'header' ? HEADER_REL_TYPE : FOOTER_REL_TYPE, which + n + '.xml');

    // The reference leads the sectPr's children by schema order; the r:
    // namespace is declared inline so a minimal document accepts it.
    const ref = '<w:' + which + 'Reference w:type="default" r:id="' + rId + '"'
      + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>';
    const { prefix, body: docBody, suffix } = this._body();
    const at = mainSectPr(docBody, { openOnly: true });
    if (!at) throw new Error('this document has no section properties to hang a ' + which + ' on');
    if (at[0].endsWith('/>')) {
      const expanded = at[0].replace(/\/>$/, '>') + ref + '</w:sectPr>';
      this.xml = prefix + docBody.slice(0, at.index) + expanded + docBody.slice(at.index + at[0].length) + suffix;
    } else {
      const openEnd = at.index + at[0].length;
      this.xml = prefix + docBody.slice(0, openEnd) + ref + docBody.slice(openEnd) + suffix;
    }
    this.dirty = true;
    this._undoParts.add(partName);
    return this;
  }

  /**
   * The whole main part, as it stands — one undo step.
   *
   * A document is one XML string and every edit rewrites it, so there is nothing
   * to be clever about: the snapshot IS the string. The workbook has to be
   * choosier because a workbook is many parts and only one changes.
   */
  snapshot() {
    const snap = { xml: this.xml, dirty: this.dirty };
    if (this._undoParts.size) {
      snap.bands = {};
      for (const name of this._undoParts) {
        // A picture is kept as its bytes: the buffer the part holds, which a write replaces rather than changes.
        if (this.pkg.has(name)) snap.bands[name] = /\.(xml|rels)$/i.test(name) ? this.pkg.text(name) : this.pkg.read(name);
      }
    }
    return snap;
  }

  /**
   * Put a snapshot back. Everything is re-read from the XML on next access.
   *
   * The dirty flag is NOT taken from the snapshot on faith: a snapshot from
   * before an edit says `dirty: false`, but if a save happened in between,
   * the package's main part now holds the LATER xml — and a save that trusts
   * the flag would skip the write and emit a file that does not match the
   * document. Open → type → save → undo → save produced exactly that before
   * this check: the second save carried the typing the undo had removed.
   */
  restore(snapshot) {
    if (!snapshot || typeof snapshot.xml !== 'string') return this;
    this.xml = snapshot.xml;
    this.dirty = Boolean(snapshot.dirty) || this._flushed !== this.xml;
    // Band parts the snapshot captured go back too. A band CREATED after the
    // snapshot has no entry here; restoring the main xml removes its
    // reference, and the orphaned part is harmless — the same stance the
    // numbering and media parts take.
    if (snapshot.bands) {
      for (const [name, xml] of Object.entries(snapshot.bands)) {
        if (!this.pkg.has(name)) continue;
        if (Buffer.isBuffer(xml)) { if (this.pkg.read(name) !== xml) this.pkg.write_(name, xml); }
        else if (this.pkg.text(name) !== xml) this.pkg.write_(name, xml);
      }
    }
    // A theme part put back is read afresh.
    this._themeFonts = null;
    this._themeColours = null;
    return this;
  }

  /**
   * Content controls, keyed by `w:tag`. These are the binding anchors.
   * @returns {Array<{tag: string, alias: string|null, id: string|null, text: string}>}
   */
  contentControls() {
    const out = [];
    const re = /<w:sdt\b[^>]*>([\s\S]*?)<\/w:sdt>/g;
    let m;
    while ((m = re.exec(this.xml))) {
      const inner = m[1];
      const pr = /<w:sdtPr\b[^>]*>([\s\S]*?)<\/w:sdtPr>/.exec(inner);
      const content = /<w:sdtContent\b[^>]*>([\s\S]*?)<\/w:sdtContent>/.exec(inner);
      const tag = pr ? /<w:tag\b([^>]*)\/>/.exec(pr[1]) : null;
      const alias = pr ? /<w:alias\b([^>]*)\/>/.exec(pr[1]) : null;
      const id = pr ? /<w:id\b([^>]*)\/>/.exec(pr[1]) : null;
      out.push({
        tag: tag ? attrs(tag[1])['w:val'] : null,
        alias: alias ? attrs(alias[1])['w:val'] : null,
        id: id ? attrs(id[1])['w:val'] : null,
        text: content ? textOf(content[1]) : '',
      });
    }
    return out;
  }

  // ---- forms: content controls and legacy form fields (forms.js) ---------

  /**
   * A form field's run, read for the page: what it is and holds (forms.js
   * `readControl`), its placeholder's words from the glossary when the
   * control names one there, and a picture control's picture.
   */
  controlView(xml) {
    const c = readControl(xml);
    if (c.docPart && !c.showingPlaceholder) {
      const words = this.glossaryPlaceholder(c.docPart);
      if (words) c.placeholder = words;
    }
    if (c.kind === 'picture' && c.rId) {
      const rel = this.pkg.rels(this.mainPart).find((r) => r.Id === c.rId);
      const part = rel ? OoxmlPackage.resolveTarget(this.mainPart, rel.Target) : null;
      if (part && this.pkg.has(part)) c.href = toDataUri(this.pkg.read(part), part);
    }
    return c;
  }

  /** The words of a placeholder of one's own, from the glossary entry `name`; Word's defaults by their names; or null. */
  glossaryPlaceholder(name) {
    const part = this._glossaryPart();
    if (part && this.pkg.has(part)) {
      const xml = this.pkg.text(part);
      for (const m of xml.matchAll(/<w:docPart>([\s\S]*?)<\/w:docPart>/g)) {
        const n = /<w:docPartPr\b[\s\S]*?<w:name\b[^>]*w:val="([^"]*)"/.exec(m[1])?.[1];
        if (n != null && unesc(n) === name) {
          const body = /<w:docPartBody\b[^>]*>([\s\S]*?)<\/w:docPartBody>/.exec(m[1])?.[1] ?? '';
          return textOf(body).trim() || null;
        }
      }
    }
    return DEFAULT_PLACEHOLDERS[name] ?? null;
  }

  /** The glossary part, by the main part's relationship, or null. */
  _glossaryPart() {
    const rel = this.pkg.rels(this.mainPart).find((r) => String(r.Type).endsWith('/glossaryDocument'));
    return rel ? OoxmlPackage.resolveTarget(this.mainPart, rel.Target) : null;
  }

  /**
   * A placeholder of one's own, kept as Word keeps it: a building block in
   * the document's glossary (`word/glossary/document.xml`, made when there
   * is none), in the Placeholder gallery, named by a new GUID, which the
   * control then names. Answers that name.
   */
  addGlossaryPlaceholder(text) {
    const guid = randomBytes(16).toString('hex').toUpperCase();
    const entry = '<w:docPart><w:docPartPr><w:name w:val="' + guid + '"/><w:category><w:name w:val="General"/><w:gallery w:val="placeholder"/></w:category>'
      + '<w:types><w:type w:val="bbPlcHdr"/></w:types><w:behaviors><w:behavior w:val="content"/></w:behaviors>'
      + '<w:guid w:val="{' + guid.slice(0, 8) + '-' + guid.slice(8, 12) + '-' + guid.slice(12, 16) + '-' + guid.slice(16, 20) + '-' + guid.slice(20) + '}"/></w:docPartPr>'
      + '<w:docPartBody><w:p><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t xml:space="preserve">' + esc(String(text)) + '</w:t></w:r></w:p></w:docPartBody></w:docPart>';
    let part = this._glossaryPart();
    if (part && this.pkg.has(part)) {
      this.willEditPart(part);
      const xml = this.pkg.text(part);
      const next = /<\/w:docParts>/.test(xml) ? xml.replace('</w:docParts>', () => entry + '</w:docParts>') : xml.replace(/<\/w:glossaryDocument>\s*$/, () => '<w:docParts>' + entry + '</w:docParts></w:glossaryDocument>');
      this.pkg.write_(part, next);
    } else {
      part = 'word/glossary/document.xml';
      this.willEditPart(OoxmlPackage.relsPathFor(this.mainPart));
      this.pkg.addPart(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<w:glossaryDocument xmlns:w="' + WORD_NS + '"><w:docParts>' + entry + '</w:docParts></w:glossaryDocument>',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml');
      this._addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument', 'glossary/document.xml');
    }
    this.dirty = true;
    return guid;
  }

  /**
   * What a document needs before a content control goes in: the w14
   * namespace a check box is written in, declared ignorable as Word declares
   * it, and the Placeholder Text style its placeholder words wear.
   */
  ensureControlSupport() {
    const open = /<w:document\b[^>]*>/.exec(this.xml);
    if (open) {
      let tag = open[0];
      if (!/\sxmlns:w14=/.test(tag)) tag = tag.replace(/^<w:document\b/, () => '<w:document xmlns:w14="' + W14_NS + '"');
      if (!/\sxmlns:mc=/.test(tag)) tag = tag.replace(/^<w:document\b/, () => '<w:document xmlns:mc="' + DRAWING_NS.mc + '"');
      const ign = /\smc:Ignorable="([^"]*)"/.exec(tag);
      if (!ign) tag = tag.replace(/>$/, ' mc:Ignorable="w14">');
      else if (!ign[1].split(/\s+/).includes('w14')) tag = tag.replace(ign[0], () => ' mc:Ignorable="' + (ign[1] + ' w14').trim() + '"');
      if (tag !== open[0]) {
        this.xml = this.xml.slice(0, open.index) + tag + this.xml.slice(open.index + open[0].length);
        this.dirty = true;
      }
    }
    const styles = 'word/styles.xml';
    if (this.pkg.has(styles)) {
      const xml = this.pkg.text(styles);
      if (!/w:styleId="PlaceholderText"/.test(xml)) {
        this.willEditPart(styles);
        this.pkg.write_(styles, xml.replace(/<\/w:styles>\s*$/, () => PLACEHOLDER_STYLE_XML + '</w:styles>'));
        this._docStyles = undefined;
      }
    }
    return this;
  }

  /** The ids every content control in the main part carries, so a new one is unique. */
  _controlIds() {
    return new Set([...this.xml.matchAll(/<w:sdtPr\b[\s\S]*?<w:id\b[^>]*w:val="(-?\d+)"/g)].map((m) => m[1]));
  }

  /**
   * A picture as the run a picture control holds: an inline drawing of it
   * at its size, its bytes a media part of the document. With no picture,
   * Word's placeholder picture.
   */
  pictureRunXml({ data = null, contentType = 'image/png', widthPx = 120, heightPx = 120, name = 'Picture' } = {}) {
    const bytes = data == null ? placeholderPicturePng(Math.max(widthPx, heightPx)) : Buffer.isBuffer(data) ? data : data instanceof Uint8Array ? Buffer.from(data) : Buffer.from(String(data), 'base64');
    const ext = IMAGE_EXTENSIONS[data == null ? 'image/png' : contentType];
    if (!ext) throw new Error('unsupported image type: ' + contentType + ' (png, jpeg, gif, bmp or webp)');
    let n = 1;
    while (this.pkg.has('word/media/rutba' + n + '.' + ext)) n += 1;
    this.pkg.addPart('word/media/rutba' + n + '.' + ext, bytes, data == null ? 'image/png' : contentType);
    this.willEditPart(OoxmlPackage.relsPathFor(this.mainPart));
    const rId = this._addRel(IMAGE_REL_TYPE, 'media/rutba' + n + '.' + ext);
    const cx = Math.round(widthPx) * PX_TO_EMU;
    const cy = Math.round(heightPx) * PX_TO_EMU;
    const id = this._nextDrawingId();
    const label = esc(String(name));
    return '<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
      + '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + id + '" name="' + label + '"/>'
      + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
      + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + label + '"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>'
      + '<pic:blipFill><a:blip r:embed="' + rId + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
      + '<pic:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
      + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  }

  /**
   * A new content control's XML (forms.js `controlXml`), the document made
   * ready for it first; a placeholder of one's own kept in the glossary.
   */
  newControlXml(kind, props = {}) {
    this.ensureControlSupport();
    const own = props.placeholder && kind !== 'checkBox' && kind !== 'picture' ? { docPart: this.addGlossaryPlaceholder(props.placeholder) } : {};
    const picture = kind === 'picture' ? this.pictureRunXml(props.picture || {}) : null;
    return controlXml(kind, { ...props, ...own }, { id: newControlId(this._controlIds()), picture });
  }

  /** A new legacy form field's XML, named as Word names them, Text1, Check1, Dropdown1, and the next bookmark id. */
  newLegacyFieldXml(kind, props = {}) {
    const stem = { formText: 'Text', formCheckBox: 'Check', formDropDown: 'Dropdown' }[kind];
    const names = new Set([...this.xml.matchAll(/<w:ffData\b[\s\S]*?<w:name\b[^>]*w:val="([^"]*)"/g)].map((m) => m[1]));
    let n = 1;
    while (names.has(stem + n)) n += 1;
    const ids = [...this.xml.matchAll(/<w:bookmarkStart\b[^>]*w:id="(\d+)"/g)].map((m) => Number(m[1]));
    return legacyFieldXml(kind, { ...props, name: props.name || stem + n, bookmarkId: ids.length ? Math.max(...ids) + 1 : 0 });
  }

  /**
   * Every form field in the main part's body, in order: content controls
   * (run level, or round paragraphs) and legacy form fields, each read.
   */
  formFields() {
    const { body } = this._body();
    const out = [];
    const re = /<w:sdt\b[^>]*>/g;
    let m;
    while ((m = re.exec(body))) {
      let depth = 0;
      const tags = /<w:sdt\b[^>]*>|<\/w:sdt>/g;
      tags.lastIndex = m.index;
      let t;
      let end = -1;
      while ((t = tags.exec(body))) {
        depth += t[0].startsWith('</') ? -1 : 1;
        if (depth === 0) { end = t.index + t[0].length; break; }
      }
      if (end < 0) break;
      const xml = body.slice(m.index, end);
      out.push({ ...readControl(xml), block: /<w:p\b/.test(xml) });
    }
    for (const f of foldControls(body.replace(/<w:sdt\b[\s\S]*?<\/w:sdt>/g, '')).controls) out.push(readControl(f));
    return out;
  }

  /**
   * Bookmark spans — Word's older anchor mechanism, a NAME on a range rather
   * than a content control's tag on a spot. `from`/`to` are paragraph indexes
   * in `paragraphs()` order: where the `w:bookmarkStart` sits, and where the
   * matching `w:bookmarkEnd` (same `w:id`) does. An end that lands at body
   * level between two paragraphs belongs to the one before it — a mark
   * cannot reach into a paragraph it never touches; an end that cannot be
   * found at all collapses the span onto its start. Word's own bookmarks
   * (`_GoBack` and friends) are left out, as `_`-prefixed names always are.
   */
  bookmarks() {
    const { body } = this._body();
    const paragraphs = this.paragraphs();
    const paragraphAt = (offset) => {
      for (let i = 0; i < paragraphs.length; i++) {
        const p = paragraphs[i];
        if (offset >= p.start && offset <= p.end) return i;
        if (offset < p.start) return Math.max(0, i - 1);
      }
      return paragraphs.length - 1;
    };
    const starts = new Map();
    for (const m of body.matchAll(/<w:bookmarkStart\b([^>]*)\/>/g)) {
      const a = attrs(m[1]);
      if (!a['w:name'] || a['w:name'].startsWith('_')) continue;
      starts.set(Number(a['w:id']), { name: a['w:name'], offset: m.index });
    }
    const ends = new Map();
    for (const m of body.matchAll(/<w:bookmarkEnd\b([^>]*)\/>/g)) {
      ends.set(Number(attrs(m[1])['w:id']), m.index);
    }
    const out = [];
    for (const [id, { name, offset }] of starts) {
      const from = paragraphAt(offset);
      const endOffset = ends.get(id);
      const to = endOffset === undefined ? from : Math.max(from, paragraphAt(endOffset));
      out.push({ id, name, from, to });
    }
    return out;
  }

  /**
   * Mint a bookmark over paragraphs `from`..`to` (inclusive, `paragraphs()`
   * order) — Insert > Bookmark. Word's own name rule: letters, digits and
   * underscores, starting with a letter, forty characters at most; a name
   * outside that is one Word itself would refuse, so it is an error here too.
   *
   * Word's Add REPLACES a bookmark of the same name rather than stacking a
   * second one on it, matched here so a document that has been through this
   * twice does not surprise anyone who knows Word's own dialog. The new id is
   * one past the highest `w:bookmarkStart` id already in the body.
   *
   * The end is spliced in first: it sits at or after the start, so writing it
   * first leaves the start paragraph's offset untouched for the second splice.
   */
  addBookmark(name, from, to = from, { edit = false } = {}) {
    if (!/^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(String(name))) {
      throw new Error('a bookmark name is letters, digits and underscores, starting with a letter, up to 40 characters');
    }
    this.removeBookmark(name);
    return this._mintBookmark(name, from, to, edit);
  }

  /**
   * The unchecked core of `addBookmark` — no name validation, no replace of
   * an existing one of the same name. Split out for `_Toc` bookmarks (a
   * table of contents entry's anchor on its heading): Word's own name rule
   * above refuses a leading underscore, the very thing that keeps a hidden
   * bookmark out of `bookmarks()` and the Bookmark dialog's list.
   */
  _mintBookmark(name, from, to = from, edit = false) {
    const read = (i) => (edit ? this.editParagraph(i) : this.paragraph(i));
    let maxId = -1;
    for (const m of this.xml.matchAll(/<w:bookmarkStart\b[^>]*\bw:id="(\d+)"/g)) {
      maxId = Math.max(maxId, Number(m[1]));
    }
    const id = maxId + 1;
    const startXml = '<w:bookmarkStart w:id="' + id + '" w:name="' + esc(String(name)) + '"/>';
    const endXml = '<w:bookmarkEnd w:id="' + id + '"/>';

    // A self-closing `<w:p/>` has nowhere to hang a mark — opened up first,
    // the way the model's own `open` normalises it.
    const openUp = (p) => (/^<w:p\b[^>]*\/>$/.test(p.xml) ? p.open + '</w:p>' : p.xml);

    const pTo = read(to);
    if (!pTo) throw new Error('no paragraph at index ' + to);
    const toXml = openUp(pTo);
    const withEnd = toXml.slice(0, toXml.length - '</w:p>'.length) + endXml + '</w:p>';
    this._spliceBody(pTo.start, pTo.end, withEnd);

    const pFrom = read(from);
    if (!pFrom) throw new Error('no paragraph at index ' + from);
    const fromXml = openUp(pFrom);
    const headLen = pFrom.open.length + (pFrom.pPr ? pFrom.pPr.length : 0);
    const withStart = fromXml.slice(0, headLen) + startXml + fromXml.slice(headLen);
    this._spliceBody(pFrom.start, pFrom.end, withStart);

    this.dirty = true;
    return id;
  }

  /** Take a bookmark's `w:bookmarkStart`/`w:bookmarkEnd` out. True if one was there. */
  removeBookmark(name) {
    const { prefix, body, suffix } = this._body();
    const ids = [];
    for (const m of body.matchAll(/<w:bookmarkStart\b([^>]*)\/>/g)) {
      const a = attrs(m[1]);
      if (a['w:name'] === String(name)) ids.push(a['w:id']);
    }
    if (!ids.length) return false;
    let next = body;
    for (const id of ids) {
      const safe = String(id).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      next = next.replace(new RegExp('<w:bookmarkStart\\b[^>]*w:id="' + safe + '"[^>]*/>'), '');
      next = next.replace(new RegExp('<w:bookmarkEnd\\b[^>]*w:id="' + safe + '"[^>]*/>'), '');
    }
    this.xml = prefix + next + suffix;
    this.dirty = true;
    return true;
  }

  /**
   * Every field in the body, in paragraph order — a `<w:fldSimple>` and a
   * COMPLETE complex field alike, since `parseRuns` folds the latter to the
   * same one-run shape before either reaches here: the code Word wrote
   * (`instr`), what kind of field it is, a REF's bookmark or a SEQ's label
   * (`name`), and the cached words currently shown. `index` is the field
   * run's position among that paragraph's runs, so a caller can find the
   * same field again after an edit moves nothing but its neighbours.
   */
  fields() {
    const out = [];
    for (const entry of this.paragraphs()) {
      const p = this.paragraph(entry.index);
      p.runs.forEach((r, index) => {
        if (!r.field) return;
        out.push({ paragraph: p.index, index, instr: r.field.instr, kind: r.field.kind, name: r.field.name, text: r.text });
      });
    }
    return out;
  }

  /**
   * References → Update Fields (or F9): every REF field's words refreshed
   * from its bookmark — the text of paragraphs `from`..`to`, joined with a
   * space, the way a multi-paragraph bookmark collapses onto a field's one
   * line. A REF whose bookmark has since been removed gets the words Word
   * itself puts there rather than leave the old, now-wrong ones standing.
   *
   * Every SEQ field is renumbered in the same pass — see
   * `_renumberSeqFields` — because F9 in Word refreshes every field kind at
   * once, not REF alone; a caption inserted mid-document, or one deleted,
   * leaves the rest wrong until this runs.
   *
   * Returns how many fields actually changed, for the ribbon's toast.
   */
  refreshRefFields() {
    const NOT_FOUND = 'Error! Reference source not found.';
    const marks = new Map(this.bookmarks().map((b) => [b.name, b]));
    const paragraphs = this.paragraphs();
    let changed = 0;
    for (const entry of paragraphs) {
      if (!/<w:fldSimple\b/.test(entry.xml)) continue;
      const p = this.paragraph(entry.index);
      let touched = false;
      const next = p.runs.map((r) => {
        if (!r.field || r.field.kind !== 'ref') return r;
        const mark = marks.get(r.field.name);
        const words = mark
          ? paragraphs.slice(mark.from, mark.to + 1).map((q) => q.text).join(' ')
          : NOT_FOUND;
        if (words === r.text) return r;
        touched = true;
        changed += 1;
        return { ...r, text: words };
      });
      if (touched) this.setParagraphRuns(p.index, next);
    }
    changed += this._renumberSeqFields();
    // A table of contents is a field too — F9 rebuilds its entries from the
    // current headings and bookmarks exactly as References → Update Table
    // does, keeping whatever page numbers it last cached (see
    // `updateTableOfContents`). Not counted into `changed`: it is a
    // structural rebuild, not a word-for-word refresh the REF/SEQ count means.
    if (this.hasTableOfContents()) this.updateTableOfContents();
    if (changed) this.dirty = true;
    return changed;
  }

  /**
   * Every SEQ field's cached number, right now: the 1-based count of that
   * label's SEQ fields up to and including this one, in document order —
   * `Figure 1`, `Figure 2`, `Table 1`, each label counted on its own, the
   * way Word's own captions are. A complex field stays structural (see
   * `_decorate`), so this rewrites the paragraph's raw XML directly rather
   * than going through `setParagraphRuns`, touching only the result run's
   * `<w:t>` and leaving the begin/instrText/separate/end markers exactly as
   * they were. Returns how many results actually changed.
   */
  _renumberSeqFields() {
    const counts = new Map();
    let changed = 0;
    const total = this.paragraphCount();
    for (let i = 0; i < total; i += 1) {
      const p = this.paragraph(i);
      if (!/<w:fldChar\b[^>]*\bw:fldCharType="begin"/.test(p.xml)) continue;
      const next = mapComplexFieldResults(p.xml, (instr, text) => {
        const m = /^\s*SEQ\s+(\S+)/i.exec(instr);
        if (!m) return undefined;
        const label = m[1];
        const n = (counts.get(label) ?? 0) + 1;
        counts.set(label, n);
        return String(n) === text ? undefined : String(n);
      });
      if (next !== p.xml) {
        this._spliceBody(p.start, p.end, next);
        changed += 1;
      }
    }
    return changed;
  }

  /**
   * Insert → Captions → Insert Caption: a new paragraph after `at`
   * (`paragraphs()` order — the block the caret sits in, or a picture's or
   * table's own paragraph when the caller resolved the caret there first),
   * styled "Caption" (written once, see `_ensureCaptionStyle`), reading
   * `Figure 3: <text>` the way Word's own dialog writes one.
   *
   * The running number is a SEQ field — `SEQ Figure \* ARABIC`, a COMPLEX
   * field (`w:fldChar` begin/separate/end around an `<w:instrText>`), the
   * shape Word itself writes for a caption; a REF's `w:fldSimple` is a
   * different, simpler thing. Its result is written as a placeholder and
   * then corrected by `_renumberSeqFields` in the same call — inserting a
   * caption ahead of others with the same label must renumber THEM too, not
   * just count what already existed, and that is the one place this engine
   * already knows how to do it.
   */
  addCaption({ label, text = '', at, edit = false }) {
    if (!['Figure', 'Table', 'Equation'].includes(label)) {
      throw new Error('a caption\'s label is Figure, Table or Equation');
    }
    const p = edit ? this.editParagraph(at) : this.paragraph(at);
    if (!p) throw new Error('no paragraph at index ' + at);
    this._ensureCaptionStyle();

    const instr = ' SEQ ' + label + ' \\* ARABIC ';
    const seqXml =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve">' + esc(instr) + '</w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t xml:space="preserve">1</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

    const xml =
      '<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr>' +
      renderRun(null, label + ' ') +
      seqXml +
      renderRun(null, ': ' + String(text)) +
      '</w:p>';

    this._spliceBody(p.end, p.end, xml);
    this._renumberSeqFields();
    return this;
  }

  // ---- table of contents ---------------------------------------------------

  /**
   * The "TOC1".."TOCn" styles, written once — Word's own defaults on a
   * document that never had a table of contents: no indent for level 1,
   * 220 twips more per level after it, a little space after each entry so
   * they do not run together. Same append-never-rewrite rule as
   * `_ensureCaptionStyle`: an existing catalogue is a template author's own.
   */
  _ensureTocStyles(levels = 3) {
    this.ensureParagraphStyles();
    const part = 'word/styles.xml';
    let xml = this.pkg.text(part);
    let changed = false;
    for (let level = 1; level <= levels; level++) {
      const id = 'TOC' + level;
      if (new RegExp('<w:style\\b[^>]*\\bw:styleId="' + id + '"').test(xml)) continue;
      if (new RegExp('<w:name\\b[^>]*\\bw:val="toc ' + level + '"', 'i').test(xml)) continue;
      const indent = (level - 1) * 220;
      const style = '<w:style w:type="paragraph" w:styleId="' + id + '"><w:name w:val="toc ' + level + '"/><w:basedOn w:val="Normal"/>'
        + '<w:pPr>' + (indent ? '<w:ind w:left="' + indent + '"/>' : '') + '<w:spacing w:after="100"/></w:pPr></w:style>';
      xml = xml.replace('</w:styles>', () => style + '</w:styles>');
      changed = true;
    }
    if (changed) this.pkg.write_(part, xml);
  }

  /**
   * The print area's width, in twips, from the section's own page size and
   * margins — where Word right-aligns a TOC entry's page number, dot-leader
   * tab and all, regardless of the entry's own indent.
   */
  _tocTabPositionTwips() {
    const { body } = this._body();
    const sectPr = mainSectPr(body);
    const sz = sectPr ? /<w:pgSz\b([^>]*)\/>/.exec(sectPr[0]) : null;
    const mar = sectPr ? /<w:pgMar\b([^>]*)\/>/.exec(sectPr[0]) : null;
    const szAttrs = sz ? attrs(sz[1]) : {};
    const marAttrs = mar ? attrs(mar[1]) : {};
    const width = Number(szAttrs['w:w']) || 11906;
    const left = Number(marAttrs['w:left']) || 1440;
    const right = Number(marAttrs['w:right']) || 1440;
    return Math.max(720, width - left - right);
  }

  /**
   * Every heading a table of contents can list, in document order: a
   * top-level paragraph styled Heading1..Heading<levels> with words in it.
   * A heading inside the TOC's own `w:sdt` never reaches this — `paragraphs()`
   * treats a body-level content control as opaque, which is exactly why
   * rebuilding a table of contents never lists its own old entries.
   */
  /**
   * What a paragraph style makes of a paragraph as a heading: 1 to 9, or null.
   * Word's German files call the style's id "berschrift1"; what says it is a
   * heading is its name, "heading 1", or an outline level it has or inherits.
   */
  headingLevel(styleId) {
    if (!styleId) return null;
    const xml = this.pkg.has('word/styles.xml') ? this.pkg.text('word/styles.xml') : '';
    if (this._headingLevelsFor !== xml) {
      const styles = new Map();
      for (const m of xml.matchAll(/<w:style\b([^>]*[^/])>([\s\S]*?)<\/w:style>/g)) {
        const a = attrs(m[1]);
        if ((a['w:type'] ?? 'paragraph') !== 'paragraph' || !a['w:styleId']) continue;
        styles.set(a['w:styleId'], {
          name: /<w:name\b[^>]*\bw:val="([^"]*)"/.exec(m[2])?.[1] ?? '',
          outline: /<w:outlineLvl\b[^>]*\bw:val="(\d+)"/.exec(m[2])?.[1] ?? null,
          based: /<w:basedOn\b[^>]*\bw:val="([^"]*)"/.exec(m[2])?.[1] ?? null,
        });
      }
      const levelOf = (id, seen) => {
        const s = styles.get(id);
        if (!s || seen.has(id)) return null;
        seen.add(id);
        const named = /^heading ([1-9])$/i.exec(s.name);
        if (named) return Number(named[1]);
        if (s.outline !== null) return Number(s.outline) < 9 ? Number(s.outline) + 1 : null;
        return s.based ? levelOf(s.based, seen) : null;
      };
      this._headingLevels = new Map([...styles.keys()].map((id) => [id, levelOf(id, new Set())]));
      this._headingLevelsFor = xml;
    }
    if (this._headingLevels.has(styleId)) return this._headingLevels.get(styleId);
    const plain = /^Heading([1-9])$/.exec(styleId);
    return plain ? Number(plain[1]) : null;
  }

  /** The id of the style Word knows as "toc N", which a file in another language calls something else. */
  _tocStyleId(level) {
    const xml = this.pkg.has('word/styles.xml') ? this.pkg.text('word/styles.xml') : '';
    for (const m of xml.matchAll(/<w:style\b([^>]*[^/])>([\s\S]*?)<\/w:style>/g)) {
      if (new RegExp('<w:name\\b[^>]*\\bw:val="toc ' + level + '"', 'i').test(m[2])) return attrs(m[1])['w:styleId'] ?? 'TOC' + level;
    }
    return 'TOC' + level;
  }

  _headingsForToc(levels) {
    const out = [];
    for (const entry of this.paragraphs()) {
      const p = this.paragraph(entry.index);
      // The field is written with \u, so a paragraph's own outline level counts.
      const own = /<w:outlineLvl\b[^>]*\bw:val="(\d+)"/.exec(p.pPr ?? '');
      const level = own ? (Number(own[1]) < 9 ? Number(own[1]) + 1 : null) : this.headingLevel(p.style);
      if (!level || level > levels) continue;
      const text = entry.text.trim();
      if (!text) continue;
      out.push({ index: entry.index, level, text });
    }
    return out;
  }

  /** Every `_Toc<digits>` bookmark in the body, gone — see `_buildToc`. */
  _stripTocBookmarks() {
    const names = new Set();
    for (const m of this.xml.matchAll(/<w:bookmarkStart\b[^>]*\bw:name="(_Toc\d+)"/g)) names.add(m[1]);
    // A table of figures' own bookmarks are its to rebuild, not this one's.
    const figures = typeof this._figureTables === 'function' ? this._figureTables() : [];
    if (figures.length) {
      const { body } = this._body();
      for (const t of figures) for (const a of body.slice(t.start, t.end).matchAll(/\bw:anchor="(_Toc\d+)"/g)) names.delete(a[1]);
    }
    for (const name of names) this.removeBookmark(name);
  }

  /**
   * One TOC entry's content: the heading's own words, a right tab, and a
   * PAGEREF field for its page — all inside a hyperlink to the heading's
   * `_Toc` bookmark, exactly the shape Word writes (Ctrl+click in the
   * window follows `w:anchor` straight to `gotoBookmark`). `page` undefined
   * or null leaves the field's cached result blank rather than lying with a
   * stale number — correct once Update Table supplies one.
   */
  _tocEntryXml({ text, bookmarkName, page }) {
    const pageText = page === undefined || page === null || page === '' ? '' : String(page);
    const pageField =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> PAGEREF ' + bookmarkName + ' \\h </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      renderRun(null, pageText) +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    return '<w:hyperlink w:anchor="' + esc(bookmarkName) + '" w:history="1">' +
      renderRun(null, text) +
      '<w:r><w:tab/></w:r>' +
      pageField +
      '</w:hyperlink>';
  }

  /**
   * The whole field, begin to end, wrapped the way Word 365 writes a table
   * of contents building block: `w:sdt`/`w:docPartObj`/`w:docPartGallery`
   * "Table of Contents" round a run of TOC1..TOCn paragraphs. A document
   * with no headings gets the one line Word itself shows, "No table of
   * contents entries found.", inside the field so Update Table still finds
   * it.
   *
   * Word puts the outer `TOC` field's begin/separate in the FIRST entry
   * paragraph, ahead of its hyperlink, and the end in the LAST, after —
   * this engine cannot follow it there. Its complex-field reader
   * (`foldComplexFields`, shared with SEQ and REF) matches one begin to the
   * NEAREST end within a paragraph; with the outer begin sharing a
   * paragraph with an entry's own complete PAGEREF field, the nearest end
   * is the PAGEREF's, not the TOC field's own — the match pairs wrong and
   * swallows the entry's hyperlink whole. Giving the begin/separate and the
   * end a bare paragraph of their own, front and back, keeps every
   * paragraph's own field self-contained: still one field, still found and
   * refreshed as one (`_tocSpan`/`updateTableOfContents` read the whole
   * `w:sdt` span, not paragraph by paragraph), just one paragraph wider at
   * each end than Word's own.
   */
  _tocFieldXml(headings, levels, pages) {
    const tabTwips = this._tocTabPositionTwips();
    const instr = ' TOC \\o "1-' + levels + '" \\h \\z \\u ';
    const pPrFor = (level) =>
      '<w:pPr><w:pStyle w:val="' + this._tocStyleId(level) + '"/>' +
      '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="' + tabTwips + '"/></w:tabs>' +
      '<w:rPr><w:noProof/></w:rPr></w:pPr>';
    // The instruction is written raw, not through `esc`: it is a literal this
    // method fully controls (digits, spaces, backslashes and quotes only,
    // never `&`/`<`/`>`), and Word itself writes a field's `"1-3"` unescaped —
    // `w:instrText` is text content, not an attribute value, so quoting it is
    // unnecessary. `_tocSpan`/`tableOfContents` read the level back the same
    // literal way.
    const fieldBegin =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve">' + instr + '</w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
    const fieldEnd = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

    let content;
    if (!headings.length) {
      content = '<w:p>' + pPrFor(1) + fieldBegin + renderRun(null, 'No table of contents entries found.') + fieldEnd + '</w:p>';
    } else {
      const beginPara = '<w:p>' + pPrFor(headings[0].level) + fieldBegin + '</w:p>';
      const endPara = '<w:p>' + pPrFor(headings[headings.length - 1].level) + fieldEnd + '</w:p>';
      const entries = headings.map((h, i) => {
        const entry = this._tocEntryXml({ text: h.text, bookmarkName: h.bookmark, page: pages ? pages[i] : undefined });
        return '<w:p>' + pPrFor(h.level) + entry + '</w:p>';
      }).join('');
      content = beginPara + entries + endPara;
    }
    return '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr>' +
      '<w:sdtContent>' + content + '</w:sdtContent></w:sdt>';
  }

  /**
   * Current headings, freshly bookmarked, as the field's XML — the one place
   * insert and update both build from, so the two can never draw the entries
   * differently. Every existing `_Toc` bookmark is stripped and every current
   * heading remarked in document order: simpler and no less correct than
   * matching old bookmarks to headings that may have moved, been renamed or
   * gone, and it is what makes "update after adding/removing/renaming
   * headings" trustworthy.
   */
  _buildToc(levels, pages) {
    const headings = this._headingsForToc(levels);
    this._stripTocBookmarks();
    let nextId = 100000001;
    const withBookmarks = headings.map((h) => {
      const name = '_Toc' + String(nextId++);
      this._mintBookmark(name, h.index, h.index);
      return { ...h, bookmark: name };
    });
    return { xml: this._tocFieldXml(withBookmarks, levels, pages), count: headings.length };
  }

  /**
   * Where an existing table of contents sits in the body, start to end —
   * the `w:sdt` building block this engine writes, or (a file from an older
   * Word, or one built by hand without the content control) a bare `TOC`
   * complex field found by a balanced scan of `w:fldChar`s, since a PAGEREF
   * field nested in every entry means the first `fldChar` "end" met is an
   * entry's own, not the table's. Null when there is none.
   */
  _tocSpan() {
    const { body } = this._body();
    const sdtRe = /<w:sdt\b[^>]*>(?:(?!<w:sdt\b)[\s\S])*?<w:docPartGallery\b[^>]*\bw:val="Table of Contents"[\s\S]*?<\/w:sdt>/;
    const m = sdtRe.exec(body);
    if (m) return { start: m.index, end: m.index + m[0].length };

    const fldRe = /<w:fldChar\b[^>]*\bw:fldCharType="(begin|end)"[^>]*\/>/g;
    let mm;
    let startIdx = -1;
    while ((mm = fldRe.exec(body))) {
      if (mm[1] !== 'begin') continue;
      const after = mm.index + mm[0].length;
      const nextFld = /<w:fldChar\b/.exec(body.slice(after));
      const window = body.slice(after, nextFld ? after + nextFld.index : after + 300);
      const instr = [...window.matchAll(/<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>/g)].map((x) => unesc(x[1])).join('');
      // A TOC built from captions (`\c`/`\a`) is a table of figures, not this.
      if (/^\s*TOC\b/i.test(instr) && !/\\[ca]\s/.test(instr)) { startIdx = mm.index; break; }
    }
    if (startIdx === -1) return null;
    fldRe.lastIndex = startIdx;
    let depth = 0;
    let endIdx = -1;
    while ((mm = fldRe.exec(body))) {
      if (mm[1] === 'begin') depth += 1;
      else {
        depth -= 1;
        if (depth === 0) { endIdx = mm.index + mm[0].length; break; }
      }
    }
    if (endIdx === -1) return null;
    // '<w:p' alone also finds the field's own '<w:pPr' and cuts the paragraph in two.
    const paraStart = Math.max(body.lastIndexOf('<w:p>', startIdx), body.lastIndexOf('<w:p ', startIdx));
    const paraEndClose = body.indexOf('</w:p>', endIdx);
    return {
      start: paraStart === -1 ? startIdx : paraStart,
      end: paraEndClose === -1 ? endIdx : paraEndClose + '</w:p>'.length,
    };
  }

  /** Every PAGEREF's cached result, in the field's own order — what a plain Update Table (no fresh page map) keeps rather than blanks. */
  _tocCachedPages(spanXml) {
    const out = [];
    for (const m of spanXml.matchAll(/PAGEREF\s+_Toc\d+[^<]*<\/w:instrText>[\s\S]*?<w:fldChar\b[^>]*"separate"[^>]*\/>[\s\S]*?<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)) {
      out.push(unesc(m[1]) || undefined);
    }
    return out;
  }

  /** True when the body carries a table of contents field — for the ribbon's Update Table / Remove Table of Contents buttons. */
  hasTableOfContents() { return this._tocSpan() !== null; }

  /**
   * The table of contents read back — every entry's words, its bookmark and
   * its cached page — for the window and the tests, since the entries live
   * inside an opaque `w:sdt` that `fields()` never reaches.
   */
  tableOfContents() {
    const span = this._tocSpan();
    if (!span) return null;
    const { body } = this._body();
    const xml = body.slice(span.start, span.end);
    const oLevel = /\\o\s+"1-(\d)"/.exec(xml);
    const entries = [];
    for (const m of xml.matchAll(/<w:hyperlink\b[^>]*\bw:anchor="([^"]+)"[^>]*>([\s\S]*?)<\/w:hyperlink>/g)) {
      const inner = m[2];
      const tabIdx = inner.indexOf('<w:tab/>');
      const text = textOf(tabIdx === -1 ? inner : inner.slice(0, tabIdx));
      const pageMatch = /<w:fldChar\b[^>]*"separate"[^>]*\/>[\s\S]*?<w:t\b[^>]*>([\s\S]*?)<\/w:t>/.exec(inner);
      entries.push({ anchor: unesc(m[1]), text, page: pageMatch ? (unesc(pageMatch[1]) || null) : null });
    }
    return { levels: oLevel ? Number(oLevel[1]) : 3, entries };
  }

  /**
   * Insert → Table of Contents, at paragraph `at`: a field, not text — see
   * `_tocFieldXml`. `pages`, aligned with the headings this finds (document
   * order), is the on-screen page of each; omitted, every entry's page is
   * blank until Update Table supplies one.
   */
  insertTableOfContents({ at, levels = 3, pages, edit = false } = {}) {
    const read = (i) => (edit ? this.editParagraph(i) : this.paragraph(i));
    if (!read(at)) throw new Error('no paragraph at index ' + at);
    if (/^x/.test(read(at).container ?? '')) throw new Error('A table of contents cannot go in a text box.');
    this._ensureTocStyles(levels);
    const { xml } = this._buildToc(levels, pages);
    // Read after the build: it puts a bookmark in every heading, so where this
    // paragraph ended before that is inside a heading now, or past it.
    const p = read(at);
    // A cell must end with a paragraph.
    const tail = p.container && /^\s*<\/w:tc>/.test(this._body().body.slice(p.end)) ? '<w:p/>' : '';
    this._spliceBody(p.end, p.end, xml + tail);
    this.dirty = true;
    return this;
  }

  /**
   * References → Update Table (and F9, alongside REF/SEQ — see
   * `refreshRefFields`): the entries rebuilt from the CURRENT headings and
   * their current bookmarks, keeping the field where it was. `pages` fresh
   * from the caller's on-screen pagination wins; without one, each entry
   * keeps the page number it last cached, sliced or padded to the new count
   * — plain F9 must not blank out numbers nobody asked it to forget.
   */
  updateTableOfContents({ pages } = {}) {
    const span = this._tocSpan();
    if (!span) throw new Error('this document has no table of contents to update');
    const { body } = this._body();
    const existing = body.slice(span.start, span.end);
    const oLevel = /\\o\s+"1-(\d)"/.exec(existing);
    const levels = oLevel ? Number(oLevel[1]) : 3;
    const effectivePages = pages || this._tocCachedPages(existing);
    this._ensureTocStyles(levels);
    const { xml } = this._buildToc(levels, effectivePages);
    // Read again: the build changes the bookmarks in the headings before it.
    const now = this._tocSpan();
    this._spliceBody(now.start, now.end, xml);
    this.dirty = true;
    return this;
  }

  /** References → Remove Table of Contents. True when one was there. */
  removeTableOfContents() {
    const span = this._tocSpan();
    if (!span) return false;
    this._spliceBody(span.start, span.end, '');
    this.dirty = true;
    return true;
  }

  // ---- tracked changes -------------------------------------------------------

  /**
   * Accept every tracked change in one paragraph — `editParagraphs()`
   * order, a table cell's own paragraphs addressed exactly as the editor
   * addresses them, not `paragraphs()`'s top-level-only space. An insertion
   * loses its `w:ins` wrapper, keeping the words; a deletion and its
   * `w:delText` are gone outright. True when the paragraph carried a
   * change; false leaves it untouched rather than rewriting for nothing.
   *
   * Regex, not `setEditParagraphRuns`: an accept or reject is a pure
   * strip-the-wrapper edit that never needs the run model at all, and
   * staying off it means this works whether or not a paragraph carrying
   * `w:ins`/`w:del` is one this engine will rebuild from runs (see
   * `_decorate`) — the two are free to evolve apart.
   */
  acceptParagraphChanges(index) {
    return this._resolveParagraphChanges(index, true);
  }

  /**
   * Reject every tracked change in one paragraph: an insertion and its
   * words are gone outright; a deletion's `w:del` wrapper comes off and its
   * `w:delText` runs become ordinary `w:t` again; a change of formatting
   * puts back the properties it recorded — the paragraph as it read before.
   */
  rejectParagraphChanges(index) {
    return this._resolveParagraphChanges(index, false);
  }

  /**
   * Accept (`keep` true) or reject one paragraph's tracked changes: words put
   * in or taken out (`w:ins`/`w:del` around runs), formatting changed
   * (`w:rPrChange`, `w:pPrChange`), and the paragraph mark itself put in or
   * taken out — a self-closing `w:ins`/`w:del` in the mark's own `w:rPr`,
   * as Word writes a paragraph added or joined while tracking. A mark that
   * goes (an inserted one rejected, a deleted one accepted) joins the
   * paragraph to the next, which keeps the next one's properties, as Word
   * does. True when anything changed.
   */
  _resolveParagraphChanges(index, keep, only = null) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (!/<w:(?:ins|del|rPrChange|pPrChange|moveFrom|moveTo)\b/.test(p.xml)) return false;
    // One change only (Accept This Change): the elements carrying its id.
    const mine = (attrsText) => only == null || String(attrs(attrsText || '')['w:id'] ?? '') === String(only);
    const pPrRe = /^(<w:p\b[^>]*>)\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/;
    const head = pPrRe.exec(p.xml);
    let pPr = head?.[2] ?? '';
    let rest = p.xml.slice(head ? head[0].length : 0);
    // The paragraph mark: put in or taken out while tracking.
    const markRe = /<w:(ins|del|moveFrom|moveTo)\b([^>]*)\/>/;
    const markEl = /<w:rPr\b[^>]*>(?:<w:rPrChange\b[\s\S]*?<\/w:rPrChange>|(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>/.exec(pPr)?.[0]?.match(markRe) ?? null;
    // A mark moved away is a mark taken out here; a mark moved in, one put in.
    const mark = markEl && mine(markEl[2]) ? ({ moveFrom: 'del', moveTo: 'ins' }[markEl[1]] ?? markEl[1]) : null;
    if (mark) pPr = pPr.replace(/<w:rPr\b[^>]*>(?:<w:rPrChange\b[\s\S]*?<\/w:rPrChange>|(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>/, (rPr) => rPr.replace(new RegExp(markRe.source, 'g'), ''));
    // The paragraph's own formatting, changed while tracking.
    const pFound = /<w:pPrChange\b([^>]*)>([\s\S]*?)<\/w:pPrChange>/.exec(pPr);
    const pChange = pFound && mine(pFound[1]) ? [pFound[0], pFound[2]] : null;
    if (pChange && keep) pPr = pPr.replace(pChange[0], '');
    else if (pChange) {
      // Rejected: the properties it recorded, with the mark's run properties
      // and a section break kept — the change never holds those.
      const before = /<w:pPr\b[^>]*>([\s\S]*)<\/w:pPr>/.exec(pChange[1])?.[1] ?? '';
      const markProps = /<w:rPr\b[^>]*>(?:<w:rPrChange\b[\s\S]*?<\/w:rPrChange>|(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>/.exec(pPr)?.[0] ?? '';
      const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(pPr)?.[0] ?? '';
      pPr = '<w:pPr>' + before + markProps + sect + '</w:pPr>';
    }
    // Words put in and taken out — the wrappers around runs, never a mark.
    const ins = /<w:ins\b(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/w:ins>/g;
    const del = /<w:del\b(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/w:del>/g;
    rest = keep
      ? rest.replace(ins, (whole, a, inner) => (mine(a) ? inner : whole)).replace(del, (whole, a) => (mine(a) ? '' : whole))
      : rest.replace(ins, (whole, a) => (mine(a) ? '' : whole)).replace(del, (whole, a, inner) => (!mine(a) ? whole : inner
        .replace(/<w:delText\b([^>]*)\/>/g, '<w:t$1/>')
        .replace(/<w:delText\b([^>]*)>/g, '<w:t$1>')
        .replace(/<\/w:delText>/g, '</w:t>')
        // A field taken out keeps its code in delInstrText; put back as a
        // plain instrText or the field comes back with no instruction.
        .replace(/<(\/?)w:delInstrText\b/g, '<$1w:instrText')));
    // Words moved: kept where they went, or put back where they were.
    const movedFrom = /<w:moveFrom\b(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/w:moveFrom>/g;
    const movedTo = /<w:moveTo\b(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/w:moveTo>/g;
    rest = rest
      .replace(movedFrom, (whole, a, inner) => (!mine(a) ? whole : keep ? '' : inner))
      .replace(movedTo, (whole, a, inner) => (!mine(a) ? whole : keep ? inner : ''));
    if (only == null) rest = rest.replace(/<w:move(?:From|To)Range(?:Start|End)\b[^>]*\/>/g, '');
    // Formatting changed: kept as it is now, or put back as it was.
    const fmt = /<w:rPr\b[^>]*>((?:(?!<\/w:rPr>|<w:rPrChange\b)[\s\S])*)<w:rPrChange\b([^>]*)>\s*<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>\s*<\/w:rPrChange>\s*<\/w:rPr>|<w:rPr\b[^>]*>((?:(?!<\/w:rPr>|<w:rPrChange\b)[\s\S])*)<w:rPrChange\b([^>]*)>\s*<w:rPr\b[^>]*\/>\s*<\/w:rPrChange>\s*<\/w:rPr>/g;
    const resolve = (xml) => xml.replace(fmt, (whole, nowA, attrsA, was, nowB, attrsB) => {
      if (!mine(attrsA ?? attrsB)) return whole;
      const props = keep ? (nowA ?? nowB ?? '') : (was ?? '');
      return props.trim() ? '<w:rPr>' + props + '</w:rPr>' : '';
    });
    rest = resolve(rest);
    pPr = resolve(pPr).replace(/<w:rPr\b[^>]*>\s*<\/w:rPr>/, '').replace(/^<w:pPr\b[^>]*>\s*<\/w:pPr>$/, '');
    // One change that is not in this paragraph leaves it as it was.
    if (only != null && head[1] + pPr + rest === p.xml) return false;
    this._spliceBody(p.start, p.end, head[1] + pPr + rest);
    this.dirty = true;
    // A mark that goes joins this paragraph to the next.
    if ((mark === 'ins' && !keep) || (mark === 'del' && keep)) {
      // The last paragraph has no next to join: emptied, it goes, as in Word.
      if (!this.joinParagraphMark(index)) {
        const left = this.editParagraph(index);
        const story = this.editParagraphs().filter((e) => (e.container ?? null) === (left.container ?? null));
        if (left.text === '' && story.length > 1 && story[story.length - 1].start === left.start && !/<w:(?:drawing|pict|object|sectPr)\b/.test(left.xml)) this.removeEditParagraph(index);
      }
    }
    return true;
  }

  /**
   * The paragraph mark between paragraph `index` and the next taken away:
   * the two become one, the next one's properties its own — the mark held
   * them, as in Word. Only paragraphs side by side in the same story join;
   * otherwise nothing moves.
   */
  joinParagraphMark(index) {
    const p = this.editParagraph(index);
    const q = this.editParagraph(index + 1);
    if (!p || !q || (p.container ?? null) !== (q.container ?? null)) return false;
    const { body } = this._body();
    if (body.slice(p.end, q.start).trim()) return false;
    const pPrRe = /^(<w:p\b[^>]*>)\s*(<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/;
    const partsOf = (xml) => {
      if (/^<w:p\b[^>]*\/>$/.test(xml)) return { open: xml.replace(/\/>$/, '>'), pPr: '', runs: '' };
      const h = pPrRe.exec(xml);
      return { open: h[1], pPr: h[2] ?? '', runs: xml.slice(h[0].length).replace(/<\/w:p>$/, '') };
    };
    const a = partsOf(p.xml);
    const b = partsOf(q.xml);
    this._spliceBody(p.start, q.end, b.open + b.pPr + a.runs + b.runs + '</w:p>');
    this.dirty = true;
    return true;
  }

  /**
   * Table rows put in or taken out while tracking — a self-closing `w:ins` or
   * `w:del` in the row's own `w:trPr`, as Word writes a row inserted or
   * deleted with Track Changes on. Accepted, an inserted row keeps itself and
   * loses the mark and a deleted row goes; rejected, the other way about. A
   * table left with no rows goes too, as in Word. The paragraphs' own
   * changes are left to the paragraph pass. True when anything changed.
   */
  _resolveRowChanges(keep) {
    const { body } = this._body();
    if (!/<w:trPr\b[^>]*>(?:(?!<\/w:trPr>)[\s\S])*?<w:(?:ins|del)\b[^>]*\/>/.test(body)) return false;
    // Each row and table by where it opens and closes, nested ones included.
    const spans = (tag) => {
      const out = [];
      const stack = [];
      const re = new RegExp(`<(/?)w:${tag}\\b[^>]*?(/?)>`, 'g');
      for (let m = re.exec(body); m; m = re.exec(body)) {
        if (m[2]) continue;
        if (!m[1]) stack.push({ start: m.index, open: m[0] });
        else if (stack.length) { const s = stack.pop(); out.push({ start: s.start, end: m.index + m[0].length, open: s.open }); }
      }
      return out;
    };
    const edits = [];
    for (const row of spans('tr')) {
      const xml = body.slice(row.start, row.end);
      const trPr = /^<w:tr\b[^>]*>\s*(<w:trPr\b[^>]*>(?:(?!<\/w:trPr>)[\s\S])*?<\/w:trPr>)/.exec(xml);
      const mark = trPr?.[1].match(/<w:(ins|del)\b[^>]*\/>/)?.[1];
      if (!mark) continue;
      const goes = (mark === 'ins' && !keep) || (mark === 'del' && keep);
      if (goes) edits.push({ start: row.start, end: row.end, text: '' });
      else {
        const at = row.start + trPr.index + trPr[0].length - trPr[1].length;
        const cleaned = trPr[1].replace(/<w:(?:ins|del)\b[^>]*\/>/g, '').replace(/^<w:trPr\b[^>]*>\s*<\/w:trPr>$/, '');
        edits.push({ start: at, end: at + trPr[1].length, text: cleaned });
      }
    }
    if (!edits.length) return false;
    // Rows inside a row that goes go with it: only the outermost edit stands.
    edits.sort((a, b) => a.start - b.start || b.end - a.end);
    const kept = [];
    for (const e of edits) if (!kept.some((k) => k.text === '' && e.start >= k.start && e.end <= k.end)) kept.push(e);
    let next = body;
    for (const e of kept.sort((a, b) => b.start - a.start)) next = next.slice(0, e.start) + e.text + next.slice(e.end);
    // A table with no rows left is no table.
    let emptied = true;
    while (emptied) {
      emptied = false;
      const tbls = [];
      const stack = [];
      const re = /<(\/?)w:tbl\b[^>]*?(\/?)>/g;
      for (let m = re.exec(next); m; m = re.exec(next)) {
        if (m[2]) continue;
        if (!m[1]) stack.push(m.index);
        else if (stack.length) tbls.push({ start: stack.pop(), end: m.index + m[0].length });
      }
      for (const t of tbls.sort((a, b) => b.start - a.start)) {
        const inner = next.slice(t.start, t.end);
        if (!/<w:tr\b/.test(inner)) { next = next.slice(0, t.start) + next.slice(t.end); emptied = true; break; }
      }
    }
    this._spliceBody(0, body.length, next);
    this.dirty = true;
    return true;
  }

  /**
   * Accept All and Reject All in the headers, footers, footnotes and
   * endnotes: words put in and taken out, words moved, and formatting changed,
   * as in the body. A paragraph mark tracked there loses its mark without
   * joining paragraphs. True when any part changed.
   */
  /** The headers, footers and notes that hold tracked changes — what Accept All and Reject All will change besides the body. */
  trackedStoryParts() {
    return this.pkg.partNames().filter((name) => /^word\/(?:header|footer|footnotes|endnotes)\d*\.xml$/.test(name)
      && /<w:(?:ins|del|rPrChange|pPrChange|moveFrom|moveTo)\b/.test(this.pkg.text(name)));
  }

  _resolveStoryChanges(keep) {
    let changed = false;
    for (const name of this.trackedStoryParts()) {
      const xml = this.pkg.text(name);
      const next = resolveTrackedXml(xml, keep);
      if (next !== xml) { this.pkg.write_(name, next); changed = true; }
    }
    if (changed) this.dirty = true;
    return changed;
  }

  /** Review → Accept All / Reject All. True when anything in the body changed. */
  acceptAllChanges() {
    return this._resolveAllChanges(true);
  }

  rejectAllChanges() {
    return this._resolveAllChanges(false);
  }

  /**
   * Every tracked change in the body, one entry per change in reading
   * order, for Review → Next and Previous and This Change: words put in or
   * taken out, formatting changed, a paragraph's own formatting changed, and
   * a paragraph mark put in or taken out. Each says where it is in the edit
   * space (`block`, and the text offsets `from` to `to`; a deletion, having
   * no words on the page, is the point where they were), its `kind`
   * ('insert', 'delete', 'format', 'paragraph', 'mark', 'move'), its id,
   * author and date. Runs of one change with the same id are one entry.
   */
  trackedChanges() {
    const trackMeta = (text) => {
      const a = attrs(text);
      return { id: a['w:id'] ?? '', author: a['w:author'] ? unesc(a['w:author']) : '', date: a['w:date'] ?? null };
    };
    const out = [];
    const paras = this.editParagraphs();
    for (let i = 0; i < paras.length; i++) {
      if (!/<w:(?:ins|del|rPrChange|pPrChange|moveFrom|moveTo)\b/.test(paras[i].xml)) continue;
      const p = this._decorate(paras[i]);
      const here = [];
      const byKey = new Map();
      const note = (kind, meta, from, to, extra = {}) => {
        const id = String(meta?.id ?? '');
        const key = kind + ':' + id;
        const had = byKey.get(key);
        if (had) { had.to = Math.max(had.to, to); if (extra.text) had.text = (had.text || '') + extra.text; return; }
        const c = { id, kind, author: meta?.author ?? '', date: meta?.date ?? null, block: i, from, to, ...extra };
        byKey.set(key, c);
        here.push(c);
      };
      let at = 0;
      for (const r of p.runs) {
        const len = r.text.length;
        if (r.ins) note('insert', r.ins, at, at + len);
        if (r.del) note('delete', r.del, at, at, { text: r.del.text ?? '' });
        const fc = r.rPr && r.rPr.includes('<w:rPrChange') ? formatChangeOf(r.rPr) : null;
        if (fc) note('format', fc, at, at + len);
        at += len;
      }
      const pPr = /^<w:p\b[^>]*>\s*(<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>)?/.exec(paras[i].xml)?.[1] ?? '';
      const pc = /<w:pPrChange\b([^>]*)>/.exec(pPr);
      if (pc) note('paragraph', trackMeta(pc[1]), 0, at);
      const mark = /<w:rPr\b[^>]*>(?:<w:rPrChange\b[\s\S]*?<\/w:rPrChange>|(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>/.exec(pPr)?.[0]?.match(/<w:(ins|del)\b([^>]*)\/>/);
      if (mark) note('mark', trackMeta(mark[2]), at, at, { mark: mark[1] === 'ins' ? 'inserted' : 'deleted' });
      for (const m of paras[i].xml.matchAll(/<w:move(From|To)\b(?![^>]*\/>)([^>]*)>/g)) note('move', trackMeta(m[2]), 0, at, { moved: m[1] === 'From' ? 'from' : 'to' });
      here.sort((a, b) => a.from - b.from || a.to - b.to);
      out.push(...here);
    }
    return out;
  }

  /**
   * Review → Accept or Reject This Change: the one change with this id,
   * wherever its parts stand, and nothing else. True when anything changed.
   */
  resolveChange(id, keep) {
    const key = String(id);
    const quoted = key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const carries = new RegExp('<w:(?:ins|del|rPrChange|pPrChange|moveFrom|moveTo)\\b[^>]*\\bw:id="' + quoted + '"');
    let changed = false;
    for (let i = 0; i < this.editParagraphCount();) {
      const p = this.editParagraphs()[i];
      const before = this.editParagraphCount();
      if (carries.test(p.xml) && this._resolveParagraphChanges(i, keep, key)) changed = true;
      if (this.editParagraphCount() === before) i += 1;
    }
    return changed;
  }

  _resolveAllChanges(keep) {
    let changed = this._resolveRowChanges(keep);
    if (this._resolveStoryChanges(keep)) changed = true;
    // A paragraph that joins the next is looked at again: the joined one may carry changes of its own.
    for (let i = 0; i < this.editParagraphCount();) {
      const before = this.editParagraphCount();
      if (this._resolveParagraphChanges(i, keep)) changed = true;
      if (this.editParagraphCount() === before) i += 1;
    }
    return changed;
  }

  // ---- writing -------------------------------------------------------------

  /**
   * Replace the text inside a content control, keeping its properties and the
   * formatting of the run that was there.
   *
   * This is the whole `workspace.docs` binding story: a template author marks
   * the spot in Word, we fill it, and nothing else in their letter is touched.
   */
  setContentControlText(tag, value) {
    const escapedTag = String(tag).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const sdtRe = new RegExp(
      '<w:sdt\\b[^>]*>(?:(?!<w:sdt\\b)[\\s\\S])*?<w:tag\\b[^>]*w:val="' + escapedTag + '"[\\s\\S]*?<\\/w:sdt>',
    );
    const found = sdtRe.exec(this.xml);
    if (!found) throw new Error('no content control tagged "' + tag + '"');

    const sdt = found[0];
    const contentRe = /<w:sdtContent\b[^>]*>([\s\S]*?)<\/w:sdtContent>/;
    const content = contentRe.exec(sdt);
    if (!content) throw new Error('content control "' + tag + '" has no <w:sdtContent>');

    const rPr = firstRunProps(content[1]);
    const replaced = sdt.replace(
      contentRe,
      () => '<w:sdtContent>' + renderRun(rPr, String(value)) + '</w:sdtContent>',
    );
    this.xml = this.xml.replace(sdt, () => replaced);
    this.dirty = true;
    return this;
  }

  /** Fill many at once; unknown tags are reported rather than silently skipped. */
  fillContentControls(values) {
    const known = new Set(this.contentControls().map((c) => c.tag));
    const missing = Object.keys(values).filter((t) => !known.has(t));
    if (missing.length) {
      throw new Error('no content control tagged: ' + missing.join(', ') +
        '; document has: ' + [...known].filter(Boolean).join(', '));
    }
    for (const [tag, value] of Object.entries(values)) this.setContentControlText(tag, value);
    return this;
  }

  /**
   * Replace a top-level paragraph's text, keeping its `w:pPr` and the first
   * run's `w:rPr`.
   *
   * Refuses paragraphs carrying structure we would destroy — a field code, a
   * bookmark, a comment anchor or a content control. Silently flattening those
   * is exactly the damage this whole design exists to avoid, so it is an error
   * rather than a best effort.
   */
  setParagraphText(index, value) {
    const { prefix, body, suffix } = this._body();
    const paragraphs = this.paragraphs();
    const p = paragraphs[index];
    if (!p) throw new Error('no paragraph at index ' + index);

    const structural = ['w:fldSimple', 'w:fldChar', 'w:bookmarkStart', 'w:commentRangeStart', 'w:sdt', 'w:ins', 'w:del'];
    // \b, not a bare prefix: '<w:ins' is the start of '<w:instrText' too.
    const present = structural.filter((tag) => new RegExp('<' + tag + '\\b').test(p.xml));
    if (present.length) {
      throw new Error(
        'paragraph ' + index + ' carries ' + present.join(', ') +
        '; replacing its text would destroy that. Edit the content control or run instead.',
      );
    }

    const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(p.xml);
    const open = /<w:p\b[^>]*?>/.exec(p.xml)[0];
    const rebuilt = open + (pPr ? pPr[0] : '') + renderRun(firstRunProps(p.xml), String(value)) + '</w:p>';

    this.xml = prefix + body.slice(0, p.start) + rebuilt + body.slice(p.end) + suffix;
    this.dirty = true;
    return this;
  }

  // ---- structured paragraph editing --------------------------------------

  /**
   * One paragraph, decomposed into the parts an editor needs.
   *
   * `structural` is the important flag: a paragraph carrying a field code,
   * bookmark, comment anchor or content control cannot be rebuilt from its runs
   * without destroying that structure, so the editor treats it as read-only text
   * and edits the content control instead. Refusing loudly beats flattening a
   * template's intelligence silently.
   */
  paragraph(index) {
    const p = this.paragraphs()[index];
    return p ? this._decorate(p) : null;
  }

  /**
   * One paragraph of the EDIT address space, same decomposition, plus its
   * `container`. This is what the editor's backend reads: `paragraph(index)`
   * above keeps addressing prose only, for the callers that predate editable
   * tables.
   */
  editParagraph(index) {
    const p = this.editParagraphs()[index];
    return p ? this._decorate(p) : null;
  }

  editParagraphCount() { return this.editParagraphs().length; }

  _decorate(p) {
    // w:txbxContent left the list the day a text box became editable: a
    // rebuild keeps the run that holds a box whole (`_keptParts`), so
    // the paragraph that anchors one is typed in like any other. What the
    // tests below look for is the paragraph's OWN XML — a field in a box's
    // words is the box's, not the anchor's.
    // A note reference is NOT on the list: it is a run of its own with one
    // character of text, and the rebuild writes the element back from it.
    // w:bookmarkStart left the list 2026-09-24: the rebuilders now carry a
    // paragraph's bookmark marks through via `_leadFragments`/`_keptParts`
    // (see those), so a bookmarked paragraph no longer has to go read-only.
    // w:fldSimple left the list the same day a REF field needed one: parseRuns
    // now reads a simple field as ONE run carrying `field`, and renderRuns
    // writes the `<w:fldSimple>` wrapper back from it — see runs.js. A
    // COMPLEX field (`w:fldChar` begin/separate/end, `w:instrText`) is not
    // this lucky: its result is split across several runs with no single one
    // to own the wrapper, so it stays structural.
    // w:ins and w:del left the list the day recording tracked changes was
    // built: parseRuns/renderRuns now carry an insertion or a deletion as a
    // run of their own (runs.js's `flatInsRuns`/`flatDelRuns`, the ins/del
    // counterpart of a hyperlink's group wrapper), so a paragraph mid-review
    // rebuilds like any other — typing beside somebody's tracked change no
    // longer has to wait for it to be resolved first. Its tracked state is
    // still summarised below for the margin and the Reviewing Pane.
    const ownXml = p.xml.includes('<w:txbxContent') ? stripTextBoxes(p.xml) : p.xml;
    // A tracked move (`w:moveFrom`/`w:moveTo`) is not in the run model: its
    // moved-away words would read as words still there, and a rebuild would
    // put them back — so the paragraph stays as Word wrote it until the move
    // is accepted or rejected.
    // A field or a control inside a deletion is a deletion's to keep whole (runs.js flatDelRuns): it locks nothing.
    const notDeleted = ownXml.replace(/<w:del\b(?![^>]*\/>)[^>]*>[\s\S]*?<\/w:del>/g, '');
    const structural = ['w:fldChar', 'w:commentRangeStart', 'w:sdt', 'w:moveFrom', 'w:moveTo']
      .filter((tag) => new RegExp('<' + tag + '\\b').test(tag === 'w:fldChar' || tag === 'w:sdt' ? notDeleted : ownXml))
      // Mail merge fields are complex fields too, and a letter is made of
      // them — "Dear «FirstName»," must stay a line a person can type in.
      // When every complex field in the paragraph is a whole merge field at
      // its top level, each is one run the rebuild writes back verbatim
      // (runs.js `foldMergeFields`), so the paragraph is not locked.
      .filter((tag) => tag !== 'w:fldChar' || !mergeFieldsOnly(p.xml))
      // A citation's content control is a field the model owns as a run too.
      .filter((tag) => tag !== 'w:sdt' || !foldsToRuns(p.xml, 'w:sdt'))
      // A comment's range marks between the runs are the model's own since
      // comments were anchored to words (runs.js `comments`); only one
      // inside a link, a tracked change or a field still locks the paragraph.
      .filter((tag) => tag !== 'w:commentRangeStart' || !commentMarksAtTop(ownXml));
    // A paragraph INSIDE a body-level content control carries no sdt tag of
    // its own; it is read-only for the same reason one that does is.
    if (p.inSdt && !structural.includes('w:sdt')) structural.push('w:sdt');
    // The paragraph's OWN words: a text box's are the box's (`textBoxes`
    // below), not the anchor's — counted once, drawn once.
    // Its properties are its own too: an anchor with no `w:pPr` must not
    // take the first one inside its box for its own.
    const own = ownXml;
    // Form fields fold to one character each; a picture control's picture is the field's, not the paragraph's.
    const hasControls = /<w:sdt\b|FORM(?:TEXT|CHECKBOX|DROPDOWN)/.test(own);
    const unfielded = hasControls ? foldControls(own).xml : own;
    const pPr = /<w:pPr\b[^>]*>(?:<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(own);
    // How the paragraph is formatted now: a tracked change's record of before (w:pPrChange) is not it.
    const now = pPr ? pPr[0].replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/, '') : null;
    const style = /<w:pStyle\b[^>]*w:val="([^"]*)"/.exec(now ?? '');
    // `open` is normalised to a real opening tag: a self-closing `<w:p/>` (an
    // empty cell, a blank line) must not be used as a prefix and then closed
    // AGAIN by the rebuilders — `<w:p/>…</w:p>` is how typing into a fresh
    // table cell once produced XML no scan could read.
    const rawOpen = /<w:p\b[^>]*?>/.exec(p.xml)?.[0] ?? '<w:p>';
    return {
      index: p.index,
      container: p.container ?? null,
      ...(p.hiddenCell ? { hiddenCell: true } : {}),
      ...(p.gridPx ? { gridPx: p.gridPx, tableWidth: p.tableWidth ?? null } : {}),
      ...(p.cellSpan > 1 ? { cellSpan: p.cellSpan } : {}),
      ...(p.rowHeightPx ? { rowHeightPx: p.rowHeightPx, rowRule: p.rowRule } : {}),
      ...(p.tableLook ? { tableLook: p.tableLook } : {}),
      ...(p.cellVAlign ? { cellVAlign: p.cellVAlign } : {}),
      ...(p.rowHeader ? { rowHeader: true } : {}),
      ...(p.tableBorders ? { tableBorders: p.tableBorders } : {}),
      ...(p.cellBorders ? { cellBorders: p.cellBorders } : {}),
      ...(p.cellFill ? { cellFill: p.cellFill } : {}),
      ...(p.tableStyle ? { tableStyle: p.tableStyle } : {}),
      ...(p.cellDirection ? { cellDirection: p.cellDirection } : {}),
      ...(p.rowCantSplit ? { rowCantSplit: true } : {}),
      ...(p.tableAlt ? { tableAlt: p.tableAlt } : {}),
      xml: p.xml,
      start: p.start,
      end: p.end,
      // A form field is one character of the words, as the runs read it (forms.js).
      text: hasControls ? textOf(withControlsAsMarks(own)) : own === p.xml ? p.text : textOf(own),
      open: rawOpen.endsWith('/>') ? rawOpen.replace(/\/>$/, '>') : rawOpen,
      pPr: pPr ? pPr[0] : null,
      style: style ? style[1] : null,
      // An explicit page break is the author's instruction, not a suggestion —
      // the paginator must not decide it knows better.
      // A section break before it — Next Page, Odd or Even — is one too: a
      // merged letter's records each start a page that way.
      pageBreakBefore: PAGE_BREAK_BEFORE.test(now ?? '') || EXPLICIT_BREAK.test(p.xml) || (p.container == null && this._sectionStarts().has(p.start)),
      ...(p.container == null && paragraphSectionBreak(now) ? { sectionBreak: paragraphSectionBreak(now).type } : {}),
      keepNext: KEEP_NEXT.test(now ?? ''),
      keepLines: KEEP_LINES.test(now ?? ''),
      // A drop cap rides the same way — a paragraph property the paginator
      // and the painter both read straight off the block, not something
      // they have to ask the format layer for.
      dropCap: readDropCap(now ?? ''),
      // Layout → Hyphenation leaves this paragraph whole.
      ...(/<w:suppressAutoHyphens\b(?![^>]*w:val="(?:0|false)")/.test(now ?? '') ? { noHyphens: true } : {}),
      // Right to left (w:bidi), or a right-to-left style turned back.
      ...(readBidi(now) !== null ? { rtl: readBidi(now) } : {}),
      // A frame placed on the page: drawn there, out of the flow.
      ...(p.container == null && readFrame(now ?? '') ? { frame: readFrame(now) } : {}),
      // Direct paragraph spacing, if the paragraph sets any — the paginator
      // lets it beat the style's spacing, exactly as Word does.
      spacing: readDirectSpacing(now ?? ''),
      // Direct alignment and indent, the same rule: the paragraph's own `w:jc`
      // and `w:ind` beat the style's. Alignment stays in the docx vocabulary
      // ('both', 'end') — the same one table cells and resolved styles carry,
      // so the painter learns each spelling exactly once.
      align: (() => {
        const jc = /<w:jc\b[^>]*w:val="([^"]*)"/.exec(now ?? '');
        return jc ? jc[1] : null;
      })(),
      indentPx: (() => {
        const ind = /<w:ind\b([^>]*?)\/?>/.exec(now ?? '');
        if (!ind) return null;
        const left = /\bw:left="(-?\d+)"/.exec(ind[1]) || /\bw:start="(-?\d+)"/.exec(ind[1]);
        return left ? twipsToPx(Number(left[1])) : null;
      })(),
      // Tab stops, shading, borders and the other indents — direct formatting
      // the page draws. Null when the paragraph sets none of them.
      decor: readParagraphDecor(now ?? ''),
      // A list paragraph names its numbering; the LABEL is computed by the view,
      // because "3." depends on the two list items before it, not on this XML.
      // A paragraph whose style is linked to a list (a heading numbered
      // 1, 1.1) is in it by its style; its own numId 0 takes it out.
      numbering: (() => {
        const numPr = /<w:numPr\b[^>]*>([\s\S]*?)<\/w:numPr>/.exec(now ?? '');
        const linked = this.styleNumbering()[style ? style[1] : ''] ?? null;
        if (!numPr) return linked;
        const numId = /<w:numId\b[^>]*w:val="([^"]*)"/.exec(numPr[1]);
        const ilvl = /<w:ilvl\b[^>]*w:val="([^"]*)"/.exec(numPr[1]);
        if (numId?.[1] === '0') return null;
        if (!numId) return linked && ilvl ? { ...linked, level: Number(ilvl[1]) || 0 } : linked;
        return { numId: numId[1], level: Number(ilvl?.[1] ?? 0) || 0 };
      })(),
      images: this._paragraphImages(unfielded),
      // Charts and shapes, RAW — the xml and the box, no interpretation.
      // This layer is format-only; turning a chart part into something
      // paintable is the doc-view backend's job, with @rutba/drawing.
      ...((() => {
        const drawings = this._paragraphRichDrawings(own);
        return drawings.length ? { drawings } : {};
      })()),
      // Text boxes anchored in this paragraph, their paragraphs read the way
      // the body's are — a cover page is nothing but these.
      ...((() => {
        const textBoxes = this._paragraphTextBoxes(p.xml, p.start);
        return textBoxes.length ? { textBoxes } : {};
      })()),
      // Groups anchored here: each one's members, placed in its box.
      ...((() => {
        const groups = p.xml.includes('wordprocessingGroup') ? this._paragraphGroups(p.xml, p.start) : [];
        return groups.length ? { groups } : {};
      })()),
      // A paragraph in a text box knows its box and the paragraph anchoring it.
      ...(p.box ? { box: p.box } : {}),
      ...(p.inSdt ? { inSdt: true } : {}),
      runs: parseRuns(own),
      structural: structural.length > 0,
      structuralTags: structural,
      // Tracked changes, summarised for the margin: who touched this
      // paragraph, how many times, and what a deletion removed — so the
      // review is VISIBLE here even though resolving it belongs to Word.
      tracked: (() => {
        if (!/<w:(ins|del|rPrChange|pPrChange|moveFrom|moveTo)\b/.test(p.xml)) return null;
        const authors = new Set();
        let inserted = 0;
        let deleted = 0;
        let formatted = 0;
        let moved = 0;
        for (const m of p.xml.matchAll(/<w:move(?:From|To)\b(?![^>]*\/>)([^>]*)>/g)) {
          moved += 1;
          const a = attrs(m[1]);
          if (a['w:author']) authors.add(unesc(a['w:author']));
        }
        const removals = [];
        // Words put in and taken out — the wrappers around runs.
        for (const m of p.xml.matchAll(/<w:(ins|del)\b(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/w:\1>/g)) {
          const a = attrs(m[2]);
          if (a['w:author']) authors.add(unesc(a['w:author']));
          if (m[1] === 'ins') inserted += 1;
          else {
            deleted += 1;
            for (const t of m[3].matchAll(/<w:delText\b[^>]*>([\s\S]*?)<\/w:delText>/g)) removals.push(unesc(t[1]));
          }
        }
        // The paragraph mark put in or taken out, and formatting changed.
        const mark = /<w:(ins|del)\b([^>]*)\/>/.exec(p.xml);
        if (mark) authors.add(unesc(attrs(mark[2])['w:author'] ?? ''));
        for (const m of p.xml.matchAll(/<w:(?:rPrChange|pPrChange)\b([^>]*)>/g)) {
          formatted += 1;
          const a = attrs(m[1]);
          if (a['w:author']) authors.add(unesc(a['w:author']));
        }
        authors.delete('');
        return {
          inserted,
          deleted,
          ...(formatted ? { formatted } : {}),
          ...(moved ? { moved } : {}),
          ...(mark ? { mark: mark[1] === 'ins' ? 'inserted' : 'deleted' } : {}),
          authors: [...authors],
          deletedText: removals.join('').slice(0, 200) || null,
        };
      })(),
    };
  }

  paragraphCount() { return this.paragraphs().length; }

  _spliceBody(start, end, replacement) {
    const { prefix, body, suffix } = this._body();
    const next = body.slice(0, start) + replacement + body.slice(end);
    this.xml = prefix + this._syncTextBoxFallback(next, start) + suffix;
    this.dirty = true;
  }

  /**
   * An edit inside a text box's words, in the DrawingML Word 2010 reads,
   * leaves the VML twin an older Word reads showing the old words; the twin
   * is written again from the box whenever that happens, so the two agree.
   * An edit anywhere else costs one backwards search.
   */
  _syncTextBoxFallback(body, at) {
    const open = body.lastIndexOf('<w:txbxContent', at);
    if (open < 0 || body.lastIndexOf('</w:txbxContent>', at) > open) return body;
    const ac = body.lastIndexOf('<mc:AlternateContent', open);
    if (ac < 0 || body.lastIndexOf('</mc:AlternateContent>', open) > ac) return body;
    const acEnd = body.indexOf('</mc:AlternateContent>', open);
    if (acEnd < 0) return body;
    const unit = body.slice(ac, acEnd);
    if (unit.indexOf('<mc:AlternateContent', 1) >= 0) return body; // a box holding another: left alone
    const choice = /<mc:Choice\b[^>]*>([\s\S]*?)<\/mc:Choice>/.exec(unit);
    const fb = /<mc:Fallback\b[^>]*>[\s\S]*<\/mc:Fallback>/.exec(unit);
    if (!choice || !fb || fb.index < choice.index || !fb[0].includes('<w:txbxContent')) return body;
    if (ac + choice.index + choice[0].length < open) return body; // the edit was in the twin itself
    let twin;
    try { twin = fallbackFor(choice[1], this.themeColours()); } catch { return body; }
    return body.slice(0, ac) + unit.slice(0, fb.index) + '<mc:Fallback>' + twin + '</mc:Fallback>' + unit.slice(fb.index + fb[0].length) + body.slice(acEnd);
  }

  _assertEditable(p, what) {
    if (!p) throw new Error('no paragraph at that index');
    if (p.structural) {
      throw new Error(
        'paragraph ' + p.index + ' carries ' + p.structuralTags.join(', ') +
        '; ' + what + ' would destroy that. Edit the content control instead.',
      );
    }
  }

  /**
   * What a paragraph rebuild must NOT throw away.
   *
   * The rebuilders below reassemble a paragraph as `open + pPr + text runs`,
   * and for a long time that was the whole story — until a paragraph carrying
   * an inline image met a keystroke: the drawing run has no `<w:t>`, the text
   * runs were all that was rebuilt, and the company logo silently left the
   * file. So every rebuild now carries the KEPT fragments too:
   *
   *   - a top-level run with no text (a drawing, an explicit `w:br` page
   *     break) survives whole;
   *   - a drawing/object/pict nested INSIDE a text run is lifted into its own
   *     run — the text half is being rewritten, the picture half must not go
   *     with it;
   *   - any other top-level child (a proofErr range) rides along verbatim —
   *     an equation no longer does: it is a run of the model's own, written
   *     in place. Structural paragraphs never reach a rebuild, so bookmarks
   *     and field codes are not this method's problem.
   *
   * What stood before the paragraph's first words stays before them (a page
   * break at the head of a title). The rest is appended AFTER the text runs.
   * For an inline image that
   * can move it within the paragraph's XML — an accepted simplification that
   * matches the painter, which has always drawn images as a block under the
   * paragraph's text rather than at their inline position.
   */
  _keptParts(p) {
    if (/^<w:p\b[^>]*\/>$/.test(p.xml)) return { before: '', after: '' };
    const openRaw = /<w:p\b[^>]*?>/.exec(p.xml)[0];
    // Form fields are runs the model owns whole (forms.js), bookmarks round them and all.
    const inner = foldControls(p.xml.slice(openRaw.length, p.xml.length - '</w:p>'.length)).xml;

    // Top-level children, depth-aware: a run wraps arbitrary subtrees and a
    // flat regex would mistake grandchildren for siblings.
    const kept = [];
    const first = [];
    let words = false; // has anything the model writes back been passed yet
    const keep = (piece, atHead = !words) => (atHead ? first : kept).push(piece);
    const re = /<([A-Za-z0-9]+:[A-Za-z0-9]+)\b[^>]*?(\/?)>|<\/([A-Za-z0-9]+:[A-Za-z0-9]+)\s*>/g;
    let depth = 0;
    let start = -1;
    let tag = null;
    let m;
    const push = (childTag, chunk) => {
      if (childTag === 'w:rutbaControl') words = true;
      if (childTag === 'w:pPr' || childTag === 'w:rutbaControl') return;
      // A bookmarkStart is pulled out to `_leadFragments` instead, and pinned
      // at the paragraph's own start rather than wherever it happened to
      // sit — see that method.
      if (childTag === 'w:bookmarkStart') return;
      // So is the start of a region anyone may edit under Restrict Editing:
      // pinned at the paragraph's start, it keeps the paragraph's first words
      // inside the region however the paragraph is rebuilt.
      if (childTag === 'w:permStart') return;
      // A comment's range marks are written back round the runs that carry
      // the comment (runs.js `commentMarkPlan`); kept here too, the range
      // would close twice.
      if (childTag === 'w:commentRangeStart' || childTag === 'w:commentRangeEnd') return;
      // An equation is a run the model OWNS since equations were read (a
      // character of the text, written back verbatim by renderRuns) — kept
      // here as well, it would be written twice.
      if (childTag === 'm:oMath' || childTag === 'm:oMathPara') { words = true; return; }
      // A mail merge field's runs — begin, instruction, separate, end — are a
      // field the model owns as one run and writes back whole (runs.js
      // `foldMergeFields`); kept here too, each field would be written twice.
      // A run holding a text box — its `<w:t>`s are the BOX's words, not the
      // paragraph's (parseRuns reads the paragraph with them stripped) — is
      // kept whole: the drawing, its VML twin and the box's paragraphs.
      if (/<w:txbxContent\b/.test(chunk)) { keep(chunk); return; }
      if (/<w:(?:fldChar|instrText)\b/.test(chunk)) { words = true; return; }
      // A tracked insertion or deletion is the model's own — parseRuns reads
      // each of its runs with its `ins` or `del`, renderRuns writes the
      // wrapper back — so keeping it here too wrote it twice: a deletion,
      // whose words are `w:delText` rather than `w:t`, came back once more at
      // the paragraph's end with every keystroke. Only a picture inside one,
      // which a run of words cannot hold, is lifted out, still wrapped.
      if (childTag === 'w:ins' || childTag === 'w:del') {
        const pictures = [...chunk.matchAll(/<w:(drawing|object|pict)\b[^>]*(?:\/>|>[\s\S]*?<\/w:\1>)/g)].map((sub) => '<w:r>' + sub[0] + '</w:r>');
        if (pictures.length) keep(/^<w:(?:ins|del)\b[^>]*>/.exec(chunk)[0] + pictures.join('') + '</' + childTag + '>');
        words = true;
        return;
      }
      // The rule is about CONTENT, not tag names: a chunk carrying `<w:t>`
      // anywhere is text the model owns — parseRuns read it and the rebuild
      // rewrites it — so keeping the chunk whole would DOUBLE the text (a
      // `w:ins` wrapper did exactly that before this rule; those paragraphs
      // are structural now, and this stays as the defence in depth). Only
      // what a rewrite cannot express is lifted out. A chunk with no text
      // (a page break run, a hyperlink wrapping only an image, a proofErr
      // marker) survives verbatim.
      // A tab, a line break and a carriage return are text too: parseRuns
      // reads each as a character and renderRuns writes it back. A run of
      // only `<w:tab/>` was kept here as well, so every keystroke in the
      // Letter template's address line wrote its tab once more, and saved
      // them (2.17.1). A page or column break is not text (runs.js
      // `LAYOUT_BREAK`), so it is lifted out like a picture.
      if (/<w:t\b|<w:softHyphen\s*\/>|<w:noBreakHyphen\s*\/>|<w:sym\b|<w:tab\s*\/>|<w:(?:br|cr)\b/.test(chunk.replace(LAYOUT_BREAKS, ''))) {
        // Inside one run too: a page break written ahead of the words stays ahead.
        const wordAt = chunk.search(/<w:t\b|<w:softHyphen\s*\/>|<w:noBreakHyphen\s*\/>|<w:sym\b|<w:tab\s*\/>|<w:(?:br|cr)\b(?![^>]*\bw:type="(?:page|column)")/);
        const head = (sub) => !words && sub.index < wordAt;
        for (const sub of chunk.matchAll(/<w:(drawing|object|pict)\b[^>]*(?:\/>|>[\s\S]*?<\/w:\1>)/g)) {
          keep('<w:r>' + sub[0] + '</w:r>', head(sub));
        }
        for (const sub of chunk.matchAll(LAYOUT_BREAKS)) keep('<w:r>' + sub[0] + '</w:r>', head(sub));
        words = true;
      } else if (/<w:(?:footnote|endnote)Reference\b/.test(chunk)) {
        // A note reference is a run the model OWNS — one character of text,
        // written back by renderRuns from the run that carries it. Keeping
        // the chunk too put a second reference at the end of the paragraph.
        words = true;
      } else {
        keep(chunk);
      }
    };
    while ((m = re.exec(inner))) {
      if (m[1]) {
        if (m[2] === '/') {
          if (depth === 0) push(m[1], m[0]);
        } else if (depth === 0) {
          start = m.index;
          tag = m[1];
          depth = 1;
        } else {
          depth += 1;
        }
      } else if (m[3] && depth > 0) {
        depth -= 1;
        if (depth === 0) {
          push(tag, inner.slice(start, m.index + m[0].length));
          start = -1;
          tag = null;
        }
      }
    }
    return { before: first.join(''), after: kept.join('') };
  }

  /**
   * A paragraph's own `w:bookmarkStart` marks — top-level ones, siblings of
   * its runs rather than something a run wraps. Word can plant one mid-
   * paragraph; a rebuild from runs has no run to hang it inside of, so every
   * one of them is pinned right after `w:pPr` instead, ahead of the text.
   * That widens a mid-paragraph mark to the paragraph's own start the first
   * time the paragraph is edited — the honest cost of a bookmarked paragraph
   * staying editable rather than going read-only forever.
   */
  _leadFragments(p) {
    if (/^<w:p\b[^>]*\/>$/.test(p.xml)) return '';
    const openRaw = /<w:p\b[^>]*?>/.exec(p.xml)[0];
    const inner = foldControls(p.xml.slice(openRaw.length, p.xml.length - '</w:p>'.length)).xml;
    const kept = [];
    const re = /<([A-Za-z0-9]+:[A-Za-z0-9]+)\b[^>]*?(\/?)>|<\/([A-Za-z0-9]+:[A-Za-z0-9]+)\s*>/g;
    let depth = 0;
    let m;
    while ((m = re.exec(inner))) {
      if (m[1]) {
        if (m[2] === '/') {
          if (depth === 0 && (m[1] === 'w:bookmarkStart' || m[1] === 'w:permStart')) kept.push(m[0]);
        } else {
          depth += 1;
        }
      } else if (m[3] && depth > 0) {
        depth -= 1;
      }
    }
    return kept.join('');
  }

  _setRuns(p, runs, carry = null) {
    const comments = this._commentMarksFor(p.start, p.end, runs, p.xml, carry);
    const parts = this._keptParts(p);
    const rebuilt = p.open + (p.pPr ?? '') + this._leadFragments(p) + parts.before + renderRuns(runs, comments ? { comments } : null) + parts.after + '</w:p>';
    this._spliceBody(p.start, p.end, rebuilt);
  }

  /**
   * Where a rebuilt paragraph's comment marks go (runs.js `commentMarkPlan`),
   * from where the same comments' marks stand in the rest of the body: a
   * range that began in an earlier paragraph has its start there, one that
   * goes on has its end later, and runs carrying a comment whose marks both
   * stand elsewhere (words copied from it) are not in its range. `carry`
   * adds ids that go on past this paragraph (`noEnd`) or began before it
   * (`noStart`), for a range being made or a paragraph being split.
   * Null when the paragraph has no comment ranges at all.
   */
  _commentMarksFor(start, end, runs, ownXml, carry = null) {
    const ids = new Set();
    for (const r of runs) for (const id of r.comments || []) ids.add(String(id));
    const marked = new Set([...String(ownXml).matchAll(COMMENT_MARKS)].map((m) => m[2]));
    for (const id of marked) ids.add(id);
    // A range being made keeps its mark here even with no words of this paragraph in it.
    for (const id of [...(carry?.noStart || []), ...(carry?.noEnd || [])]) { ids.add(String(id)); marked.add(String(id)); }
    if (!ids.size) return null;
    const { body } = this._body();
    const noStart = new Set((carry?.noStart || []).map(String));
    const noEnd = new Set((carry?.noEnd || []).map(String));
    const strip = new Set();
    for (const id of ids) {
      const quoted = id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const sides = (kind) => [...body.matchAll(new RegExp('<w:commentRange' + kind + '\\b[^>]*?\\bw:id="' + quoted + '"', 'g'))]
        .filter((m) => m.index < start || m.index >= end)
        .map((m) => (m.index < start ? 'before' : 'after'));
      const s = sides('Start');
      const e = sides('End');
      if (s.includes('after') || e.includes('before')) { strip.add(id); continue; }
      if (s.includes('before')) noStart.add(id);
      if (e.includes('after')) noEnd.add(id);
    }
    return { noStart, noEnd, strip, marked };
  }

  _split(p, runIndex, offset) {
    const before = [];
    const after = [];
    p.runs.forEach((run, i) => {
      if (i < runIndex) before.push(run);
      else if (i > runIndex) after.push(run);
      else {
        // A note reference, a field, a form field, a symbol or a deletion is
        // one thing whatever its text: it goes to one side, never to both.
        if (run.noteRef || run.noteMark || run.field || run.control || run.del || run.sym) (offset <= 0 ? after : before).push(run);
        else {
          before.push({ ...run, text: run.text.slice(0, offset) });
          after.push({ ...run, text: run.text.slice(offset) });
        }
      }
    });
    // The kept fragments — and the paragraph's own bookmark marks — stay with
    // the FIRST half: a split is Enter at the caret, and neither the image
    // nor the bookmark the paragraph carried follows the caret onto the new
    // line.
    // Except the end of an editable region: Enter inside the region's last
    // paragraph makes a new last paragraph, which is still inside, as in Word.
    const parts = this._keptParts(p);
    const ends = (parts.before + parts.after).match(/<w:permEnd\b[^>]*\/>/g) || [];
    // A comment's range cut by the split runs on from the first half into the second.
    const plan = this._commentMarksFor(p.start, p.end, p.runs, p.xml);
    let firstMarks = null;
    let secondMarks = null;
    if (plan) {
      const carried = (runs) => new Set(runs.filter((r) => r.text !== '').flatMap((r) => (r.comments || []).map(String)));
      const inFirst = carried(before);
      const inSecond = carried(after);
      const across = [...inFirst].filter((id) => inSecond.has(id));
      firstMarks = { ...plan, noEnd: new Set([...plan.noEnd, ...across]) };
      secondMarks = { ...plan, noStart: new Set([...plan.noStart, ...across]), marked: new Set() };
    }
    // A section break belongs to the paragraph's mark, which goes with the second half.
    const first = p.open + pPrWithSection(p.pPr, null) + this._leadFragments(p) + parts.before.replace(/<w:permEnd\b[^>]*\/>/g, '') + renderRuns(before, firstMarks ? { comments: firstMarks } : null) + parts.after.replace(/<w:permEnd\b[^>]*\/>/g, '') + '</w:p>';
    const second = p.open + (p.pPr ?? '') + renderRuns(after, secondMarks ? { comments: secondMarks } : null) + ends.join('') + '</w:p>';
    this._spliceBody(p.start, p.end, first + second);
  }

  _merge(p, next) {
    this._assertEditable(p, 'merging it');
    this._assertEditable(next, 'merging into it');
    // Adjacent in the LIST is not adjacent in the FILE: a table or a block
    // content control can sit between two paragraphs of the same address
    // space, and splicing across it would delete it silently. That is the
    // exact damage this design exists to refuse — before this guard, a
    // backspace at the start of the paragraph after a table swallowed the
    // whole table.
    const { body } = this._body();
    if (/\S/.test(body.slice(p.end, next.start))) {
      throw new Error(
        'these paragraphs have content between them (a table or a content control); merging would delete it',
      );
    }
    const runs = [...p.runs, ...next.runs];
    const comments = this._commentMarksFor(p.start, next.end, runs, p.xml + next.xml);
    // The mark that goes takes its section break with it, as in Word; the mark
    // that stays keeps its own. What came before the next paragraph's words
    // stays before them only when no words of this one are in the way.
    const a = this._keptParts(p);
    const b = this._keptParts(next);
    const clear = !p.runs.some((r) => r.text !== '' || r.del);
    const merged = p.open + pPrWithSection(p.pPr, SECTION_IN_PPR.exec(next.pPr ?? '')?.[0] ?? null)
      + this._leadFragments(p) + a.before + this._leadFragments(next) + (clear ? b.before : '')
      + renderRuns(runs, comments ? { comments } : null)
      + a.after + (clear ? '' : b.before) + b.after
      + '</w:p>';
    this._spliceBody(p.start, next.end, merged);
  }

  /** Replace a paragraph's runs, keeping its opening tag and `w:pPr`. */
  setParagraphRuns(index, runs) {
    const p = this.paragraph(index);
    this._assertEditable(p, 'replacing its runs');
    this._setRuns(p, runs);
    return this;
  }

  /**
   * Split a paragraph at a run/offset boundary — what Enter does.
   * The new paragraph inherits the original's `w:pPr`, so pressing Enter in a
   * list item produces another list item.
   */
  splitParagraph(index, runIndex, offset) {
    const p = this.paragraph(index);
    this._assertEditable(p, 'splitting it');
    this._split(p, runIndex, offset);
    return this;
  }

  /** Merge a paragraph with the one after it — what Backspace at offset 0 does. */
  mergeWithNext(index) {
    this._merge(this.paragraph(index), this.paragraph(index + 1));
    return this;
  }

  /** Insert a new paragraph after `index`, inheriting its paragraph properties. */
  /**
   * Whole paragraphs given as their XML — a building block's — put in after
   * paragraph `index`, or before the first when `index` is -1. Returns how
   * many went in. They are taken as given: fitting them to this document is
   * the caller's (see blocks.js).
   */
  insertParagraphsXml(index, xmls = [], { before = false } = {}) {
    const list = xmls.filter((x) => /^<w:p\b[\s\S]*<\/w:p>$/.test(String(x)));
    if (!list.length) return 0;
    const p = this.editParagraph(Math.max(0, index));
    if (!p) throw new Error('no paragraph at index ' + index);
    const at = index < 0 || before ? p.start : p.end;
    this._spliceBody(at, at, list.join(''));
    return list.length;
  }

  insertParagraphAfter(index, runs = [], { inheritStyle = true } = {}) {
    const p = this.paragraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const added = p.open + (inheritStyle ? pPrWithSection(p.pPr, null) : '') + renderRuns(runs) + '</w:p>';
    this._spliceBody(p.end, p.end, added);
    return this;
  }

  removeParagraph(index) {
    const p = this.paragraph(index);
    this._assertEditable(p, 'removing it');
    if (this.paragraphCount() <= 1) throw new Error('a document must keep at least one paragraph');
    this._spliceBody(p.start, p.end, '');
    return this;
  }

  /**
   * A run of body paragraphs in the order of their words — Home → Sort:
   * A to Z or Z to A, numbers in their order and case set aside, as Word's
   * sort does for paragraphs of text. Each paragraph moves whole, its look
   * with it. The run must be body paragraphs with nothing else between
   * them: not a table's cells, which the table sorts by its own rows.
   */
  sortParagraphs(from, to, { descending = false } = {}) {
    const ps = [];
    for (let i = from; i <= to; i++) {
      const p = this.editParagraph(i);
      if (!p) throw new Error('no paragraph at index ' + i);
      if (p.container) throw new Error("Sort works on the body's paragraphs; a table sorts by its own rows.");
      this._assertEditable(p, 'sorting it');
      ps.push(p);
    }
    if (ps.length < 2) return this;
    const { body } = this._body();
    if (body.slice(ps[0].start, ps[ps.length - 1].end) !== ps.map((p) => p.xml).join('')) {
      throw new Error('Something other than paragraphs sits inside the selection; select a plain run of paragraphs to sort.');
    }
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
    const order = ps.map((_, i) => i).sort((a, b) => (collator.compare(ps[a].text, ps[b].text) * (descending ? -1 : 1)) || a - b);
    this._spliceBody(ps[0].start, ps[ps.length - 1].end, order.map((i) => ps[i].xml).join(''));
    return this;
  }

  // ---- the edit address space's write half --------------------------------
  //
  // The same five operations, addressed by `editParagraphs()` index — the
  // space that includes table-cell paragraphs. The splices are shared with the
  // top-level methods above; what these add is the boundary discipline:
  // a merge cannot cross a cell wall, and a cell keeps at least one paragraph,
  // because `<w:tc>` without a `<w:p>` is not a valid cell.

  setEditParagraphRuns(index, runs) {
    const p = this.editParagraph(index);
    this._assertEditable(p, 'replacing its runs');
    this._setRuns(p, runs);
    return this;
  }

  splitEditParagraph(index, runIndex, offset) {
    const p = this.editParagraph(index);
    this._assertEditable(p, 'splitting it');
    this._split(p, runIndex, offset);
    return this;
  }

  mergeEditWithNext(index) {
    const p = this.editParagraph(index);
    const next = this.editParagraph(index + 1);
    if (p && next && (p.container ?? null) !== (next.container ?? null)) {
      throw new Error('cannot merge paragraphs across a table boundary');
    }
    this._merge(p, next);
    return this;
  }

  insertEditParagraphAfter(index, runs = [], { inheritStyle = true } = {}) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    const added = p.open + (inheritStyle ? pPrWithSection(p.pPr, null) : '') + renderRuns(runs) + '</w:p>';
    this._spliceBody(p.end, p.end, added);
    return this;
  }

  removeEditParagraph(index) {
    const p = this.editParagraph(index);
    this._assertEditable(p, 'removing it');
    const siblings = this.editParagraphs().filter((e) => (e.container ?? null) === (p.container ?? null));
    if (siblings.length <= 1) {
      throw new Error(p.container
        ? 'a table cell must keep at least one paragraph'
        : 'a document must keep at least one paragraph');
    }
    // A cell must END with a paragraph — `<w:tc>` closing straight after a
    // nested `</w:tbl>` is a file Word refuses to open. When removing this
    // paragraph would leave the cell like that, keep it and empty it instead,
    // which is exactly the paragraph Word itself insists on there.
    if (p.container) {
      const { body } = this._body();
      if (/<\/w:tbl>\s*$/.test(body.slice(0, p.start)) && /^\s*<\/w:tc>/.test(body.slice(p.end))) {
        this._setRuns(p, []);
        return this;
      }
    }
    this._spliceBody(p.start, p.end, '');
    return this;
  }

  // ---- creating table structure -------------------------------------------

  /** The width text can occupy, in twips — page size minus margins. */
  _contentWidthTwips() {
    const { body } = this._body();
    const sectPr = mainSectPr(body)?.[0] ?? null;
    const sz = sectPr ? attrs(firstElement(sectPr, 'w:pgSz') ?? '') : {};
    const mar = sectPr ? attrs(firstElement(sectPr, 'w:pgMar') ?? '') : {};
    const width = Number(sz['w:w']) || 11906;
    const at = (name, fallback) => (mar['w:' + name] === undefined ? fallback : Number(mar['w:' + name]));
    return Math.max(1440, width - at('left', 1440) - at('right', 1440) - at('gutter', 0));
  }

  /**
   * Insert a fresh table after an edit-space paragraph — the ribbon's Insert
   * table. Everything about it is the minimum Word writes for the same
   * gesture: single half-point borders, an equal grid filling the text column,
   * one empty paragraph per cell. A brand-new element, so the append-only
   * discipline is trivially kept — nothing existing is rewritten.
   *
   * Nested creation is refused for now: editing INSIDE an existing table is
   * one thing, growing a table inside a cell is a decision for the day
   * somebody needs it.
   */
  insertTableAfter(index, rows, cols) {
    const p = this.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (p.container) throw new Error('cannot insert a table inside a table — place the caret outside it first');
    const r = Math.max(1, Math.min(50, Math.floor(Number(rows) || 0)));
    const c = Math.max(1, Math.min(12, Math.floor(Number(cols) || 0)));

    const colW = Math.max(240, Math.floor(this._contentWidthTwips() / c));
    const borders = '<w:tblBorders>'
      + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
        .map((side) => '<w:' + side + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>').join('')
      + '</w:tblBorders>';
    const grid = '<w:tblGrid>' + ('<w:gridCol w:w="' + colW + '"/>').repeat(c) + '</w:tblGrid>';
    const cell = '<w:tc><w:tcPr><w:tcW w:w="' + colW + '" w:type="dxa"/></w:tcPr><w:p/></w:tc>';
    const row = '<w:tr>' + cell.repeat(c) + '</w:tr>';
    const tbl = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>' + borders + '</w:tblPr>'
      + grid + row.repeat(r) + '</w:tbl>';

    // Two tables back to back read as one in Word, and a table with nothing
    // after it leaves the caret nowhere to land below — both get a spacer.
    const { body } = this._body();
    const after = body.slice(p.end);
    const spacer = after === '' || /^<w:(tbl|sectPr)\b/.test(after) ? '<w:p/>' : '';
    this._spliceBody(p.end, p.end, tbl + spacer);
    return this;
  }

  /**
   * Append one row to the table starting at `tableStart` (the `t…` component
   * of a container key) — what Tab in the last cell does. The new row copies
   * the LAST row's cell properties so widths and shading carry on, minus
   * `w:vMerge` (a fresh row must not continue a merge above it) and minus the
   * old row's `w:trPr` (repeating a `w:tblHeader` would make the new row a
   * header too).
   */
  appendTableRow(tableStart, { texts = null } = {}) {
    const { body } = this._body();
    const at = Number(tableStart);
    if (!Number.isInteger(at) || !/^<w:tbl\b/.test(body.slice(at))) {
      throw new Error('no table at that position');
    }
    // Find this table's own closing tag, depth-aware for nested tables.
    const re = /<w:tbl\b[^>]*?(\/?)>|<\/w:tbl>/g;
    re.lastIndex = at;
    let depth = 0;
    let end = -1;
    let m;
    while ((m = re.exec(body))) {
      if (m[0].startsWith('</')) {
        depth -= 1;
        if (depth === 0) { end = m.index; break; }
      } else if (m[1] !== '/') {
        depth += 1;
      }
    }
    if (end < 0) throw new Error('unterminated table');

    // Scan the table's CONTENTS, not the element — the outer open tag would
    // otherwise count against the nested-table guard and hide every row.
    const open = /^<w:tbl\b[^>]*>/.exec(body.slice(at))[0];
    const inner = body.slice(at + open.length, end);
    const rows = childElements(inner, 'w:tr', 'w:tbl');
    if (!rows.length) throw new Error('the table has no rows to copy');
    const last = rows[rows.length - 1];

    const lastCells = childElements(last, 'w:tc', 'w:tbl');
    if (texts && texts.length > lastCells.length) throw new Error('that table has ' + lastCells.length + ' cells in a row, and ' + texts.length + ' values were given');
    const cells = lastCells.map((tcXml, i) => {
      const tcPr = firstElement(headBefore(tcXml, /<w:(p|tbl)\b/), 'w:tcPr');
      const kept = tcPr ? tcPr.replace(/<w:vMerge\b[^>]*\/?>/g, '') : '';
      return '<w:tc>' + kept + (texts ? paragraphLike(tcXml, texts[i]) : '<w:p/>') + '</w:tc>';
    });
    // With words in it the new row is a row like the last one (its height, its
    // "do not split"), but never a second heading row.
    const trPr = texts ? firstElement(headBefore(last, /<w:tc\b/), 'w:trPr') : null;
    this._spliceBody(end, end, '<w:tr>' + (trPr ? trPr.replace(/<w:(?:tblHeader|ins|del)\b[^>]*\/>/g, '') : '') + cells.join('') + '</w:tr>');
    return this;
  }

  /** Paragraphs put at the end of the body, ahead of its section properties. */
  appendBodyParagraphsXml(xmls = []) {
    const list = xmls.filter((x) => /^<w:p\b[\s\S]*<\/w:p>$/.test(String(x)));
    if (!list.length) return 0;
    const { body } = this._body();
    const sect = /<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*$/.exec(body);
    const at = sect ? sect.index : body.length;
    this._spliceBody(at, at, list.join(''));
    return list.length;
  }

  // ---- restructuring an existing table ------------------------------------

  /**
   * The spans of one table's moving parts — absolute body offsets, so every
   * operation splices precisely and untouched rows keep their bytes. Nested
   * tables are guarded out: `rows` are THIS table's rows only.
   */
  _tableParts(tableStart) {
    const { body } = this._body();
    const at = Number(tableStart);
    if (!Number.isInteger(at) || !/^<w:tbl\b/.test(body.slice(at))) {
      throw new Error('no table at that position');
    }
    const scan = /<w:tbl\b[^>]*?(\/?)>|<\/w:tbl>/g;
    scan.lastIndex = at;
    let depth = 0;
    let end = -1;
    let m;
    while ((m = scan.exec(body))) {
      if (m[0].startsWith('</')) {
        depth -= 1;
        if (depth === 0) { end = m.index; break; }
      } else if (m[1] !== '/') depth += 1;
    }
    if (end < 0) throw new Error('unterminated table');

    const open = /^<w:tbl\b[^>]*>/.exec(body.slice(at))[0];
    const innerStart = at + open.length;
    const inner = body.slice(innerStart, end);

    const rows = [];
    let grid = null;
    const re = /<w:(tbl|tr|tblGrid)\b[^>]*?(\/?)>|<\/w:(tbl|tr|tblGrid)>/g;
    let tblDepth = 0;
    let openAt = -1;
    let openTag = null;
    while ((m = re.exec(inner))) {
      const name = m[1] ?? m[3];
      const opening = Boolean(m[1]);
      if (name === 'tbl') {
        if (opening && m[2] !== '/') tblDepth += 1;
        else if (!opening) tblDepth -= 1;
        continue;
      }
      if (tblDepth > 0) continue;
      if (opening && m[2] === '/') continue;
      if (opening) {
        if (openAt < 0) { openAt = m.index; openTag = name; }
      } else if (openTag === name) {
        const span = { start: innerStart + openAt, end: innerStart + m.index + m[0].length };
        if (name === 'tr') rows.push(span);
        else grid = span;
        openAt = -1;
        openTag = null;
      }
    }
    return { at, end: end + '</w:tbl>'.length, innerStart, inner, rows, grid };
  }

  /** Top-level `w:tc` spans within one row's XML — offsets relative to it. */
  _rowCellSpans(rowXml) {
    const out = [];
    const re = /<w:(tbl|tc)\b[^>]*?(\/?)>|<\/w:(tbl|tc)>/g;
    let tblDepth = 0;
    let depth = 0;
    let start = -1;
    let m;
    while ((m = re.exec(rowXml))) {
      const name = m[1] ?? m[3];
      const opening = Boolean(m[1]);
      if (name === 'tbl') {
        if (opening && m[2] !== '/') tblDepth += 1;
        else if (!opening) tblDepth -= 1;
        continue;
      }
      if (tblDepth > 0) continue;
      if (opening && m[2] === '/') continue;
      if (opening) {
        if (depth === 0) start = m.index;
        depth += 1;
      } else {
        depth -= 1;
        if (depth === 0) out.push({ start, end: m.index + m[0].length });
      }
    }
    return out;
  }

  /**
   * Merged ranges make SOME arithmetic lie, and the guards are per-axis:
   * a vertical merge spans rows, so inserting or deleting a row through it
   * would orphan continuations — but whole-column operations pass through a
   * vertical merge cleanly (the restart and its continuations leave, or gain
   * a neighbour, together). A horizontal gridSpan makes a cell index no
   * longer a column index, so column operations refuse under it — while a
   * whole row, spans and all, can be copied or deleted safely.
   */
  _refuseVerticalMerge(parts) {
    if (/<w:vMerge\b/.test(parts.inner)) {
      throw new Error('This table has vertically merged cells — rows through a merge cannot be restructured yet.');
    }
  }

  _refuseHorizontalMerge(parts) {
    if (/<w:gridSpan\b/.test(parts.inner)) {
      throw new Error('This table has horizontally merged cells — its columns cannot be restructured yet.');
    }
  }

  /** An empty cell copying `fromCellXml`'s properties, minus any merge. */
  _templateCell(fromCellXml) {
    const tcPr = firstElement(headBefore(fromCellXml, /<w:(p|tbl)\b/), 'w:tcPr');
    const kept = tcPr ? tcPr.replace(/<w:vMerge\b[^>]*\/?>/g, '') : '';
    return '<w:tc>' + kept + '<w:p/></w:tc>';
  }

  /** A fresh empty row shaped like the row at `rowIndex`. */
  _templateRow(parts, rowIndex) {
    const { body } = this._body();
    const row = parts.rows[rowIndex] ?? parts.rows[parts.rows.length - 1];
    if (!row) throw new Error('the table has no rows to copy');
    const rowXml = body.slice(row.start, row.end);
    const cells = this._rowCellSpans(rowXml).map((c) => this._templateCell(rowXml.slice(c.start, c.end)));
    return '<w:tr>' + cells.join('') + '</w:tr>';
  }

  insertTableRow(tableStart, rowIndex, where = 'below') {
    const parts = this._tableParts(tableStart);
    this._refuseVerticalMerge(parts);
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const fresh = this._templateRow(parts, rowIndex);
    const insertAt = where === 'above' ? row.start : row.end;
    this._spliceBody(insertAt, insertAt, fresh);
    return this;
  }

  deleteTableRow(tableStart, rowIndex) {
    const parts = this._tableParts(tableStart);
    this._refuseVerticalMerge(parts);
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    // Deleting the only row deletes the table — an empty <w:tbl> is a file
    // Word refuses to open.
    if (parts.rows.length === 1) return this.deleteTable(tableStart);
    this._spliceBody(row.start, row.end, '');
    return this;
  }

  insertTableColumn(tableStart, cellIndex, where = 'right') {
    const parts = this._tableParts(tableStart);
    this._refuseHorizontalMerge(parts);
    const { body } = this._body();

    // Rows sit after the grid, so splicing them bottom-up leaves both the
    // earlier rows' and the grid's offsets valid.
    for (const row of [...parts.rows].reverse()) {
      const rowXml = body.slice(row.start, row.end);
      const cells = this._rowCellSpans(rowXml);
      const target = cells[cellIndex] ?? cells[cells.length - 1];
      if (!target) continue;
      const fresh = this._templateCell(rowXml.slice(target.start, target.end));
      const insertAt = row.start + (where === 'left' ? target.start : target.end);
      this._spliceBody(insertAt, insertAt, fresh);
    }

    if (parts.grid) {
      const { body: after } = this._body();
      const gridXml = after.slice(parts.grid.start, parts.grid.end);
      const cols = [...gridXml.matchAll(/<w:gridCol\b[^>]*\/>/g)];
      const target = cols[cellIndex] ?? cols[cols.length - 1];
      if (target) {
        const insertAt = parts.grid.start + (where === 'left' ? target.index : target.index + target[0].length);
        this._spliceBody(insertAt, insertAt, target[0]);
      }
    }
    return this;
  }

  deleteTableColumn(tableStart, cellIndex) {
    const parts = this._tableParts(tableStart);
    this._refuseHorizontalMerge(parts);
    const { body } = this._body();
    const firstRowCells = parts.rows.length
      ? this._rowCellSpans(body.slice(parts.rows[0].start, parts.rows[0].end)).length
      : 0;
    if (firstRowCells <= 1) return this.deleteTable(tableStart);

    for (const row of [...parts.rows].reverse()) {
      const rowXml = body.slice(row.start, row.end);
      const cells = this._rowCellSpans(rowXml);
      const target = cells[cellIndex];
      if (!target) continue;
      this._spliceBody(row.start + target.start, row.start + target.end, '');
    }
    if (parts.grid) {
      const { body: after } = this._body();
      const gridXml = after.slice(parts.grid.start, parts.grid.end);
      const cols = [...gridXml.matchAll(/<w:gridCol\b[^>]*\/>/g)];
      const target = cols[cellIndex];
      if (target) {
        this._spliceBody(parts.grid.start + target.index, parts.grid.start + target.index + target[0].length, '');
      }
    }
    return this;
  }

  /** A cell's declared horizontal span — 1 unless `w:gridSpan` says more. */
  _cellSpan(cellXml) {
    const g = /<w:gridSpan\b[^>]*\bw:val="(\d+)"/.exec(cellXml);
    return g ? Math.max(1, Number(g[1])) : 1;
  }

  /** Split one `<w:tc>` into open tag, tcPr (or null), content, for rebuilding. */
  _cellParts(cellXml) {
    const open = /^<w:tc\b[^>]*>/.exec(cellXml)[0];
    const tcPr = firstElement(headBefore(cellXml, /<w:(p|tbl)\b/), 'w:tcPr');
    const content = cellXml.slice(open.length + (tcPr ? tcPr.length : 0), cellXml.length - '</w:tc>'.length);
    return { open, tcPr: tcPr ?? null, content };
  }

  /**
   * Merge the cell at `cellIndex` with its right-hand neighbour — Word's
   * "Merge Cells" for the caret-and-one case. The left cell keeps its
   * properties, gains the combined `gridSpan` and the summed width, and both
   * cells' contents sit side by side in it, every paragraph intact. Refused
   * when either cell is part of a vertical merge: widening one row of a
   * vertical range would tear the range.
   */
  mergeTableCellRight(tableStart, rowIndex, cellIndex) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const rowXml = body.slice(row.start, row.end);
    const cells = this._rowCellSpans(rowXml);
    const left = cells[cellIndex];
    const right = cells[cellIndex + 1];
    if (!left || !right) throw new Error('There is no cell to the right to merge with.');
    const leftXml = rowXml.slice(left.start, left.end);
    const rightXml = rowXml.slice(right.start, right.end);
    if (/<w:vMerge\b/.test(leftXml) || /<w:vMerge\b/.test(rightXml)) {
      throw new Error('These cells are part of a vertical merge — widening one row of it would tear the range.');
    }

    const a = this._cellParts(leftXml);
    const b = this._cellParts(rightXml);
    const span = this._cellSpan(leftXml) + this._cellSpan(rightXml);

    // The left tcPr carries on, its gridSpan replaced and its width grown by
    // the right cell's when both speak dxa.
    let tcPr = a.tcPr ?? '<w:tcPr></w:tcPr>';
    if (/^<w:tcPr\b[^>]*\/>$/.test(tcPr)) tcPr = tcPr.replace(/\/>$/, '>') + '</w:tcPr>';
    tcPr = tcPr.replace(/<w:gridSpan\b[^>]*\/>/g, '');
    const wA = /<w:tcW\b[^>]*\bw:w="(\d+)"[^>]*\bw:type="dxa"/.exec(a.tcPr ?? '');
    const wB = /<w:tcW\b[^>]*\bw:w="(\d+)"[^>]*\bw:type="dxa"/.exec(b.tcPr ?? '');
    if (wA && wB) {
      tcPr = tcPr.replace(/<w:tcW\b[^>]*\/>/, () => '<w:tcW w:w="' + (Number(wA[1]) + Number(wB[1])) + '" w:type="dxa"/>');
    }
    const gridSpan = '<w:gridSpan w:val="' + span + '"/>';
    // gridSpan follows tcW in the schema's order; with no tcW it leads.
    tcPr = /<w:tcW\b[^>]*\/>/.test(tcPr)
      ? tcPr.replace(/(<w:tcW\b[^>]*\/>)/, (m, p1) => (p1 ?? '') + gridSpan)
      : tcPr.replace(/^(<w:tcPr\b[^>]*>)/, (m, p1) => (p1 ?? '') + gridSpan);

    const merged = a.open + tcPr + a.content + b.content + '</w:tc>';
    this._spliceBody(row.start + left.start, row.start + right.end, merged);
    return this;
  }

  /** tcPr with every merge attribute stripped; '' when nothing else remains. */
  _unmergedPr(tcPr, { keepWidth = true } = {}) {
    let out = tcPr ?? '';
    out = out.replace(/<w:gridSpan\b[^>]*\/>/g, '').replace(/<w:vMerge\b[^>]*\/>/g, '');
    if (!keepWidth) out = out.replace(/<w:tcW\b[^>]*\/>/g, '');
    return /<w:tcPr\b[^>]*>\s*<\/w:tcPr>/.test(out) ? '' : out;
  }

  /**
   * Split a merged cell back into its grid — BOTH directions. A horizontal
   * span becomes its columns (content in the first, the rest alike and
   * empty); a vertical range unhides every continuation row; a rectangle
   * does both. Splitting must start from the merge's FIRST cell, which is
   * the only one a caret can be in anyway — the continuations are hidden.
   */
  splitTableCell(tableStart, rowIndex, cellIndex) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const rowXml = body.slice(row.start, row.end);
    const cells = this._rowCellSpans(rowXml);
    const target = cells[cellIndex];
    if (!target) throw new Error('no cell ' + cellIndex + ' in this row');
    const cellXml = rowXml.slice(target.start, target.end);
    const span = this._cellSpan(cellXml);
    const merge = /<w:vMerge\b([^>]*)\/>/.exec(cellXml);
    const isRestart = Boolean(merge && /w:val="restart"/.test(merge[1]));
    if (merge && !isRestart) {
      throw new Error('Split a vertical merge from its first cell.');
    }
    if (span <= 1 && !isRestart) throw new Error('This cell is not merged — there is nothing to split.');

    // Every row the merge covers: the restart row, then continuations below
    // in the same column position.
    const affected = [{ rowIndex, keepContent: true }];
    if (isRestart) {
      for (let r = rowIndex + 1; r < parts.rows.length; r += 1) {
        const rXml = body.slice(parts.rows[r].start, parts.rows[r].end);
        const rCells = this._rowCellSpans(rXml);
        const c = rCells[cellIndex];
        if (!c) break;
        const cXml = rXml.slice(c.start, c.end);
        const m = /<w:vMerge\b([^>]*)\/>/.exec(cXml);
        if (!m || /w:val="restart"/.test(m[1])) break;
        affected.push({ rowIndex: r, keepContent: false });
      }
    }

    // Bottom-up, so earlier spans stay valid as lower rows are rewritten.
    for (const { rowIndex: r, keepContent } of [...affected].reverse()) {
      const rSpan = parts.rows[r];
      const { body: current } = this._body();
      const rXml = current.slice(rSpan.start, rSpan.end);
      const c = this._rowCellSpans(rXml)[cellIndex];
      const cXml = rXml.slice(c.start, c.end);
      const { open, tcPr, content } = this._cellParts(cXml);
      const first = open + this._unmergedPr(tcPr) + (keepContent ? content : '<w:p/>') + '</w:tc>';
      const clone = '<w:tc>' + this._unmergedPr(tcPr, { keepWidth: false }) + '<w:p/></w:tc>';
      this._spliceBody(rSpan.start + c.start, rSpan.start + c.end, first + clone.repeat(span - 1));
    }
    return this;
  }

  /**
   * Table Layout → Split Cells, and the Draw Table pen: one cell split into
   * `columns` cells side by side and `rows` down, as Word splits one. The
   * cell's width is shared equally, or for two columns at `at`, the share
   * of the way across where the pen drew. A line that is not already in the
   * table's grid is a new grid column, which the other rows' cells across
   * it span (w:gridSpan); a new row is one the row's other cells run down
   * into (w:vMerge). The words stay in the first of the new cells. A cell
   * merged down a column is refused: unmerge it first.
   */
  splitTableCellInto(tableStart, rowIndex, cellIndex, { columns = 1, rows = 1, at = null } = {}) {
    const n = Math.round(Number(columns));
    const m = Math.round(Number(rows));
    if (!(n >= 1 && n <= 20 && m >= 1 && m <= 20) || (n === 1 && m === 1)) throw new Error('A cell splits into 1 to 20 columns and 1 to 20 rows, more than one cell in all.');
    if (n > 1) this._splitCellColumns(tableStart, rowIndex, cellIndex, n, at);
    if (m > 1) this._splitCellRows(tableStart, rowIndex, cellIndex, n, m);
    return this;
  }

  /** A cell's `w:tcPr` contents edited by `fn`, the cell rebuilt round them. */
  _withCellPr(cellXml, fn) {
    const { open, tcPr, content } = this._cellParts(cellXml);
    const inner = fn(tcPr && !tcPr.endsWith('/>') ? tcPr.replace(/^<w:tcPr\b[^>]*>/, '').replace(/<\/w:tcPr>$/, '') : '');
    return open + (inner ? '<w:tcPr>' + inner + '</w:tcPr>' : '') + content + '</w:tc>';
  }

  _splitCellColumns(tableStart, rowIndex, cellIndex, n, at) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    if (!parts.grid) throw new Error('This table has no grid to split a cell in.');
    const gridXml = body.slice(parts.grid.start, parts.grid.end);
    let widths = [...gridXml.matchAll(/<w:gridCol\b[^>]*\/>/g)].map((g) => Number(/\bw:w="(\d+)"/.exec(g[0])?.[1] ?? 0));
    if (!widths.length) throw new Error('This table has no grid to split a cell in.');
    if (widths.some((w) => !(w > 0))) widths = widths.map(() => 1440);
    const B = [0];
    for (const w of widths) B.push(B[B.length - 1] + w);
    const G = widths.length;
    const rowsInfo = parts.rows.map((row) => {
      const xml = body.slice(row.start, row.end);
      const cells = this._rowCellSpans(xml);
      const head = xml.slice(0, cells.length ? cells[0].start : xml.length - '</w:tr>'.length);
      const gb = Number(/<w:gridBefore\b[^>]*\bw:val="(\d+)"/.exec(head)?.[1] ?? 0);
      let g = gb;
      const spans = cells.map((c) => { const cx = xml.slice(c.start, c.end); const a = g; g += this._cellSpan(cx); return { ...c, xml: cx, a, s: g - a }; });
      return { row, xml, cells: spans, head, gb };
    });
    const target = rowsInfo[rowIndex]?.cells[cellIndex];
    if (!target) throw new Error('no cell ' + cellIndex + ' in that row');
    if (/<w:vMerge\b/.test(target.xml)) throw new Error('This cell is merged down its column — unmerge it before splitting it.');
    if (target.a + target.s > G) throw new Error('This cell runs past the table\'s grid, so it cannot be split.');
    const left = B[target.a];
    const right = B[target.a + target.s];
    const W = right - left;
    const share = n === 2 && Number(at) > 0.05 && Number(at) < 0.95 ? [Number(at)] : Array.from({ length: n - 1 }, (_, k) => (k + 1) / n);
    // A line within a hair of one the grid has already is that line.
    const tol = Math.max(30, W * 0.03);
    const lines = share.map((t) => {
      const x = Math.round(left + W * t);
      const near = B.slice(target.a + 1, target.a + target.s).find((b) => Math.abs(b - x) <= tol);
      return near ?? x;
    }).filter((x, i, all) => x > left && x < right && all.indexOf(x) === i);
    if (lines.length !== n - 1) throw new Error('This cell is too narrow to split into ' + n + ' columns.');
    const NB = [...new Set([...B, ...lines])].sort((a, b) => a - b);
    const idx = (x) => NB.indexOf(x);
    const spanned = (inner, span) => {
      inner = inner.replace(/<w:gridSpan\b[^>]*\/>/g, '');
      if (span <= 1) return inner;
      const el = '<w:gridSpan w:val="' + span + '"/>';
      const w = /<w:tcW\b[^>]*\/>/.exec(inner) ?? /<w:cnfStyle\b[^>]*\/>/.exec(inner);
      return w ? inner.slice(0, w.index + w[0].length) + el + inner.slice(w.index + w[0].length) : el + inner;
    };
    const widthed = (inner, twips) => {
      const el = '<w:tcW w:w="' + twips + '" w:type="dxa"/>';
      if (/<w:tcW\b[^>]*\/>/.test(inner)) return inner.replace(/<w:tcW\b[^>]*\/>/, () => el);
      const c = /<w:cnfStyle\b[^>]*\/>/.exec(inner);
      return c ? inner.slice(0, c.index + c[0].length) + el + inner.slice(c.index + c[0].length) : el + inner;
    };
    // The rows from the bottom, so the offsets above stay where they were; then the grid.
    for (let r = rowsInfo.length - 1; r >= 0; r--) {
      const info = rowsInfo[r];
      let head = info.head;
      if (info.gb) head = head.replace(/(<w:gridBefore\b[^>]*\bw:val=")\d+/, (x, p) => p + idx(B[info.gb]));
      const ga = /<w:gridAfter\b[^>]*\bw:val="(\d+)"/.exec(head);
      if (ga && Number(ga[1]) <= G) head = head.replace(/(<w:gridAfter\b[^>]*\bw:val=")\d+/, (x, p) => p + (NB.length - 1 - idx(B[G - Number(ga[1])])));
      const cells = info.cells.map((c, i) => {
        if (r === rowIndex && i === cellIndex) {
          const edges = [left, ...lines, right];
          return edges.slice(0, -1).map((x, k) => {
            const from = k === 0 ? c.xml : this._templateCell(c.xml);
            return this._withCellPr(from, (inner) => spanned(widthed(inner, edges[k + 1] - x), idx(edges[k + 1]) - idx(x)));
          }).join('');
        }
        if (c.a + c.s > G) return c.xml;
        const span = idx(B[c.a + c.s]) - idx(B[c.a]);
        return span === c.s ? c.xml : this._withCellPr(c.xml, (inner) => spanned(inner, span));
      });
      const tail = info.cells.length ? info.xml.slice(info.cells[info.cells.length - 1].end) : info.xml.slice(info.head.length);
      this._spliceBody(info.row.start, info.row.end, head + cells.join('') + tail);
    }
    const gridOpen = /^<w:tblGrid\b[^>]*>/.exec(gridXml)?.[0] ?? '<w:tblGrid>';
    this._spliceBody(parts.grid.start, parts.grid.end, gridOpen + NB.slice(1).map((x, i) => '<w:gridCol w:w="' + (x - NB[i]) + '"/>').join('') + '</w:tblGrid>');
  }

  _splitCellRows(tableStart, rowIndex, cellIndex, n, m) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const xml = body.slice(row.start, row.end);
    const cells = this._rowCellSpans(xml).map((c) => xml.slice(c.start, c.end));
    const group = (i) => i >= cellIndex && i < cellIndex + n;
    if (!cells[cellIndex]) throw new Error('no cell ' + cellIndex + ' in that row');
    if (cells.some((c, i) => group(i) && /<w:vMerge\b/.test(c))) throw new Error('This cell is merged down its column — unmerge it before splitting it.');
    const merged = (inner, restart) => {
      inner = inner.replace(/<w:vMerge\b[^>]*\/>/g, '');
      const el = restart ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
      const before = [...inner.matchAll(/<w:(cnfStyle|tcW|gridSpan|hMerge)\b[^>]*\/>/g)].pop();
      const at = before ? before.index + before[0].length : 0;
      return inner.slice(0, at) + el + inner.slice(at);
    };
    const rowCells = this._rowCellSpans(xml);
    const head = xml.slice(0, rowCells[0].start);
    const tail = xml.slice(rowCells[rowCells.length - 1].end);
    // The row's other cells run down through the new rows.
    const top = cells.map((c, i) => (group(i) || /<w:vMerge\b/.test(c) ? c : this._withCellPr(c, (inner) => merged(inner, true))));
    const freshHead = head.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '').replace(/<w:tblHeader\b[^>]*\/>/g, '');
    const below = freshHead + cells.map((c, i) => (group(i) ? this._templateCell(c) : this._withCellPr(this._templateCell(c), (inner) => merged(inner, false)))).join('') + tail;
    this._spliceBody(row.start, row.end, head + top.join('') + tail + below.repeat(m - 1));
  }

  /**
   * Table Layout → Eraser: the line on one side of a cell rubbed out, the
   * cells either side of it one cell, as Word's eraser leaves them.
   */
  eraseTableLine(tableStart, rowIndex, cellIndex, side) {
    if (side === 'right') return this.mergeTableCellRight(tableStart, rowIndex, cellIndex);
    if (side === 'left') {
      if (cellIndex < 1) throw new Error('That is the table\'s own edge — there is no cell beyond it to join.');
      return this.mergeTableCellRight(tableStart, rowIndex, cellIndex - 1);
    }
    if (side === 'bottom' || side === 'top') {
      const parts = this._tableParts(tableStart);
      const { body } = this._body();
      // Each row's cells by their place in the grid.
      const placed = (r) => {
        const row = parts.rows[r];
        if (!row) return null;
        const xml = body.slice(row.start, row.end);
        const cells = this._rowCellSpans(xml);
        let g = Number(/<w:gridBefore\b[^>]*\bw:val="(\d+)"/.exec(xml.slice(0, cells[0]?.start ?? 0))?.[1] ?? 0);
        return cells.map((c) => { const cx = xml.slice(c.start, c.end); const a = g; g += this._cellSpan(cx); return { row, xml: cx, start: row.start + c.start, end: row.start + c.end, a, s: g - a }; });
      };
      const upperRow = side === 'bottom' ? rowIndex : rowIndex - 1;
      const mine = placed(rowIndex)?.[cellIndex];
      if (!mine) throw new Error('no cell ' + cellIndex + ' in that row');
      const find = (r) => placed(r)?.find((c) => c.a === mine.a && c.s === mine.s);
      if (!parts.rows[upperRow] || !parts.rows[upperRow + 1]) throw new Error('That is the table\'s own edge — there is no cell beyond it to join.');
      const upper = side === 'bottom' ? mine : find(upperRow);
      const lower = side === 'bottom' ? find(upperRow + 1) : mine;
      if (!upper || !lower) throw new Error('The cells either side of that line are not the same width — make them match before rubbing it out.');
      // The merge's first cell takes the lower cell's words; the lower cell carries the merge on.
      let head = upper;
      for (let r = upperRow; /<w:vMerge\b(?![^>]*w:val="restart")[^>]*\/>/.test(head.xml) && r > 0; ) { r -= 1; const up = find(r); if (!up) break; head = up; }
      const merged = (inner, restart) => {
        inner = inner.replace(/<w:vMerge\b[^>]*\/>/g, '');
        const el = restart ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
        const before = [...inner.matchAll(/<w:(cnfStyle|tcW|gridSpan|hMerge)\b[^>]*\/>/g)].pop();
        const at = before ? before.index + before[0].length : 0;
        return inner.slice(0, at) + el + inner.slice(at);
      };
      const words = /<w:t\b[^>]*>[^<]+<\/w:t>/.test(lower.xml) ? this._cellParts(lower.xml).content : '';
      this._spliceBody(lower.start, lower.end, this._withCellPr(this._templateCell(lower.xml), (inner) => merged(inner, false)));
      let top = /<w:vMerge\b/.test(upper.xml) ? head.xml : this._withCellPr(head.xml, (inner) => merged(inner, true));
      if (words) top = top.replace(/<\/w:tc>$/, () => words + '</w:tc>');
      this._spliceBody(head.start, head.end, top);
      return this;
    }
    throw new Error('A cell\'s line is its top, bottom, left or right.');
  }

  /**
   * Merge a RECTANGLE of cells — Word's Merge Cells over a selection. Every
   * row in the range keeps one cell spanning its columns; the top one shows
   * the whole range's contents in reading order and the lower ones continue
   * it vertically (`w:vMerge`). Refused when the range already contains a
   * merge: split first, then merge the shape you mean.
   */
  mergeTableCells(tableStart, r1, c1, r2, c2) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const top = Math.min(r1, r2);
    const bottom = Math.max(r1, r2);
    const left = Math.min(c1, c2);
    const right = Math.max(c1, c2);
    if (top === bottom && left === right) {
      throw new Error('Select across at least two cells to merge.');
    }

    // Gather the range first: guards, contents, widths — before any splice.
    const contents = [];
    let width = 0;
    let widthKnown = true;
    const rows = [];
    for (let r = top; r <= bottom; r += 1) {
      const rSpan = parts.rows[r];
      if (!rSpan) throw new Error('the selection reaches past the table\'s last row');
      const rXml = body.slice(rSpan.start, rSpan.end);
      // An existing merge in any touched row outranks the bounds complaint:
      // under a gridSpan the missing column IS the merge, and "split them
      // first" is the answer that helps.
      if (/<w:(vMerge|gridSpan)\b/.test(rXml)) {
        throw new Error('The selection already contains merged cells — split them first.');
      }
      const cells = this._rowCellSpans(rXml);
      if (!cells[right]) throw new Error('the selection reaches past the table\'s last column');
      for (let c = left; c <= right; c += 1) {
        const cXml = rXml.slice(cells[c].start, cells[c].end);
        if (/<w:(vMerge|gridSpan)\b/.test(cXml)) {
          throw new Error('The selection already contains merged cells — split them first.');
        }
        const { tcPr, content } = this._cellParts(cXml);
        if (content !== '<w:p/>' && content !== '') contents.push(content);
        if (r === top) {
          const w = /<w:tcW\b[^>]*\bw:w="(\d+)"[^>]*\bw:type="dxa"/.exec(tcPr ?? '');
          if (w) width += Number(w[1]);
          else widthKnown = false;
        }
      }
      rows.push({ rSpan, cells });
    }

    const spanW = right - left + 1;
    const spanH = bottom - top + 1;
    const decorate = (tcPr, isTop) => {
      let out = this._unmergedPr(tcPr);
      if (out === '') out = '<w:tcPr></w:tcPr>';
      if (/^<w:tcPr\b[^>]*\/>$/.test(out)) out = out.replace(/\/>$/, '>') + '</w:tcPr>';
      if (widthKnown && width > 0) {
        out = /<w:tcW\b[^>]*\/>/.test(out)
          ? out.replace(/<w:tcW\b[^>]*\/>/, () => '<w:tcW w:w="' + width + '" w:type="dxa"/>')
          : out.replace(/^(<w:tcPr\b[^>]*>)/, (m, p1) => (p1 ?? '') + '<w:tcW w:w="' + width + '" w:type="dxa"/>');
      }
      const marks = (spanW > 1 ? '<w:gridSpan w:val="' + spanW + '"/>' : '')
        + (spanH > 1 ? (isTop ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>') : '');
      return /<w:tcW\b[^>]*\/>/.test(out)
        ? out.replace(/(<w:tcW\b[^>]*\/>)/, (m, p1) => (p1 ?? '') + marks)
        : out.replace(/^(<w:tcPr\b[^>]*>)/, (m, p1) => (p1 ?? '') + marks);
    };

    // Bottom-up, splicing each row's range down to one cell.
    for (let i = rows.length - 1; i >= 0; i -= 1) {
      const r = top + i;
      const { rSpan, cells } = rows[i];
      const rXml = body.slice(rSpan.start, rSpan.end);
      const anchor = this._cellParts(rXml.slice(cells[left].start, cells[left].end));
      const merged = anchor.open
        + decorate(anchor.tcPr, r === top)
        + (r === top ? (contents.join('') || '<w:p/>') : '<w:p/>')
        + '</w:tc>';
      this._spliceBody(rSpan.start + cells[left].start, rSpan.start + cells[right].end, merged);
    }
    return this;
  }

  /**
   * Set one column's width, in twips — the grid's `gridCol` and every row's
   * `tcW` together, so measurement and paint agree. Refused under a
   * horizontal merge, where a cell index stops being a column index.
   */
  setTableColumnWidth(tableStart, cellIndex, twips) {
    const parts = this._tableParts(tableStart);
    this._refuseHorizontalMerge(parts);
    const width = Math.round(Number(twips));
    if (!(width >= 144 && width <= 20000)) {
      throw new Error('a column width must be between 0.25cm and 35cm');
    }
    const { body } = this._body();

    const setTcW = (cellXml) => {
      const { open, tcPr, content } = this._cellParts(cellXml);
      const el = '<w:tcW w:w="' + width + '" w:type="dxa"/>';
      let next = tcPr ?? '<w:tcPr>' + el + '</w:tcPr>';
      if (tcPr) {
        if (/^<w:tcPr\b[^>]*\/>$/.test(next)) next = next.replace(/\/>$/, '>') + '</w:tcPr>';
        next = /<w:tcW\b[^>]*\/>/.test(next)
          ? next.replace(/<w:tcW\b[^>]*\/>/, () => el)
          : next.replace(/^(<w:tcPr\b[^>]*>)/, (m, p1) => (p1 ?? '') + el); // tcW leads tcPr by schema order
      }
      return open + next + content + '</w:tc>';
    };

    for (const row of [...parts.rows].reverse()) {
      const rowXml = body.slice(row.start, row.end);
      const cells = this._rowCellSpans(rowXml);
      const target = cells[cellIndex];
      if (!target) continue;
      this._spliceBody(row.start + target.start, row.start + target.end, setTcW(rowXml.slice(target.start, target.end)));
    }
    if (parts.grid) {
      const { body: after } = this._body();
      const gridXml = after.slice(parts.grid.start, parts.grid.end);
      const cols = [...gridXml.matchAll(/<w:gridCol\b[^>]*\/>/g)];
      const target = cols[cellIndex];
      if (target) {
        this._spliceBody(
          parts.grid.start + target.index,
          parts.grid.start + target.index + target[0].length,
          '<w:gridCol w:w="' + width + '"/>',
        );
      }
    }
    return this;
  }

  /**
   * Several columns' widths at once, in twips by column index — what a
   * border dragged on the page asks for, since the column on each side of
   * it changes — and, when the table's own width is a fixed one, that width
   * brought up to date with the grid, so Word draws the table at the size
   * it was dragged to rather than scaling the columns back into the old one.
   */
  setTableColumnWidths(tableStart, widths) {
    const entries = Object.entries(widths || {}).map(([i, w]) => [Number(i), w]).filter(([i]) => Number.isInteger(i) && i >= 0);
    if (!entries.length) throw new Error('no column widths to set');
    for (const [i, w] of entries) this.setTableColumnWidth(tableStart, i, w);
    const parts = this._tableParts(tableStart);
    if (!parts.grid) return this;
    const { body } = this._body();
    const sum = [...body.slice(parts.grid.start, parts.grid.end).matchAll(/<w:gridCol\b[^>]*\bw:w="(\d+)"/g)].reduce((a, g) => a + Number(g[1]), 0);
    const head = body.slice(parts.innerStart, parts.grid.start);
    const tblW = /<w:tblW\b([^>]*)\/>/.exec(head);
    if (tblW && /\bw:type="dxa"/.test(tblW[1]) && sum > 0) {
      const at = parts.innerStart + tblW.index;
      this._spliceBody(at, at + tblW[0].length, '<w:tblW w:w="' + sum + '" w:type="dxa"/>');
    }
    return this;
  }

  /**
   * One row's height in twips, as a floor ("at least" — what Word writes when
   * a row's bottom border is dragged, so a cell that needs more still gets
   * it); `null` lets the row take its content's height again.
   */
  setTableRowHeight(tableStart, rowIndex, twips) {
    const parts = this._tableParts(tableStart);
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    let el = null;
    if (twips != null) {
      const height = Math.round(Number(twips));
      if (!(height >= 20 && height <= 31680)) throw new Error('a row height must be between 1pt and 22 inches');
      el = '<w:trHeight w:val="' + height + '" w:hRule="atLeast"/>';
    }
    this._editRowProps(row, (inner) => {
      inner = inner.replace(/<w:trHeight\b[^>]*\/>/g, '');
      if (!el) return inner;
      // In the schema's order trHeight precedes tblHeader, tblCellSpacing, jc and hidden.
      const after = /<w:(tblHeader|tblCellSpacing|jc|hidden)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
    return this;
  }

  /** One row's `w:trPr` contents rewritten by `edit`; an empty result leaves the row without one. */
  _editRowProps(row, edit) {
    const { body } = this._body();
    const rowXml = body.slice(row.start, row.end);
    const open = /^<w:tr\b[^>]*>/.exec(rowXml)[0];
    // trPr follows tblPrEx, when a row has one, and precedes the cells.
    const lead = /^<w:tblPrEx\b[^>]*>[\s\S]*?<\/w:tblPrEx>|^<w:tblPrEx\b[^>]*\/>/.exec(rowXml.slice(open.length));
    const pre = open + (lead ? lead[0] : '');
    const trPr = /^<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>|^<w:trPr\b[^>]*\/>/.exec(rowXml.slice(pre.length));
    const inner = edit(trPr && !trPr[0].endsWith('/>') ? trPr[0].replace(/^<w:trPr\b[^>]*>/, '').replace(/<\/w:trPr>$/, '') : '');
    const rest = rowXml.slice(pre.length + (trPr ? trPr[0].length : 0));
    this._spliceBody(row.start, row.end, pre + (inner ? '<w:trPr>' + inner + '</w:trPr>' : '') + rest);
  }

  /**
   * Table Layout → Repeat Header Rows: the table's first `count` rows are its
   * header (w:tblHeader), drawn again at the top of every page the table
   * runs onto; the rows after them are not. 0 clears it.
   */
  setTableHeaderRows(tableStart, count) {
    const parts = this._tableParts(tableStart);
    const n = Math.max(0, Math.min(parts.rows.length, Math.round(Number(count) || 0)));
    // Back to front, so each splice leaves the rows before it where they were.
    for (let i = parts.rows.length - 1; i >= 0; i--) {
      this._editRowProps(parts.rows[i], (inner) => {
        inner = inner.replace(/<w:tblHeader\b[^>]*\/>/g, '');
        if (i >= n) return inner;
        const after = /<w:(tblCellSpacing|jc|hidden)\b/.exec(inner);
        return after ? inner.slice(0, after.index) + '<w:tblHeader/>' + inner.slice(after.index) : inner + '<w:tblHeader/>';
      });
    }
    return this;
  }

  /**
   * Table Layout → Alignment: one cell's words at its top, centre or bottom
   * (w:vAlign, in its schema place among the cell's properties); top is the
   * default and writes nothing.
   */
  setTableCellVAlign(tableStart, rowIndex, cellIndex, v) {
    if (!['top', 'center', 'bottom'].includes(v)) throw new Error('a cell aligns its words at the top, center or bottom');
    return this._editCellProps(tableStart, rowIndex, cellIndex, (inner) => {
      inner = inner.replace(/<w:vAlign\b[^>]*\/>/g, '');
      if (v === 'top') return inner;
      const el = '<w:vAlign w:val="' + v + '"/>';
      const after = /<w:(hideMark|headers|cellIns|cellDel|cellMerge|tcPrChange)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /**
   * Table Design → Shading: one cell's background (w:shd, in its schema
   * place among the cell's properties), or none.
   */
  setTableCellShading(tableStart, rowIndex, cellIndex, fill) {
    const hex = fill == null ? null : String(fill).replace('#', '').toUpperCase();
    if (hex != null && !/^[0-9A-F]{6}$/.test(hex)) throw new Error('a cell is shaded in a colour like #D9E2F3');
    return this._editCellProps(tableStart, rowIndex, cellIndex, (inner) => {
      inner = inner.replace(/<w:shd\b[^>]*\/>/g, '');
      if (!hex) return inner;
      const el = '<w:shd w:val="clear" w:color="auto" w:fill="' + hex + '"/>';
      const after = /<w:(noWrap|tcMar|textDirection|tcFitText|vAlign|hideMark|headers|cellIns|cellDel|cellMerge|tcPrChange)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /**
   * Table Design → Borders: some of one cell's own sides (w:tcBorders, in its
   * schema place), each { val, sz, color } — a line in Word's style, eighths
   * of a point and hex — or null for none, written as nil so the table's own
   * line does not show through. The sides not named are left as they were.
   */
  setTableCellBorders(tableStart, rowIndex, cellIndex, sides) {
    const order = ['top', 'left', 'bottom', 'right'];
    return this._editCellProps(tableStart, rowIndex, cellIndex, (inner) => {
      const old = /<w:tcBorders\b[^>]*>([\s\S]*?)<\/w:tcBorders>/.exec(inner);
      const have = {};
      if (old) for (const m of old[1].matchAll(/<w:(top|left|bottom|right|start|end|insideH|insideV|tl2br|tr2bl)\b[^>]*\/>/g)) have[m[1] === 'start' ? 'left' : m[1] === 'end' ? 'right' : m[1]] = m[0].replace(/^<w:(start|end)\b/, (t, n) => (n === 'start' ? '<w:left' : '<w:right'));
      for (const name of order) {
        if (!(name in sides)) continue;
        const b = sides[name];
        have[name] = b ? '<w:' + name + ' w:val="' + esc(b.val || 'single') + '" w:sz="' + Math.max(2, Math.min(96, Math.round(Number(b.sz) || 4))) + '" w:space="0" w:color="' + (/^[0-9A-Fa-f]{6}$/.test(String(b.color || '').replace('#', '')) ? String(b.color).replace('#', '').toUpperCase() : 'auto') + '"/>' : '<w:' + name + ' w:val="nil"/>';
      }
      const el = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl'].filter((n) => have[n]).map((n) => have[n]).join('');
      inner = old ? inner.slice(0, old.index) + inner.slice(old.index + old[0].length) : inner;
      if (!el) return inner;
      const after = /<w:(shd|noWrap|tcMar|textDirection|tcFitText|vAlign|hideMark|headers|cellIns|cellDel|cellMerge)\b/.exec(inner);
      const block = '<w:tcBorders>' + el + '</w:tcBorders>';
      return after ? inner.slice(0, after.index) + block + inner.slice(after.index) : inner + block;
    });
  }

  /**
   * Table Design → Table Styles: the table takes a style (Word's built-in
   * ones written into the styles part when the document has no definition,
   * in its theme's colours) and loses its own table-wide lines, which would
   * hide the style's; its options are Word's for a new table if it had none.
   * Null takes the style away.
   */
  setTableStyle(tableStart, styleId) {
    if (styleId) this._ensureTableStyle(styleId);
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:tblStyle\b[^>]*\/>/g, '');
      if (!styleId) return inner;
      inner = inner.replace(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>|<w:tblBorders\b[^>]*\/>/g, '');
      if (!/<w:tblLook\b/.test(inner)) inner = this._withTableLook(inner, { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true });
      return '<w:tblStyle w:val="' + esc(styleId) + '"/>' + inner;
    });
  }

  /** Table Design → Table Style Options: which of its style's parts the table shows (w:tblLook). */
  setTableLook(tableStart, flags) {
    return this._editTableProps(tableStart, (inner) => this._withTableLook(inner, flags));
  }

  /** tblPr's contents with its tblLook written for these switches, in both of Word's forms. */
  _withTableLook(inner, flags) {
    const f = { firstRow: false, lastRow: false, firstColumn: false, lastColumn: false, noHBand: false, noVBand: false, ...flags };
    const bits = (f.firstRow ? 0x20 : 0) | (f.lastRow ? 0x40 : 0) | (f.firstColumn ? 0x80 : 0) | (f.lastColumn ? 0x100 : 0) | (f.noHBand ? 0x200 : 0) | (f.noVBand ? 0x400 : 0);
    const el = '<w:tblLook w:val="' + bits.toString(16).toUpperCase().padStart(4, '0') + '" w:firstRow="' + (f.firstRow ? 1 : 0) + '" w:lastRow="' + (f.lastRow ? 1 : 0)
      + '" w:firstColumn="' + (f.firstColumn ? 1 : 0) + '" w:lastColumn="' + (f.lastColumn ? 1 : 0) + '" w:noHBand="' + (f.noHBand ? 1 : 0) + '" w:noVBand="' + (f.noVBand ? 1 : 0) + '"/>';
    inner = inner.replace(/<w:tblLook\b[^>]*\/>/g, '');
    // tblLook comes last but for a caption, a description and a tracked change's record.
    const after = /<w:(tblCaption|tblDescription|tblPrChange)\b/.exec(inner);
    return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
  }

  /** A built-in table style's definition in the styles part, if it is not there already — and Normal Table, which it is based on. */
  _ensureTableStyle(styleId) {
    const part = 'word/styles.xml';
    let xml = this.pkg.has(part) ? this.pkg.text(part) : '';
    if (!xml || new RegExp('<w:style\\b[^>]*\\bw:styleId="' + styleId.replace(/[^A-Za-z0-9-]/g, '') + '"').test(xml)) return;
    const def = tableStyleXml(styleId, this.themeColours());
    if (!def) throw new Error('There is no table style called ' + styleId + '.');
    const normal = /<w:style\b[^>]*\bw:styleId="TableNormal"/.test(xml) ? '' : '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';
    xml = xml.replace('</w:styles>', () => normal + def + '</w:styles>');
    this.pkg.write_(part, xml);
  }

  /** The table's tblPr contents rewritten by `edit` (a tracked change's record of the old properties kept whole). */
  _editTableProps(tableStart, edit) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const at = parts.innerStart;
    const pr = /^<w:tblPr\b[^>]*>((?:<w:tblPrChange\b[\s\S]*?<\/w:tblPrChange>|(?!<\/w:tblPr>)[\s\S])*?)<\/w:tblPr>|^<w:tblPr\b[^>]*\/>/.exec(body.slice(at));
    // A tracked change's record of the old properties is not edited: an edit
    // that strips a style or a width would otherwise empty the record, and
    // Reject would then have nothing to put back. It closes tblPr, as it must.
    const raw = pr && pr[1] != null ? pr[1] : '';
    const record = /<w:tblPrChange\b[\s\S]*?<\/w:tblPrChange>/.exec(raw)?.[0] ?? '';
    const inner = edit(raw.replace(record, '')) + record;
    const replacement = '<w:tblPr>' + inner + '</w:tblPr>';
    if (pr) this._spliceBody(at, at + pr[0].length, replacement);
    else this._spliceBody(at, at, replacement);
    return this;
  }

  /** One cell's tcPr contents rewritten by `edit`, outside a tracked change's record of the old properties. */
  _editCellProps(tableStart, rowIndex, cellIndex, edit) {
    const parts = this._tableParts(tableStart);
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const { body } = this._body();
    const rowXml = body.slice(row.start, row.end);
    const cell = this._rowCellSpans(rowXml)[cellIndex];
    if (!cell) throw new Error('no cell ' + cellIndex + ' in that row');
    const cellXml = rowXml.slice(cell.start, cell.end);
    const open = /^<w:tc\b[^>]*>/.exec(cellXml)[0];
    // A tracked change's record of the old properties holds a tcPr of its own.
    const tcPr = /^<w:tcPr\b[^>]*>(?:<w:tcPrChange\b[\s\S]*?<\/w:tcPrChange>|(?!<\/w:tcPr>)[\s\S])*?<\/w:tcPr>|^<w:tcPr\b[^>]*\/>/.exec(cellXml.slice(open.length));
    let inner = tcPr && !tcPr[0].endsWith('/>') ? tcPr[0].replace(/^<w:tcPr\b[^>]*>/, '').replace(/<\/w:tcPr>$/, '') : '';
    // The edit sees the current properties; a tracked change's record goes back last, its schema place.
    const change = /<w:tcPrChange\b[\s\S]*?<\/w:tcPrChange>/.exec(inner);
    inner = change ? edit(inner.slice(0, change.index) + inner.slice(change.index + change[0].length)) + change[0] : edit(inner);
    const rest = cellXml.slice(open.length + (tcPr ? tcPr[0].length : 0));
    this._spliceBody(row.start + cell.start, row.start + cell.end, open + (inner ? '<w:tcPr>' + inner + '</w:tcPr>' : '') + rest);
    return this;
  }

  /**
   * Which way a table's columns run: from the right (`w:bidiVisual`, Word's
   * right-to-left table) or from the left, in the table's own properties at
   * the schema's place for it.
   */
  setTableDirection(tableStart, rtl) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const at = parts.innerStart;
    const pr = /^<w:tblPr\b[^>]*>([\s\S]*?)<\/w:tblPr>|^<w:tblPr\b[^>]*\/>/.exec(body.slice(at));
    let inner = pr && pr[1] != null ? pr[1] : '';
    inner = inner.replace(/<w:bidiVisual\b[^>]*\/>|<w:bidiVisual\b[^>]*>\s*<\/w:bidiVisual>/g, '');
    if (rtl) {
      // After tblStyle, tblpPr and tblOverlap; before the rest.
      const lead = /^(?:<w:tblStyle\b[^>]*\/>|<w:tblpPr\b[^>]*\/>|<w:tblOverlap\b[^>]*\/>)*/.exec(inner)[0];
      inner = lead + '<w:bidiVisual/>' + inner.slice(lead.length);
    }
    const replacement = '<w:tblPr>' + inner + '</w:tblPr>';
    if (pr) this._spliceBody(at, at + pr[0].length, replacement);
    else this._spliceBody(at, at, replacement);
    return this;
  }

  /**
   * Table Layout → Sort: the table's rows in the order of one cell's words
   * down them — as numbers when every one reads as a number, else as words in
   * the language's own order — rising or falling, an empty cell last. Its
   * header rows (w:tblHeader, or the first row when `header` says so) stay at
   * the top. A table merged down a column refuses, as Word's does.
   */
  sortTableRows(tableStart, cellIndex, { descending = false, header = null } = {}) {
    const parts = this._tableParts(tableStart);
    if (/<w:vMerge\b/.test(parts.inner)) throw new Error('This table has cells merged down a column — split them before sorting its rows.');
    const { body } = this._body();
    const rows = parts.rows.map((r) => body.slice(r.start, r.end));
    for (let k = 1; k < parts.rows.length; k++) {
      if (body.slice(parts.rows[k - 1].end, parts.rows[k].start).trim()) throw new Error('This table has something between its rows that sorting would lose.');
    }
    const isHeader = (xml) => /<w:tblHeader\b(?![^>]*w:val="(?:0|false|off)")/.test(xml.slice(0, Math.max(0, xml.indexOf('<w:tc'))));
    let lead = 0;
    while (lead < rows.length && isHeader(rows[lead])) lead += 1;
    if (header === true && lead === 0) lead = 1;
    if (header === false) lead = 0;
    const keyOf = (rowXml) => {
      const cell = this._rowCellSpans(rowXml)[cellIndex];
      return cell ? [...rowXml.slice(cell.start, cell.end).matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((m) => unesc(m[1])).join('').trim() : '';
    };
    const sortable = rows.slice(lead).map((xml, k) => ({ xml, key: keyOf(xml), k }));
    const numberOf = (s) => Number(s.replace(/[,\s]/g, '').replace(/%$/, ''));
    const numeric = sortable.some((r) => r.key) && sortable.every((r) => !r.key || /^[-+]?[\d,\s]*\.?\d+%?$/.test(r.key));
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
    sortable.sort((a, b) => {
      if (!a.key || !b.key) return (!a.key) - (!b.key) || a.k - b.k;
      const d = numeric ? numberOf(a.key) - numberOf(b.key) : collator.compare(a.key, b.key);
      return (descending ? -d : d) || a.k - b.k;
    });
    if (lead >= rows.length) return this;
    this._spliceBody(parts.rows[lead].start, parts.rows[rows.length - 1].end, sortable.map((r) => r.xml).join(''));
    return this;
  }

  /**
   * Table Layout → Convert to Text: each row a paragraph, its cells' words —
   * runs and their looks kept — between tabs or commas; or, by paragraph marks,
   * each cell's paragraphs on their own. A table inside a cell gives its words.
   */
  tableToText(tableStart, separator = 'tab') {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const runsOf = (xml) => [...xml.matchAll(/<w:p\b[^>]*\/>|<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)]
      .map((m) => (m[1] || '').replace(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/, ''));
    const between = separator === 'comma' ? '<w:r><w:t xml:space="preserve">, </w:t></w:r>' : '<w:r><w:tab/></w:r>';
    const out = [];
    for (const row of parts.rows) {
      const rowXml = body.slice(row.start, row.end);
      const cells = this._rowCellSpans(rowXml).map((c) => runsOf(rowXml.slice(c.start, c.end).replace(/<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/, '')));
      if (separator === 'paragraph') {
        for (const cell of cells) for (const p of cell) out.push('<w:p>' + p + '</w:p>');
      } else {
        out.push('<w:p>' + cells.map((ps) => ps.filter(Boolean).join('<w:r><w:t xml:space="preserve"> </w:t></w:r>')).join(between) + '</w:p>');
      }
    }
    this._spliceBody(parts.at, parts.end, out.join('') || '<w:p/>');
    return this;
  }

  /**
   * Insert → Table → Convert Text to Table: the body's paragraphs from one to
   * another as the rows of a table, each split into cells at its tabs or its
   * commas, as wide as its longest row and ruled as a new table is.
   */
  textToTable(from, to, separator = 'tab') {
    const ps = [];
    for (let i = Math.min(from, to); i <= Math.max(from, to); i++) {
      const p = this.editParagraph(i);
      if (!p) throw new Error('no paragraph at index ' + i);
      if (p.container) throw new Error('The words to make a table of are in a table already.');
      ps.push(p);
    }
    const textOf = (xml) => [...xml.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => (m[0] === '<w:tab/>' ? '\t' : unesc(m[1]))).join('');
    const rows = ps.map((p) => textOf(p.xml).split(separator === 'comma' ? ',' : '\t').map((t) => (separator === 'comma' ? t.trim() : t)));
    const cols = Math.max(1, Math.min(63, ...rows.map((r) => r.length)));
    const colW = Math.max(240, Math.floor(this._contentWidthTwips() / cols));
    const borders = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => '<w:' + side + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>').join('') + '</w:tblBorders>';
    const cell = (text) => '<w:tc><w:tcPr><w:tcW w:w="' + colW + '" w:type="dxa"/></w:tcPr>' + (text ? '<w:p><w:r><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>' : '<w:p/>') + '</w:tc>';
    const tbl = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>' + borders + '</w:tblPr><w:tblGrid>' + ('<w:gridCol w:w="' + colW + '"/>').repeat(cols) + '</w:tblGrid>'
      + rows.map((r) => '<w:tr>' + Array.from({ length: cols }, (_, c) => cell(r[c] ?? '')).join('') + '</w:tr>').join('') + '</w:tbl>';
    const { body } = this._body();
    const first = ps[0];
    const last = ps[ps.length - 1];
    const after = body.slice(last.end);
    const spacer = after === '' || /^<w:(tbl|sectPr)\b/.test(after) ? '<w:p/>' : '';
    this._spliceBody(first.start, last.end, tbl + spacer);
    return this;
  }

  /**
   * Table Layout → Split Table: the rows from this one down become a table of
   * their own under an empty paragraph, with the same properties and grid; a
   * merge down a column that crosses the split refuses. The first row cannot
   * split a table from nothing.
   */
  splitTable(tableStart, rowIndex) {
    const parts = this._tableParts(tableStart);
    if (rowIndex <= 0 || rowIndex >= parts.rows.length) throw new Error('Put the caret in the row the second table should start with — not the first.');
    const { body } = this._body();
    // A cell of this row that carries on a merge from above would lose its start.
    const below = body.slice(parts.rows[rowIndex].start, parts.rows[rowIndex].end);
    const carriesOn = this._rowCellSpans(below).some((c) => {
      const cell = below.slice(c.start, c.end);
      return /<w:vMerge\b(?![^>]*w:val="restart")/.test(cell.slice(0, Math.max(0, cell.indexOf('<w:p'))));
    });
    if (carriesOn) throw new Error('A merge down a column crosses this row — split the merged cells first.');
    // The head of the table — its properties and grid — goes with both halves.
    const head = body.slice(parts.at, parts.rows[0].start);
    // A header row is not repeated into the second table by hand; it carries on as a property of the rows.
    this._spliceBody(parts.rows[rowIndex].start, parts.rows[rowIndex].start, '</w:tbl><w:p/>' + head);
    return this;
  }

  /**
   * Table Layout → AutoFit: to the window (the table as wide as the text, its
   * columns in proportion), to fixed column widths (laid out as the grid
   * says), or to its contents (each column as wide as its words want).
   */
  setTableAutoFit(tableStart, mode) {
    if (!['window', 'fixed', 'contents'].includes(mode)) throw new Error('a table fits its window, its contents or fixed widths');
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:tblW\b[^>]*\/>/g, '').replace(/<w:tblLayout\b[^>]*\/>/g, '');
      const width = mode === 'window' ? '<w:tblW w:w="5000" w:type="pct"/>' : '<w:tblW w:w="0" w:type="auto"/>';
      const layout = mode === 'fixed' ? '<w:tblLayout w:type="fixed"/>' : mode === 'contents' ? '<w:tblLayout w:type="autofit"/>' : '';
      // tblW after the style, the floating position, overlap, direction and band sizes; tblLayout after the shading.
      const lead = /^(?:<w:tblStyle\b[^>]*\/>|<w:tblpPr\b[^>]*\/>|<w:tblOverlap\b[^>]*\/>|<w:bidiVisual\b[^>]*\/>|<w:tblStyleRowBandSize\b[^>]*\/>|<w:tblStyleColBandSize\b[^>]*\/>)*/.exec(inner)[0];
      inner = lead + width + inner.slice(lead.length);
      if (!layout) return inner;
      const after = /<w:(tblCellMar|tblLook|tblCaption|tblDescription|tblPrChange)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + layout + inner.slice(after.index) : inner + layout;
    });
  }

  /** Table Properties → Alignment: the table at the left margin, centred or at the right (w:jc after its width). */
  setTableAlign(tableStart, align) {
    if (!['left', 'center', 'right'].includes(align)) throw new Error('a table sits at the left, the centre or the right');
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:jc\b[^>]*\/>/g, '');
      if (align === 'left') return inner;
      const el = '<w:jc w:val="' + align + '"/>';
      const after = /<w:(tblCellSpacing|tblInd|tblBorders|shd|tblLayout|tblCellMar|tblLook|tblCaption|tblDescription|tblPrChange)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /** Table Layout → Cell Margins: the room inside every cell, in twips, as the table's default (w:tblCellMar). */
  setTableCellMargins(tableStart, { top = 0, left = 108, bottom = 0, right = 108 } = {}) {
    const tw = (v) => Math.max(0, Math.min(1440, Math.round(Number(v) || 0)));
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:tblCellMar\b[^>]*>[\s\S]*?<\/w:tblCellMar>|<w:tblCellMar\b[^>]*\/>/g, '');
      const el = '<w:tblCellMar><w:top w:w="' + tw(top) + '" w:type="dxa"/><w:left w:w="' + tw(left) + '" w:type="dxa"/><w:bottom w:w="' + tw(bottom) + '" w:type="dxa"/><w:right w:w="' + tw(right) + '" w:type="dxa"/></w:tblCellMar>';
      const after = /<w:(tblLook|tblCaption|tblDescription|tblPrChange)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /** Table Layout → Text Direction: one cell's words across, or turned to read upwards or downwards (w:textDirection). */
  setTableCellDirection(tableStart, rowIndex, cellIndex, dir) {
    if (dir != null && !['up', 'down'].includes(dir)) throw new Error('a cell\'s words run across, up or down');
    return this._editCellProps(tableStart, rowIndex, cellIndex, (inner) => {
      inner = inner.replace(/<w:textDirection\b[^>]*\/>/g, '');
      if (!dir) return inner;
      const el = '<w:textDirection w:val="' + (dir === 'up' ? 'btLr' : 'tbRl') + '"/>';
      const after = /<w:(tcFitText|vAlign|hideMark|headers|cellIns|cellDel|cellMerge)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /**
   * Table Layout → Formula: an = field in a cell, worked out as Word works
   * one out — numbers, cell references (B2, a range B2:B4, the column a
   * letter and the row a number), + - * / and brackets, and SUM, AVERAGE,
   * COUNT, MAX, MIN, PRODUCT or ABS of them or of the cells ABOVE, LEFT,
   * BELOW or RIGHT (the numbers next to the cell, up to the first that is
   * not one). Its result is shown in the cell's first paragraph, as Word
   * shows a field's last result; a number format (`#,##0`, `#,##0.00`, `0`,
   * `0%`) shapes it and is kept as the field's \\# switch.
   */
  insertTableFormula(tableStart, rowIndex, cellIndex, formula, format = null) {
    const parts = this._tableParts(tableStart);
    const { body } = this._body();
    const text = String(formula || '').trim();
    const shown = formatFormulaResult(tableFormulaValue(text, this._cellTexts(parts, body), rowIndex, cellIndex), format);
    const instr = ' ' + text.replace(/\s+/g, '') + (format ? ' \\# "' + format + '"' : '') + ' ';
    const field = '<w:fldSimple w:instr="' + esc(instr) + '"><w:r><w:t xml:space="preserve">' + esc(shown) + '</w:t></w:r></w:fldSimple>';
    // In the cell's first paragraph, in place of what was there.
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    const rowXml = body.slice(row.start, row.end);
    const cell = this._rowCellSpans(rowXml)[cellIndex];
    if (!cell) throw new Error('no cell ' + cellIndex + ' in that row');
    const cellXml = rowXml.slice(cell.start, cell.end);
    const p = /<w:p\b[^>]*\/>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/.exec(cellXml.replace(/<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/, (t) => ' '.repeat(t.length)));
    if (!p) throw new Error('that cell has no paragraph');
    const old = cellXml.slice(p.index, p.index + p[0].length);
    const pPr = /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(old)?.[0] ?? '';
    const replaced = '<w:p>' + pPr + field + '</w:p>';
    const at = row.start + cell.start + p.index;
    this._spliceBody(at, at + old.length, replaced);
    return this;
  }

  /**
   * Update Field over the tables: every = field in a table cell worked out
   * again from the numbers it reads now, its result shown in its format.
   * Answers how many it updated.
   */
  updateTableFormulas() {
    const { body } = this._body();
    const tables = [];
    const scan = /<w:tbl\b[^>]*?(\/?)>|<\/w:tbl>/g;
    let depth = 0;
    let m;
    while ((m = scan.exec(body))) {
      if (m[0] === '</w:tbl>') { depth -= 1; continue; }
      if (m[1] === '/') continue;
      // Every table, nested ones too: each is worked out from its own cells.
      tables.push(m.index);
      depth += 1;
    }
    const edits = [];
    for (const tableStart of tables) {
      const parts = this._tableParts(tableStart);
      const texts = this._cellTexts(parts, body);
      parts.rows.forEach((row, r) => {
        const rowXml = body.slice(row.start, row.end);
        this._rowCellSpans(rowXml).forEach((cell, c) => {
          // A table nested in this cell is blanked (same length, so offsets
          // hold): its formulas belong to it, not to the cell around it.
          const cellXml = blankNestedTables(rowXml.slice(cell.start, cell.end));
          for (const f of cellXml.matchAll(/<w:fldSimple\b[^>]*\bw:instr="\s*(=[^"]*?)\s*"[^>]*>([\s\S]*?)<\/w:fldSimple>/g)) {
            const instr = unesc(f[1]);
            const picture = /\\#\s*(?:"([^"]+)"|(\S+))/.exec(instr);
            const format = picture ? picture[1] ?? picture[2] : null;
            const formula = instr.replace(/\\#\s*(?:"[^"]*"|\S+)/, '').trim();
            let shown;
            try { shown = formatFormulaResult(tableFormulaValue(formula, texts, r, c), format); } catch { continue; }
            const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(f[2])?.[0] ?? '';
            const resultStart = row.start + cell.start + f.index + f[0].indexOf('>') + 1;
            edits.push({ start: resultStart, end: resultStart + f[2].length, xml: '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(shown) + '</w:t></w:r>' });
          }
          // Word's own = fields are complex ones: a begin, the instruction in
          // instrText runs, a separate, the result's runs and an end. The
          // result's runs are worked out again the same way; a field with
          // another inside it is left as it is.
          for (const f of cellXml.matchAll(COMPLEX_FIELD)) {
            if (/fldCharType="begin"/.test(f[1] + f[2])) continue;
            const instr = unesc([...f[1].matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g)].map((t) => t[1]).join('')).trim();
            if (!instr.startsWith('=')) continue;
            const picture = /\\#\s*(?:"([^"]+)"|(\S+))/.exec(instr);
            const format = picture ? picture[1] ?? picture[2] : null;
            const formula = instr.replace(/\\#\s*(?:"[^"]*"|\S+)/, '').trim();
            let shown;
            try { shown = formatFormulaResult(tableFormulaValue(formula, texts, r, c), format); } catch { continue; }
            const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(f[2])?.[0] ?? '';
            const [from, to] = f.indices[2];
            edits.push({ start: row.start + cell.start + from, end: row.start + cell.start + to, xml: '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(shown) + '</w:t></w:r>' });
          }
        });
      });
    }
    // Back to front, so each leaves the offsets before it where they were.
    for (const e of edits.sort((a, b) => b.start - a.start)) this._spliceBody(e.start, e.end, e.xml);
    return edits.length;
  }

  /** A table's cells' words, as (row, cell) → text, for a formula to read. */
  _cellTexts(parts, body) {
    const rows = parts.rows.map((row) => {
      const rowXml = body.slice(row.start, row.end);
      return this._rowCellSpans(rowXml).map((c) => [...rowXml.slice(c.start, c.end).matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((t) => unesc(t[1])).join('').trim());
    });
    return (r, c) => (rows[r] && c >= 0 && c < rows[r].length ? rows[r][c] : null);
  }

  /** Table Properties → Alt Text: the table's title and description (w:tblCaption, w:tblDescription), or none. */
  setTableAltText(tableStart, { title = '', description = '' } = {}) {
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:tblCaption\b[^>]*\/>|<w:tblDescription\b[^>]*\/>/g, '');
      const el = (title ? '<w:tblCaption w:val="' + esc(title) + '"/>' : '') + (description ? '<w:tblDescription w:val="' + esc(description) + '"/>' : '');
      if (!el) return inner;
      const after = /<w:tblPrChange\b/.exec(inner);
      return after ? inner.slice(0, after.index) + el + inner.slice(after.index) : inner + el;
    });
  }

  /** Table Properties → Preferred width: a share of the text width (`pct`, in percent), a fixed width (`dxa`, in twips) or none (`auto`). */
  setTableWidth(tableStart, { type = 'auto', value = 0 } = {}) {
    if (!['auto', 'pct', 'dxa'].includes(type)) throw new Error('a table\'s width is a share of the text, a fixed width or none');
    const w = type === 'pct' ? Math.round(Math.max(1, Math.min(100, Number(value) || 100)) * 50) : type === 'dxa' ? Math.round(Math.max(144, Math.min(31680, Number(value) || 0))) : 0;
    return this._editTableProps(tableStart, (inner) => {
      inner = inner.replace(/<w:tblW\b[^>]*\/>/g, '');
      const el = '<w:tblW w:w="' + w + '" w:type="' + type + '"/>';
      const lead = /^(?:<w:tblStyle\b[^>]*\/>|<w:tblpPr\b[^>]*\/>|<w:tblOverlap\b[^>]*\/>|<w:bidiVisual\b[^>]*\/>|<w:tblStyleRowBandSize\b[^>]*\/>|<w:tblStyleColBandSize\b[^>]*\/>)*/.exec(inner)[0];
      return lead + el + inner.slice(lead.length);
    });
  }

  /** Table Properties → Row: whether a row may break across pages (w:cantSplit). */
  setTableRowCantSplit(tableStart, rowIndex, on) {
    const parts = this._tableParts(tableStart);
    const row = parts.rows[rowIndex];
    if (!row) throw new Error('no row ' + rowIndex + ' in this table');
    this._editRowProps(row, (inner) => {
      inner = inner.replace(/<w:cantSplit\b[^>]*\/>/g, '');
      if (!on) return inner;
      // cantSplit leads, before the height and the header mark, as Word writes it.
      const after = /<w:(trHeight|tblHeader|tblCellSpacing|jc|hidden)\b/.exec(inner);
      return after ? inner.slice(0, after.index) + '<w:cantSplit/>' + inner.slice(after.index) : inner + '<w:cantSplit/>';
    });
    return this;
  }

  deleteTable(tableStart) {
    const parts = this._tableParts(tableStart);
    // A document must keep a paragraph for the caret to land in; if the
    // table was the whole body, one takes its place.
    const replacement = this.paragraphs().length ? '' : '<w:p/>';
    this._spliceBody(parts.at, parts.end, replacement);
    return this;
  }

  /**
   * Each revision its own `w:id`, as the schema asks. A change made in one
   * stroke over several runs or paragraphs — a selection deleted across a
   * paragraph mark — is written as several `w:del`s from the one change;
   * the second and later of an id are given fresh ones. Word groups changes
   * by author and time, not by id, so nothing a reader sees moves.
   */
  _uniqueRevisionIds() {
    const kinds = /(<w:(?:ins|del|rPrChange|pPrChange|sectPrChange|tblPrChange|tblPrExChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge|moveFrom|moveTo)\b[^>]*\bw:id=")(\d+)(")/g;
    const seen = new Set();
    let repeated = false;
    for (const m of this.xml.matchAll(kinds)) { if (seen.has(m[2])) { repeated = true; break; } seen.add(m[2]); }
    if (!repeated) return;
    let next = this.nextTrackChangeId();
    seen.clear();
    this.xml = this.xml.replace(kinds, (whole, before, id, after) => {
      if (!seen.has(id)) { seen.add(id); return whole; }
      return before + String(next++) + after;
    });
  }

  /** Flush and return package bytes. */
  save() {
    if (this.dirty) { this._uniqueRevisionIds(); this.pkg.write_(this.mainPart, this.xml); this._flushed = this.xml; }
    return this.pkg.write();
  }

  modifiedParts() {
    if (this.dirty) { this._uniqueRevisionIds(); this.pkg.write_(this.mainPart, this.xml); this._flushed = this.xml; }
    return this.pkg.modifiedParts();
  }
}

/** A paragraph of `text` in the look of a cell's first paragraph: its properties and its first run's. */
function paragraphLike(tcXml, text) {
  const first = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/.exec(tcXml)?.[0] ?? '';
  const pPr = (/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(first)?.[0] ?? '')
    .replace(/<w:(?:pPrChange|rPrChange|sectPr)\b[\s\S]*?<\/w:(?:pPrChange|rPrChange|sectPr)>/g, '')
    .replace(/<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\/>/g, '');
  const run = /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<w:t\b/.exec(first)?.[0] ?? '';
  const rPr = (/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(run)?.[0] ?? '').replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/g, '');
  const words = String(text ?? '');
  if (!words) return '<w:p>' + pPr + '</w:p>';
  const body = words.split('\t').map((piece) => (piece ? '<w:t xml:space="preserve">' + esc(piece) + '</w:t>' : '')).join('<w:tab/>');
  return '<w:p>' + pPr + '<w:r>' + rPr + body + '</w:r></w:p>';
}

/**
 * A complex field, begin to end: (1) the runs between the begin and the
 * separate, holding its instruction, and (2) its result's runs, between the
 * separate and the end. Indices are kept, to put a new result in place.
 */
const RUN_WITH = (type) => `<w:r\\b[^>]*>(?:(?!<\\/w:r>)[\\s\\S])*?<w:fldChar\\b[^>]*w:fldCharType="${type}"[^>]*\\/>(?:(?!<\\/w:r>)[\\s\\S])*?<\\/w:r>`;
const COMPLEX_FIELD = new RegExp(`${RUN_WITH('begin')}([\\s\\S]*?)${RUN_WITH('separate')}([\\s\\S]*?)(?=${RUN_WITH('end')})`, 'gd');

/**
 * One story's tracked changes resolved in place — accepted (`keep`) or
 * rejected: the words, the moves and the formatting, as the body's
 * paragraphs are resolved; a tracked paragraph mark loses its mark.
 */
export function resolveTrackedXml(xml, keep) {
  const ins = /<w:ins\b(?![^>]*\/>)[^>]*>([\s\S]*?)<\/w:ins>/g;
  const del = /<w:del\b(?![^>]*\/>)[^>]*>([\s\S]*?)<\/w:del>/g;
  let out = keep
    ? xml.replace(ins, '$1').replace(del, '')
    : xml.replace(ins, '').replace(del, (whole, inner) => inner
      .replace(/<w:delText\b([^>]*)\/>/g, '<w:t$1/>')
      .replace(/<w:delText\b([^>]*)>/g, '<w:t$1>')
      .replace(/<\/w:delText>/g, '</w:t>')
      .replace(/<(\/?)w:delInstrText\b/g, '<$1w:instrText'));
  const movedFrom = /<w:moveFrom\b(?![^>]*\/>)[^>]*>([\s\S]*?)<\/w:moveFrom>/g;
  const movedTo = /<w:moveTo\b(?![^>]*\/>)[^>]*>([\s\S]*?)<\/w:moveTo>/g;
  out = (keep ? out.replace(movedFrom, '').replace(movedTo, '$1') : out.replace(movedFrom, '$1').replace(movedTo, ''))
    .replace(/<w:move(?:From|To)Range(?:Start|End)\b[^>]*\/>/g, '');
  // A paragraph mark put in or taken out: the mark goes, the paragraphs stay.
  out = out.replace(/<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\/>/g, '');
  // The paragraph's own formatting: kept as it is, or put back as it was.
  out = out.replace(/<w:pPr\b[^>]*>((?:(?!<\/w:pPr>)[\s\S])*?)<w:pPrChange\b[^>]*>\s*(?:<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>|<w:pPr\b[^>]*\/>)\s*<\/w:pPrChange>((?:(?!<\/w:pPr>)[\s\S])*?)<\/w:pPr>/g, (whole, nowA, was, nowB) => {
    if (keep) return '<w:pPr>' + nowA + nowB + '</w:pPr>';
    const markProps = /<w:rPr\b[\s\S]*?<\/w:rPr>/.exec(nowA + nowB)?.[0] ?? '';
    const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(nowA + nowB)?.[0] ?? '';
    return '<w:pPr>' + (was ?? '') + markProps + sect + '</w:pPr>';
  });
  // Formatting changed on runs: kept as it is now, or put back as it was.
  const fmt = /<w:rPr\b[^>]*>((?:(?!<\/w:rPr>|<w:rPrChange\b)[\s\S])*)<w:rPrChange\b[^>]*>\s*<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>\s*<\/w:rPrChange>\s*<\/w:rPr>|<w:rPr\b[^>]*>((?:(?!<\/w:rPr>|<w:rPrChange\b)[\s\S])*)<w:rPrChange\b[^>]*>\s*<w:rPr\b[^>]*\/>\s*<\/w:rPrChange>\s*<\/w:rPr>/g;
  out = out.replace(fmt, (whole, nowA, was, nowB) => {
    const props = keep ? (nowA ?? nowB ?? '') : (was ?? '');
    return props.trim() ? '<w:rPr>' + props + '</w:rPr>' : '';
  });
  return out.replace(/<w:pPr\b[^>]*>\s*<\/w:pPr>/g, '');
}

/**
 * A paragraph's runs with comment `id` on the words from text offset `from`
 * to `to` (Infinity for the paragraph's end): a run of words is cut at
 * either end; a field, a control, an equation or a note reference, being
 * one thing, is in the range whole when any of it is.
 */
function withComment(runs, from, to, id) {
  const out = [];
  let seen = 0;
  const add = (r) => ({ ...r, comments: [...new Set([...(r.comments || []), id])] });
  for (const r of runs) {
    const len = r.text.length;
    const start = seen;
    const end = seen + len;
    seen = end;
    const atomic = r.field || r.control || r.math || r.noteRef || r.noteMark;
    // A deletion has no words of its own: it is in the range when it stands inside it.
    if (len === 0) { out.push(r.del && start > from && start < to ? add(r) : r); continue; }
    if (end <= from || start >= to) { out.push(r); continue; }
    if (atomic || (start >= from && end <= to)) { out.push(add(r)); continue; }
    const a = Math.max(from, start) - start;
    const b = Math.min(to, end) - start;
    if (a > 0) out.push({ ...r, text: r.text.slice(0, a) });
    out.push(add({ ...r, text: r.text.slice(a, b) }));
    if (b < len) out.push({ ...r, text: r.text.slice(b) });
  }
  return out;
}

/**
 * Whether every comment range mark in a paragraph stands between its runs,
 * where the run model carries it (runs.js `comments`), rather than inside a
 * link, a tracked change, a field or a control, where it does not.
 */
function commentMarksAtTop(paragraphXml) {
  const all = (String(paragraphXml).match(COMMENT_MARKS) || []).length;
  const outer = String(paragraphXml).replace(/<w:(hyperlink|ins|del|fldSimple|sdt|smartTag|customXml|moveFrom|moveTo)\b(?![^>]*\/>)[^>]*>[\s\S]*?<\/w:\1>/g, '');
  return (outer.match(COMMENT_MARKS) || []).length === all;
}

// ---- one style's look, for Modify Style ------------------------------------

/** The rPr children in the schema's order, which a style's run properties keep. */
const STYLE_RPR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike',
  'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden',
  'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
  'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout',
  'specVanish', 'oMath',
];

/** The pPr children in the schema's order. */
const STYLE_PPR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
  'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku',
  'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi',
  'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
  'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap',
  'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange',
];

/** A paragraph style's whole element in a styles part, by id: the match, or null. */
function styleElementOf(xml, id) {
  const quoted = id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp('<w:style\\b(?=[^>]*\\bw:type="paragraph")(?=[^>]*\\bw:styleId="' + quoted + '")[^>]*?(?:/>|>[\\s\\S]*?</w:style>)').exec(xml);
}

/** The top-level elements of some xml, as { tag, start, end }; a w: element's tag is its local name. */
function topElements(inner) {
  const out = [];
  let depth = 0;
  let start = -1;
  let tag = null;
  for (const m of inner.matchAll(/<(\/?)([\w]+):([\w]+)\b[^>]*?(\/?)>/g)) {
    const name = m[2] === 'w' ? m[3] : m[2] + ':' + m[3];
    if (m[1]) {
      depth -= 1;
      if (depth === 0) { out.push({ tag, start, end: m.index + m[0].length }); start = -1; tag = null; }
    } else if (m[4]) {
      if (depth === 0) out.push({ tag: name, start: m.index, end: m.index + m[0].length });
    } else {
      if (depth === 0) { start = m.index; tag = name; }
      depth += 1;
    }
  }
  return out;
}

/** A style's pPr or rPr taken out: its inner xml, and the style's inner xml without it. */
function takeStyleChild(inner, tag) {
  const el = topElements(inner).find((c) => c.tag === tag);
  if (!el) return { inner: '', rest: inner };
  const xml = inner.slice(el.start, el.end);
  const body = /\/>$/.test(xml) && !xml.includes('</') ? '' : xml.replace(/^<w:\w+\b[^>]*>/, '').replace(/<\/w:\w+>$/, '');
  return { inner: body, rest: inner.slice(0, el.start) + inner.slice(el.end) };
}

/** Replace (or, with null, remove) one child of a pPr or rPr, kept in the schema's order. */
function setStyleChild(inner, tag, element, order) {
  let out = inner;
  for (const el of topElements(out).filter((c) => c.tag === tag).reverse()) out = out.slice(0, el.start) + out.slice(el.end);
  if (element == null) return out;
  const rank = (t) => { const i = order.indexOf(t); return i === -1 ? order.length : i; };
  const mine = rank(tag);
  const next = topElements(out).find((c) => rank(c.tag) > mine);
  return next ? out.slice(0, next.start) + element + out.slice(next.start) : out + element;
}

// References: citations and a bibliography (references.js).
installReferences(Document);

export { WORD_NS };
