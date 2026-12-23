// Words replaced in a presentation: in the shapes, tables and notes of one
// slide or of all of them. The words are rewritten in place in each paragraph,
// so the runs keep their own looks and every other part of the file is carried
// as it was. Nothing else about a presentation is changed here.

import { OoxmlPackage, attrs } from '@rutba/ooxml/package';
import { findAll } from '@rutba/editing/find';
import { paragraphText, replaceInParagraph } from '@rutba/proofing/wordml';

/** Characters XML cannot hold at all. */
const UNWRITABLE = /[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;
const words = (value, what) => {
  if (!['string', 'number', 'boolean'].includes(typeof value)) throw new Error('Give ' + what + ' as words.');
  const s = String(value).replace(UNWRITABLE, '');
  if (/[\t\n\r]/.test(s)) throw new Error(what + ' is one line of words: no line breaks or tabs.');
  return s;
};

const PARAGRAPH = /<a:p(?:\s[^>]*)?\/>|<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g;
const paragraphsOf = (xml, offset = 0) => [...xml.matchAll(PARAGRAPH)].map((m) => ({ start: offset + m.index, end: offset + m.index + m[0].length, xml: m[0] }));
const wordsOf = (p) => paragraphText(p.xml, { ns: 'a' }).text;

/** A part's paragraphs, and each one's copy for readers that take the fallback. */
function paragraphsIn(xml) {
  const fallbacks = [...xml.matchAll(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g)].map((m) => [m.index, m.index + m[0].length]);
  const all = paragraphsOf(xml);
  const inFallback = (p) => fallbacks.some(([a, b]) => p.start >= a && p.start < b);
  const own = all.filter((p) => !inFallback(p)).map((p) => ({ ...p, twins: [] }));
  for (const block of xml.matchAll(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/g)) {
    const end = block.index + block[0].length;
    const chosen = own.filter((p) => p.start >= block.index && p.start < end);
    const copies = all.filter((p) => p.start >= block.index && p.start < end && inFallback(p));
    copies.forEach((copy, i) => { if (chosen[i] && wordsOf(chosen[i]) === wordsOf(copy)) chosen[i].twins.push(copy); });
  }
  return own;
}

const relsOf = (pkg, part, kind) => pkg.rels(part)
  .filter((r) => String(r.Type).endsWith('/' + kind) && r.TargetMode !== 'External')
  .map((r) => OoxmlPackage.resolveTarget(part, r.Target))
  .filter((target) => pkg.has(target));

/** The slide parts in the order they are shown. */
function slidesOf(pkg) {
  const main = pkg.mainDocument();
  const targets = new Map(pkg.rels(main).map((r) => [r.Id, r.Target]));
  return [...pkg.text(main).matchAll(/<p:sldId\b([^>]*?)\/?>/g)]
    .map((m) => targets.get(attrs(m[1])['r:id']))
    .filter(Boolean)
    .map((target) => OoxmlPackage.resolveTarget(main, target))
    .filter((part) => pkg.has(part));
}

function replaceWords(pkg, change) {
  const find = words(change.find, '"find"');
  if (!find) throw new Error('Give the words to find.');
  const replacement = words(change.with, '"with" (empty words to remove what is found)');
  const matchCase = change.match_case !== false;
  let slides = slidesOf(pkg);
  if (change.slide !== undefined) {
    const n = Number(change.slide);
    if (!Number.isInteger(n) || n < 1 || n > slides.length) throw new Error('there is no slide ' + change.slide + ': the presentation has ' + slides.length + '.');
    slides = [slides[n - 1]];
  }
  let places = 0;
  for (const part of slides.flatMap((s) => [s, ...relsOf(pkg, s, 'notesSlide')])) {
    const xml = pkg.text(part);
    const edits = [];
    for (const p of paragraphsIn(xml)) {
      const found = findAll(wordsOf(p), find, { matchCase });
      if (!found.length) continue;
      places += found.length;
      for (const target of [p, ...p.twins]) {
        const next = [...found].reverse().reduce((x, m) => replaceInParagraph(x, m.start, m.end, replacement, { ns: 'a' }), target.xml);
        edits.push({ start: target.start, end: target.end, xml: next });
      }
    }
    if (edits.length) pkg.write_(part, edits.sort((a, z) => z.start - a.start).reduce((out, e) => out.slice(0, e.start) + e.xml + out.slice(e.end), xml));
  }
  if (!places) throw new Error('nothing ' + (change.slide === undefined ? 'in the presentation' : 'on slide ' + change.slide) + ' reads "' + find + '".');
  return places;
}

export const SLIDE_CHANGES = ['replace_words'];

/** The changes made together. Returns { bytes, counts, notes }; throws, naming the change, when one cannot be made. */
export function changePresentation(bytes, changes) {
  const pkg = OoxmlPackage.read(bytes);
  const counts = changes.map((change, i) => {
    if (change?.do !== 'replace_words') throw new Error('Change ' + (i + 1) + ': "do" is replace_words.');
    try {
      return { do: change.do, places: replaceWords(pkg, change) };
    } catch (err) {
      throw new Error('Change ' + (i + 1) + ' (' + change.do + '): ' + err.message);
    }
  });
  return { bytes: pkg.write(), counts, notes: [] };
}
