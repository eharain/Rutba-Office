// The named changes to a Word document. Bytes in, bytes out: each change opens
// the document Office's own way, does the one thing and writes it back, so
// every part it was not asked about is carried as it was. A change that finds
// nothing throws, and the caller then writes no file at all.
//
// Words are replaced in place in the XML (the proofing helpers that join words
// split over several runs), because that leaves the runs, anchors and fields
// around them untouched. With tracked changes on, the replacement goes through
// the editor's own recording path instead, and is refused where that path
// cannot reach a place.

import { Document } from '@rutba/ooxml/document';
import { esc } from '@rutba/ooxml/package';
import { readControl, withControlValue } from '@rutba/ooxml/forms';
import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { findAll } from '@rutba/editing/find';
import { paragraphsIn, textBoxesIn, paragraphText, replaceInParagraph } from '@rutba/proofing/wordml';

export const AUTHOR = 'AI app';

/** Characters XML cannot hold at all. */
const UNWRITABLE = /[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;
const words = (value, what) => {
  if (!['string', 'number', 'boolean'].includes(typeof value)) throw new Error('Give ' + what + ' as words.');
  const s = String(value).replace(UNWRITABLE, '');
  if (/[\t\n\r]/.test(s)) throw new Error(what + ' is one line of words: no line breaks or tabs.');
  return s;
};
const list = (value, what) => {
  if (!Array.isArray(value) || !value.length) throw new Error('Give ' + what + ' as a list with something in it.');
  return value;
};

/** Is the document recording changes, by its own switch or because it is locked to it? */
export function recording(doc) {
  const lock = doc.documentProtection();
  return doc.trackRevisions() || !!(lock && lock.enforced && lock.edit === 'trackedChanges');
}

/** The parts that hold words, in the order places are numbered in: the body, then headers, footers and notes. */
function stories(doc) {
  const of = (kind) => doc.pkg.rels(doc.mainPart)
    .filter((r) => String(r.Type).endsWith('/' + kind))
    .map((r) => doc.pkg.constructor.resolveTarget(doc.mainPart, r.Target))
    .filter((part) => doc.pkg.has(part));
  return [doc.mainPart, ...of('header'), ...of('footer'), ...of('footnotes'), ...of('endnotes')];
}

/** The text boxes of one part that carry words, and their older-reader copies paired with them. */
function boxesIn(xml) {
  const boxes = textBoxesIn(xml);
  const twins = [];
  for (const block of xml.matchAll(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/g)) {
    const inside = boxes.filter((b) => b.start > block.index && b.start < block.index + block[0].length);
    const fallback = /<mc:Fallback>[\s\S]*?<\/mc:Fallback>/.exec(block[0]);
    if (!fallback) continue;
    const at = block.index + fallback.index;
    const copies = [...fallback[0].matchAll(/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/g)];
    copies.forEach((c, i) => {
      if (!inside[i]) return;
      const start = at + c.index + c[0].indexOf('>') + 1;
      twins.push({ of: inside[i], start, paragraphs: paragraphsIn(c[1]) });
    });
  }
  return { boxes, twins };
}

/** The content controls of one part whose words are locked against editing. */
const lockedIn = (controls) => controls.filter((c) => readControl(c.xml).noEdit);

/**
 * Every place the words stand, numbered from 1: the body and its boxes first,
 * then the other parts. A place with any of its letters inside a content
 * control is marked, and says too whether that control is locked. A locked
 * place keeps its number.
 */
function placesOf(doc, find, matchCase) {
  const places = [];
  const look = (part, box, paragraphs, controls, offset) => paragraphs.forEach((p, i) => {
    const { text, pieces } = paragraphText(p.xml);
    for (const m of findAll(text, find, { matchCase })) {
      const within = (ranges) => ranges.length > 0 && pieces.some((x) => x.to > m.start && x.from < m.end
        && ranges.some((c) => offset + p.start + x.openStart > c.start && offset + p.start + x.openStart < c.end));
      places.push({ part, box, paragraph: i, from: m.start, to: m.end, control: within(controls.all), locked: within(controls.locked) });
    }
  });
  const parts = stories(doc);
  const read = (part) => (part === doc.mainPart ? doc.xml : doc.pkg.text(part));
  for (const part of parts) {
    const xml = read(part);
    const all = controlsIn(xml);
    const controls = { all, locked: lockedIn(all) };
    look(part, null, paragraphsIn(xml), controls, 0);
    boxesIn(xml).boxes.forEach((b, k) => look(part, k, b.paragraphs, controls, b.start));
  }
  return places;
}

/** The chosen places of one paragraph rewritten, the last first so the earlier offsets hold. */
const rewritten = (pXml, places, replacement) => [...places].sort((a, z) => z.from - a.from)
  .reduce((xml, m) => replaceInParagraph(xml, m.from, m.to, replacement), pXml);

const splice = (xml, edits) => [...edits].sort((a, z) => z.start - a.start)
  .reduce((out, e) => out.slice(0, e.start) + e.xml + out.slice(e.end), xml);

/** One part with its chosen places replaced: the text boxes first, then the paragraphs around them. */
function replacedPart(xml, places, replacement) {
  let out = xml;
  const inBoxes = places.filter((p) => p.box !== null);
  if (inBoxes.length) {
    const { boxes, twins } = boxesIn(out);
    const edits = [];
    const edit = (box, k, paragraph) => {
      const mine = inBoxes.filter((p) => p.box === k && p.paragraph === paragraph);
      const p = box.paragraphs[paragraph];
      if (mine.length && p) edits.push({ start: box.start + p.start, end: box.start + p.end, xml: rewritten(p.xml, mine, replacement) });
    };
    boxes.forEach((box, k) => box.paragraphs.forEach((_, i) => edit(box, k, i)));
    for (const twin of twins) {
      const k = boxes.findIndex((b) => b.start === twin.of.start);
      twin.paragraphs.forEach((p, i) => {
        // Only a copy that reads the same is changed the same way.
        if (p && boxes[k].paragraphs[i] && paragraphText(p.xml).text === paragraphText(boxes[k].paragraphs[i].xml).text) edit(twin, k, i);
      });
    }
    out = splice(out, edits);
  }
  const plain = places.filter((p) => p.box === null);
  if (plain.length) {
    const paragraphs = paragraphsIn(out);
    const edits = [];
    paragraphs.forEach((p, i) => {
      const mine = plain.filter((m) => m.paragraph === i);
      if (mine.length) edits.push({ start: p.start, end: p.end, xml: rewritten(p.xml, mine, replacement) });
    });
    out = splice(out, edits);
  }
  return out;
}

const nothing = (find, occurrence, count) => new Error(
  !count ? 'nothing in the document reads "' + find + '".' : 'there is no place ' + occurrence + ': "' + find + '" stands in ' + count + ' place' + (count === 1 ? '' : 's') + '.',
);

function replaceWords(bytes, change) {
  const find = words(change.find, '"find"');
  if (!find) throw new Error('Give the words to find.');
  const replacement = words(change.with, '"with" (empty words to remove what is found)');
  const matchCase = change.match_case !== false;
  const occurrence = change.occurrence === undefined ? null : Number(change.occurrence);
  if (occurrence !== null && !(Number.isInteger(occurrence) && occurrence >= 1)) throw new Error('"occurrence" is a whole number from 1.');
  const doc = Document.open(bytes);
  const all = placesOf(doc, find, matchCase);
  const asked = occurrence === null ? all : all.slice(occurrence - 1, occurrence);
  if (!asked.length) throw nothing(find, occurrence, all.length);
  const chosen = asked.filter((p) => !p.locked);
  if (!chosen.length) {
    throw new Error((occurrence === null ? 'every place reading "' + find + '" is' : 'place ' + occurrence + ' of "' + find + '" is')
      + ' inside a content control locked against editing, so nothing is changed there.');
  }
  const left = asked.length - chosen.length;
  const note = !left ? null : left + (left === 1 ? ' place' : ' places') + ' reading "' + find + '" '
    + (left === 1 ? 'is inside a content control locked against editing and was left as it was.' : 'are inside content controls locked against editing and were left as they were.');
  if (recording(doc)) return { ...replaceRecorded(bytes, { find, replacement, matchCase, chosen, all, mainPart: doc.mainPart }), note };

  for (const part of new Set(chosen.map((p) => p.part))) {
    const mine = chosen.filter((p) => p.part === part);
    if (part === doc.mainPart) {
      doc.xml = replacedPart(doc.xml, mine, replacement);
      doc.dirty = true;
    } else {
      doc.pkg.write_(part, replacedPart(doc.pkg.text(part), mine, replacement));
    }
  }
  return { bytes: doc.save(), places: chosen.length, note };
}

/** The replacement as a tracked change, or a refusal where one of the places cannot be written so. */
function replaceRecorded(bytes, { find, replacement, matchCase, chosen, all, mainPart }) {
  const view = openDocx(bytes);
  const reached = view.blocks.reduce((n, _, i) => {
    const block = view.block(i);
    return block.structural ? n : n + findAll(block.text, find, { matchCase }).length;
  }, 0);
  // The editor reads no words inside a content control, so its places are the
  // body's places outside every control, numbered in the same order.
  const open = all.filter((p) => p.part === mainPart && !p.control);
  if (reached !== open.length || chosen.some((p) => !open.includes(p)) || !view.recording) {
    throw new Error('tracked changes are on, and not every place reading "' + find + '" can be written as a tracked change (a header, footer, note or a paragraph the editor does not rewrite).');
  }
  const only = chosen.length === open.length ? null : new Set(chosen.map((p) => open.indexOf(p) + 1));
  const places = view.replaceAll(find, replacement, { matchCase, author: AUTHOR, only });
  return { bytes: view.save(), places };
}

/** The content controls of one part, outermost first, each with where it stands. */
function controlsIn(xml) {
  const out = [];
  const open = [];
  for (const m of xml.matchAll(/<w:sdt>|<w:sdt\s[^>]*>|<\/w:sdt>/g)) {
    if (m[0] !== '</w:sdt>') open.push(m.index);
    else {
      const start = open.pop();
      if (start !== undefined) out.push({ start, end: m.index + m[0].length });
    }
  }
  return out.sort((a, z) => a.start - z.start).map((c) => ({ ...c, xml: xml.slice(c.start, c.end) }));
}

function fillField(bytes, change) {
  const field = String(change.field ?? '');
  if (!field) throw new Error('Give the title or tag of the content control as "field".');
  if (!['string', 'number', 'boolean'].includes(typeof change.value)) throw new Error('Give the new content as "value".');
  const value = typeof change.value === 'string' ? change.value.replace(UNWRITABLE, '') : change.value;
  const doc = Document.open(bytes);
  if (recording(doc)) throw new Error('tracked changes are on, and filling a content control cannot be written as a tracked change.');
  let places = 0;
  for (const part of stories(doc)) {
    const xml = part === doc.mainPart ? doc.xml : doc.pkg.text(part);
    const found = controlsIn(xml).filter((c) => {
      const { title, tag } = readControl(c.xml);
      return title === field || tag === field;
    });
    if (!found.length) continue;
    if (lockedIn(controlsIn(xml)).some((outer) => found.some((c) => outer.start < c.start && c.end <= outer.end))) {
      throw new Error('the control "' + field + '" stands inside a content control locked against editing.');
    }
    if (found.some((c, i) => found.slice(0, i).some((o) => c.start < o.end))) throw new Error('one control named "' + field + '" stands inside another of that name, so neither is filled.');
    const edits = found.map((c) => {
      const view = doc.controlView(c.xml);
      if (view.bound) throw new Error('the control "' + field + '" is filled from the document\'s own data, so it is not filled here.');
      return { ...c, xml: withControlValue(c.xml, value, { placeholder: view.placeholder }) };
    });
    places += edits.length;
    const next = splice(xml, edits);
    if (part === doc.mainPart) { doc.xml = next; doc.dirty = true; } else doc.pkg.write_(part, next);
  }
  if (!places) throw new Error('no content control has the title or tag "' + field + '".');
  return { bytes: doc.save(), places };
}

/** The body's own paragraphs, with what each one is: a heading, a list item or plain words. */
function bodyParagraphs(doc) {
  const styles = doc.paragraphStyles();
  const out = [];
  for (let i = 0; i < doc.editParagraphCount(); i++) {
    const p = doc.editParagraph(i);
    if (p.container != null || p.inSdt) continue;
    const name = styles[p.style]?.name ?? '';
    const heading = /^(?:Heading\d|Title)$/i.test(p.style ?? '') || /^(?:heading [1-9]|title)$/i.test(name)
      || /<w:outlineLvl\b[^>]*w:val="[0-8]"/.test(p.pPr ?? '');
    out.push({ index: i, xml: p.xml, text: String(p.text ?? '').trim(), heading, numbering: p.numbering ?? null });
  }
  return out;
}

function headingAt(paragraphs, wanted) {
  const same = (s) => s.trim().toLowerCase();
  const found = paragraphs.map((p, i) => (p.heading && same(p.text) === same(wanted) ? i : -1)).filter((i) => i >= 0);
  if (!found.length) throw new Error('no heading in the document reads "' + wanted + '".');
  if (found.length > 1) throw new Error(found.length + ' headings read "' + wanted + '", so it is not clear which is meant.');
  return found[0];
}

/** The paragraph and run properties a new paragraph takes from a neighbour. */
function lookOf(paragraph) {
  if (!paragraph) return { pPr: '', rPr: '' };
  const tidy = (s) => s
    .replace(/<w:(pPrChange|rPrChange|sectPr)\b(?![^>]*\/>)[\s\S]*?<\/w:\1>/g, '')
    .replace(/<w:(?:sectPr|ins|del|moveFrom|moveTo|pageBreakBefore|framePr)\b[^>]*\/>/g, '');
  const pPr = tidy(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(paragraph.xml)?.[0] ?? '');
  const run = /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<w:t\b/.exec(paragraph.xml.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, ''))?.[0] ?? '';
  return { pPr, rPr: tidy(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(run)?.[0] ?? '') };
}

/** The new paragraphs' XML: tracked insertions while the document records changes. */
function newParagraphs(doc, texts, { pPr, rPr }) {
  const tracked = recording(doc);
  let id = tracked ? doc.nextTrackChangeId() : 0;
  const date = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const stamp = () => ' w:id="' + (id++) + '" w:author="' + esc(AUTHOR) + '" w:date="' + date + '"';
  return texts.map((text) => {
    const run = text ? '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>' : '';
    if (!tracked) return '<w:p>' + pPr + run + '</w:p>';
    const mark = '<w:ins' + stamp() + '/>';
    const props = !pPr ? '<w:pPr><w:rPr>' + mark + '</w:rPr></w:pPr>'
      : /<w:rPr\b[^>]*\/>/.test(pPr) ? pPr.replace(/<w:rPr\b[^>]*\/>/, '<w:rPr>' + mark + '</w:rPr>')
        : /<w:rPr\b[^>]*>/.test(pPr) ? pPr.replace(/<w:rPr\b[^>]*>/, (open) => open + mark)
          : /<w:pPr\b[^>]*\/>/.test(pPr) ? '<w:pPr><w:rPr>' + mark + '</w:rPr></w:pPr>'
            : pPr.replace('</w:pPr>', '<w:rPr>' + mark + '</w:rPr></w:pPr>');
    return '<w:p>' + props + (run ? '<w:ins' + stamp() + '>' + run + '</w:ins>' : '') + '</w:p>';
  });
}

function addParagraphs(bytes, change) {
  const texts = list(change.paragraphs, '"paragraphs"').map((t) => words(t, 'each paragraph'));
  const doc = Document.open(bytes);
  const paragraphs = bodyParagraphs(doc);
  const plain = (p) => !p.heading && !p.numbering && p.text;
  if (change.after_heading !== undefined) {
    const at = headingAt(paragraphs, String(change.after_heading));
    const after = paragraphs.slice(at + 1);
    const next = after.findIndex((p) => p.heading);
    const like = after.slice(0, next < 0 ? after.length : next).find(plain);
    doc.insertParagraphsXml(paragraphs[at].index, newParagraphs(doc, texts, lookOf(like)));
  } else {
    const like = [...paragraphs].reverse().find(plain);
    doc.appendBodyParagraphsXml(newParagraphs(doc, texts, lookOf(like)));
  }
  return { bytes: doc.save(), places: texts.length };
}

function addListItems(bytes, change) {
  const texts = list(change.items, '"items"').map((t) => words(t, 'each item'));
  const doc = Document.open(bytes);
  const paragraphs = bodyParagraphs(doc);
  const isItem = (p) => p.numbering && !p.heading;
  let start = -1;
  if (change.after_heading !== undefined) {
    const at = headingAt(paragraphs, String(change.after_heading));
    for (let i = at + 1; i < paragraphs.length && !paragraphs[i].heading; i++) {
      if (isItem(paragraphs[i])) { start = i; break; }
    }
    if (start < 0) throw new Error('there is no list under the heading "' + change.after_heading + '".');
  } else {
    for (let i = paragraphs.length - 1; i >= 0; i--) {
      if (!isItem(paragraphs[i])) continue;
      start = i;
      while (start > 0 && isItem(paragraphs[start - 1]) && paragraphs[start - 1].numbering.numId === paragraphs[i].numbering.numId) start -= 1;
      break;
    }
    if (start < 0) throw new Error('the document has no list.');
  }
  // To the end of that list, its sub-items with it; the new items sit at the first item's level.
  const { numId, level } = paragraphs[start].numbering;
  let end = start;
  let like = paragraphs[start];
  while (end + 1 < paragraphs.length && isItem(paragraphs[end + 1]) && paragraphs[end + 1].numbering.numId === numId
    && paragraphs[end + 1].index === paragraphs[end].index + 1) {
    end += 1;
    if (paragraphs[end].numbering.level === level) like = paragraphs[end];
  }
  doc.insertParagraphsXml(paragraphs[end].index, newParagraphs(doc, texts, lookOf(like)));
  return { bytes: doc.save(), places: texts.length };
}

function addTableRows(bytes, change) {
  // A cell given as null is an empty cell.
  const rows = list(change.rows, '"rows"').map((row) => list(row, 'each row').map((v) => (v === null ? '' : words(v, 'each cell'))));
  const table = change.table === undefined ? 1 : Number(change.table);
  if (!Number.isInteger(table) || table < 1) throw new Error('"table" is a whole number from 1.');
  const doc = Document.open(bytes);
  if (recording(doc)) throw new Error('tracked changes are on, and adding table rows cannot be written as a tracked change.');
  const starts = [];
  for (const p of doc.editParagraphs()) {
    const m = /^t(\d+):/.exec(p.container ?? '');
    if (m && !starts.includes(Number(m[1]))) starts.push(Number(m[1]));
  }
  starts.sort((a, z) => a - z);
  if (change.table === undefined && starts.length > 1) throw new Error('the body of the document has ' + starts.length + ' tables: say which as "table".');
  if (table > starts.length) throw new Error('there is no table ' + table + ': the body of the document has ' + starts.length + '.');
  for (const texts of rows) doc.appendTableRow(starts[table - 1], { texts });
  return { bytes: doc.save(), places: rows.length };
}

const CHANGES = {
  replace_words: replaceWords,
  fill_field: fillField,
  add_paragraphs: addParagraphs,
  add_list_items: addListItems,
  add_table_rows: addTableRows,
};
export const WORD_CHANGES = Object.keys(CHANGES);

/** The changes made one after another. Returns { bytes, counts }; throws, naming the change, when one cannot be made. */
export function changeDocument(bytes, changes) {
  let out = bytes;
  const notes = [];
  const counts = changes.map((change, i) => {
    const run = Object.hasOwn(CHANGES, change?.do) ? CHANGES[change.do] : null;
    if (!run) throw new Error('Change ' + (i + 1) + ': "do" is one of ' + WORD_CHANGES.join(', ') + '.');
    try {
      const made = run(out, change);
      out = made.bytes;
      if (made.note) notes.push('Change ' + (i + 1) + ': ' + made.note);
      return { do: change.do, places: made.places };
    } catch (err) {
      throw new Error('Change ' + (i + 1) + ' (' + change.do + '): ' + err.message);
    }
  });
  return { bytes: out, counts, notes };
}
