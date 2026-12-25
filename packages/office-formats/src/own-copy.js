// A copy made in Documents, kept so that a paste in Documents has it whole:
// the formatting, the lists, the tables and the pictures.
//
// The clipboard's page is made for other programs and says only what the
// window drew. This is the document's own XML instead. `takeCopy` cuts the
// selection out of the paragraphs and tables it is in, with the styles, the
// lists, the links and the pictures it uses, and holds on to nothing of the
// document it came from: that may be edited, or closed, before the paste.
// `pasteCopy` puts it into a document, the same one or another: a style the
// document has by that name is used as it is there, one it has not got is
// brought in, and a list goes on being the same list in its own document and
// begins a new one in another.
//
// What stays behind: comments and notes, tracked changes (the copy is of the
// words as they read), bookmarks, embedded objects, charts and diagrams.

import { esc, unesc, attrs, parseRuns, renderRuns } from '@rutba/ooxml';
import { resolveTrackedXml } from '@rutba/ooxml/document';

const REL = /\/relationships\/(\w+)$/;
const PICTURES = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
  emf: 'image/x-emf', wmf: 'image/x-wmf', tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml',
};
/** What has a place in a paragraph and no letters: a drawing, or a break of the page or column. */
const PLACED = /<w:(?:drawing|pict)\b|<w:br\b[^>]*\bw:type="(?:page|column)"/;
const WEB = /^(?:https?:\/\/|mailto:)/i;

/* ── reading XML by its elements ──────────────────────────────────────────── */

const TAG = /<(\/?)([A-Za-z_][\w.-]*:[\w.-]+)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g;

/**
 * The outermost elements in `xml` from `from` on: all of them, or those named
 * in `names`. `open` is where the opening tag ends and `close` where the
 * closing one begins. `first` stops after one.
 */
function elements(xml, names = null, { from = 0, to = xml.length, first = false } = {}) {
  const out = [];
  const re = new RegExp(TAG.source, 'g');
  re.lastIndex = from;
  let at = null;
  let depth = 0;
  for (let m = re.exec(xml); m && m.index < to; m = re.exec(xml)) {
    const end = m.index + m[0].length;
    if (!at) {
      if (m[1] || (names && !names.includes(m[2]))) continue;
      at = { name: m[2], start: m.index, open: end, close: end, end };
      if (m[4]) { out.push(at); at = null; if (first) return out; continue; }
      depth = 1;
      continue;
    }
    if (m[4]) continue;
    depth += m[1] ? -1 : 1;
    if (depth === 0) {
      out.push({ ...at, close: m.index, end });
      at = null;
      if (first) return out;
    }
  }
  return out;
}

const inside = (xml) => { const [el] = elements(xml, null, { first: true }); return el ? xml.slice(el.open, el.close) : ''; };

/** `xml` with each outermost element of `names` put through `fn`, which is given its XML and where it opens and closes. */
function mapElements(xml, names, fn) {
  let out = '';
  let seen = 0;
  for (const el of elements(xml, names)) {
    out += xml.slice(seen, el.start) + fn(xml.slice(el.start, el.end), { open: el.open - el.start, close: el.close - el.start });
    seen = el.end;
  }
  return seen ? out + xml.slice(seen) : xml;
}

/** Every run that `drop` is true for taken out, a text box's own runs looked at one by one before the run that holds it. */
const dropRuns = (xml, drop) => mapElements(xml, ['w:r'], (run, { open, close }) => {
  const inner = run.slice(open, close);
  const kept = inner.includes('<w:r>') || inner.includes('<w:r ') ? run.slice(0, open) + dropRuns(inner, drop) + run.slice(close) : run;
  return drop(kept) ? '' : kept;
});

/** The elements of `name` that `gone` is true for taken off what they hold. */
const unwrap = (xml, name, gone) => mapElements(xml, [name], (el, { open, close }) => (gone(el.slice(0, open)) ? el.slice(open, close) : el));

const strip = (xml, name) => xml.replace(new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`, 'g'), '');
const idsIn = (xml, name) => [...xml.matchAll(new RegExp(`<w:${name}\\b[^>]*\\bw:val="([^"]*)"`, 'g'))].map((m) => unesc(m[1]));
const setVal = (tag, value) => tag.replace(/\bw:val="[^"]*"/, () => `w:val="${esc(value)}"`);
const relIds = (xml) => [...xml.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => unesc(m[1]));

/** Only what the word processing schema itself names: a program's own additions to a style or a list stay behind. */
function schemaOnly(xml) {
  const others = [...new Set([...xml.matchAll(/<([A-Za-z_][\w.-]*:[\w.-]+)/g)].map((m) => m[1]).filter((n) => !n.startsWith('w:')))];
  return mapElements(xml, others.length ? others : ['-'], () => '').replace(/\s(?!w:|xml:)[A-Za-z_][\w.-]*:[\w.-]+="[^"]*"/g, '');
}

/* ── taking the copy ──────────────────────────────────────────────────────── */

/** A container's cells from the outside in: [{ table, row, cell }]. */
const cellsOf = (container) => [...String(container ?? '').matchAll(/t(\d+):r(\d+):c(\d+)/g)].map((m) => ({ table: Number(m[1]), row: Number(m[2]), cell: Number(m[3]) }));
const lengthOf = (runs) => runs.reduce((n, r) => n + (r.text ?? '').length, 0);

/** A paragraph's own properties, or ''. */
function propsOf(xml) {
  const [p] = elements(xml, null, { first: true });
  if (!p || p.close === p.open) return '';
  const [first] = elements(xml, null, { from: p.open, to: p.close, first: true });
  return first?.name === 'w:pPr' ? xml.slice(first.start, first.end) : '';
}

/** Part of a paragraph, with what it holds that has no letters where that stands inside the part. */
function slicePlaced(xml, from, to, sliceRuns) {
  const [p] = elements(xml, null, { first: true });
  const inner = xml.slice(p.open, p.close);
  const kids = elements(inner).filter((k) => k.name !== 'w:pPr').map((k) => {
    const one = inner.slice(k.start, k.end);
    const runs = parseRuns(`<w:p>${one}</w:p>`);
    return { one, runs, length: lengthOf(runs) };
  });
  const length = lengthOf(parseRuns(xml));
  // Something that only reads whole, a field over several runs: the words alone, then.
  if (kids.reduce((n, k) => n + k.length, 0) !== length) return null;
  let seen = 0;
  let out = '';
  for (const k of kids) {
    const start = seen;
    seen += k.length;
    if (!k.length && from === to) {
      if (start === from && PLACED.test(k.one)) out += k.one;
    } else if (!k.length) {
      if ((start > from || start === 0) && (start < to || (start === length && to === length)) && start >= from && start <= to) out += k.one;
    } else if (start >= from && seen <= to) out += k.one;
    else if (seen > from && start < to) out += renderRuns(sliceRuns(k.runs, from - start, to - start));
  }
  return out;
}

const sliceOf = (xml, from, to, sliceRuns) => (PLACED.test(xml) ? slicePlaced(xml, from, to, sliceRuns) : null) ?? renderRuns(sliceRuns(parseRuns(xml), from, to));

/** The paragraphs and tables that hold `paras`, all of them in a cell `depth` deep, or in none. */
function piecesOf(ctx, paras, depth) {
  const out = [];
  let end = null;
  const between = (start) => {
    if (end == null || start <= end) return;
    // What the page draws and no caret goes into, a table in a content control, is copied whole.
    for (const el of elements(ctx.body.slice(end, start), ['w:tbl', 'w:p'])) out.push(ctx.body.slice(end + el.start, end + el.end));
  };
  for (let i = 0; i < paras.length;) {
    const p = paras[i];
    const cell = p.cells[depth];
    if (!cell) {
      between(p.start);
      out.push(ctx.cut(p));
      end = p.end;
      i += 1;
      continue;
    }
    let j = i;
    while (j < paras.length && paras[j].cells[depth]?.table === cell.table) j += 1;
    const [table] = elements(ctx.body, null, { from: cell.table, first: true });
    between(table.start);
    const xml = tableOf(ctx, table, paras.slice(i, j), depth);
    if (xml) out.push(xml);
    end = table.end;
    i = j;
  }
  return out;
}

/** The rows of a table the selection reaches, a cell of them it does not reach left empty. */
function tableOf(ctx, table, paras, depth) {
  const { body } = ctx;
  const kids = (el) => elements(body, null, { from: el.open, to: el.close });
  const full = (name) => (el) => el.name === name && el.close > el.open;
  const inTable = kids(table);
  const rows = inTable.filter(full('w:tr'));
  let out = '';
  for (const index of new Set(paras.map((p) => p.cells[depth].row))) {
    const row = rows[index];
    if (!row) return null;
    const parts = kids(row);
    const props = parts.filter((el) => el.name !== 'w:tc' && el.name !== 'w:sdt').map((el) => body.slice(el.start, el.end)).join('');
    if (/<w:trPr\b[\s\S]*?<w:del\b/.test(props)) continue;
    const top = !out;
    const cells = parts.filter(full('w:tc')).map((cell, c) => {
      const [first] = kids(cell);
      let look = first?.name === 'w:tcPr' ? body.slice(first.start, first.end) : '';
      // A cell that went on from one above the copy begins here now.
      if (top) look = look.replace(/<w:vMerge\b(?![^>]*w:val="restart")[^>]*\/>/, '<w:vMerge w:val="restart"/>');
      const held = piecesOf(ctx, paras.filter((p) => p.cells[depth].row === index && p.cells[depth].cell === c), depth + 1);
      const last = held[held.length - 1];
      return '<w:tc>' + look + held.join('') + (last?.startsWith('<w:p') ? '' : '<w:p/>') + '</w:tc>';
    });
    out += '<w:tr>' + props + cells.join('') + '</w:tr>';
  }
  if (!out) return null;
  const head = inTable.filter((el) => el.name === 'w:tblPr' || el.name === 'w:tblGrid').map((el) => body.slice(el.start, el.end)).join('');
  return '<w:tbl>' + head + out + '</w:tbl>';
}

/** Field marks whose field is not whole in the copy taken out, the words between them left. */
function wholeFields(pieces) {
  const MARK = /<w:fldChar\b[^>]*?(?:\/>|>[\s\S]*?<\/w:fldChar>)|<w:instrText\b[^>]*?(?:\/>|>[\s\S]*?<\/w:instrText>)/g;
  if (!pieces.some((xml) => /<w:(?:fldChar|instrText)\b/.test(xml))) return pieces;
  const whole = new Set();
  const open = [];
  let n = 0;
  for (const xml of pieces) {
    for (const [mark] of xml.matchAll(MARK)) {
      const type = /w:fldCharType="(\w+)"/.exec(mark)?.[1] ?? 'instr';
      if (type === 'begin') open.push([]);
      open[open.length - 1]?.push(n);
      if (type === 'end') for (const i of open.pop() ?? []) whole.add(i);
      n += 1;
    }
  }
  n = 0;
  return pieces.map((xml) => xml.replace(MARK, (mark) => (whole.has(n++) ? mark : '')));
}

const MARKS = /<w:(?:bookmark|commentRange|perm|customXml\w*Range)(?:Start|End)\b[^>]*?(?:\/>|><\/w:\w+>)|<w:(?:proofErr|lastRenderedPageBreak)\b[^>]*\/>/g;

/** What belongs to the document the copy came from, and not to the words, taken off. */
function clean(xml, known) {
  let out = resolveTrackedXml(xml, true).replace(MARKS, '');
  for (const name of ['w:sectPr', 'w:tblPrChange', 'w:tblPrExChange', 'w:tblGridChange', 'w:trPrChange', 'w:tcPrChange']) out = strip(out, name);
  out = out.replace(/\s(?:w:rsid\w*|[\w]+:(?:paraId|textId))="[^"]*"/g, '');
  return dropRuns(out, (run) => /<w:(?:footnoteReference|endnoteReference|commentReference|footnoteRef|endnoteRef|annotationRef|object|control)\b/.test(run)
    || relIds(run).some((id) => !known(id)));
}

const styleParts = (xml) => {
  const out = new Map();
  for (const [style] of String(xml ?? '').matchAll(/<w:style\b[^>]*?(?:\/>|>[\s\S]*?<\/w:style>)/g)) {
    const a = attrs(/^<w:style\b[^>]*>/.exec(style)[0]);
    out.set(a['w:type'] + ' ' + a['w:styleId'], {
      id: a['w:styleId'], type: a['w:type'], base: a['w:default'] === '1' || a['w:default'] === 'true',
      name: unesc(/<w:name\b[^>]*\bw:val="([^"]*)"/.exec(style)?.[1] ?? a['w:styleId']).toLowerCase(), xml: style,
    });
  }
  return out;
};
const textOfPart = (doc, part) => (doc.pkg.has(part) ? doc.pkg.text(part) : '');
const STYLED = { pStyle: 'paragraph', rStyle: 'character', tblStyle: 'table' };

/** A list and the definition it numbers by, or null: { num, abstract }. */
function listOf(numbering, id) {
  const pick = (name, attr, value) => [...numbering.matchAll(new RegExp(`<w:${name}\\b[^>]*>[\\s\\S]*?</w:${name}>`, 'g'))]
    .map((m) => m[0]).find((el) => attrs(/^<[^>]*>/.exec(el)[0])[attr] === value) ?? null;
  const num = pick('num', 'w:numId', id);
  const abstract = num && pick('abstractNum', 'w:abstractNumId', /<w:abstractNumId\b[^>]*\bw:val="([^"]*)"/.exec(num)?.[1]);
  if (!abstract) return null;
  // A list style is a definition that only points at the one that says how it looks.
  const link = /<w:numStyleLink\b[^>]*\bw:val="([^"]*)"/.exec(abstract)?.[1];
  const meant = link == null ? null : [...numbering.matchAll(/<w:abstractNum\b[^>]*>[\s\S]*?<\/w:abstractNum>/g)].map((m) => m[0])
    .find((el) => /<w:styleLink\b[^>]*\bw:val="([^"]*)"/.exec(el)?.[1] === link);
  return { num, abstract: meant ?? abstract };
}

const rootOf = (doc) => /<w:document\b[^>]*>/.exec(doc.xml)?.[0] ?? '';
const namespaces = (root) => new Map([...root.matchAll(/\sxmlns:([\w.-]+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
const ignorable = (root) => (/\smc:Ignorable="([^"]*)"/.exec(root)?.[1] ?? '').split(/\s+/).filter(Boolean);

/** The prefixes some XML needs its document to have declared. */
function prefixesIn(xml) {
  const used = new Set();
  for (const m of xml.matchAll(TAG)) {
    used.add(m[2].split(':')[0]);
    for (const a of m[3].matchAll(/\s([\w.-]+):[\w.-]+=/g)) used.add(a[1]);
    for (const a of m[3].matchAll(/\sRequires="([^"]*)"/g)) for (const one of a[1].split(/\s+/)) used.add(one);
  }
  for (const own of ['xml', 'xmlns', '']) used.delete(own);
  return used;
}

/**
 * The selection from `from` to `to`, two positions of `view` in either order,
 * as something `pasteCopy` can put anywhere. The same place twice is a picture
 * selected there by itself. Null when there is nothing in it,
 * or it is not one a paste could put back: from the page into a text box.
 */
export function takeCopy(view, { from, to }) {
  const doc = view?.doc?.doc;
  if (typeof doc?.editParagraphs !== 'function' || !from || !to) return null;
  const [a, b] = from.block < to.block || (from.block === to.block && from.offset <= to.offset) ? [from, to] : [to, from];
  const listed = doc.editParagraphs();
  if (!listed[a.block] || !listed[b.block]) return null;
  // A picture has no letters: one selected by itself begins and ends at one place.
  const alone = a.block === b.block && a.offset === b.offset;
  const bare = (p) => PLACED.test(p.xml) && lengthOf(parseRuns(p.xml)) === 0;
  if (alone && !(PLACED.test(listed[a.block].xml) && slicePlaced(listed[a.block].xml, a.offset, a.offset, view.doc.sliceRuns))) return null;
  // A selection that ends where a paragraph begins has the mark before it, and
  // nothing of that paragraph, unless a picture is all there is in it.
  const markOnly = b.offset === 0 && b.block > a.block && !bare(listed[b.block]);
  const lastBlock = markOnly ? b.block - 1 : b.block;
  const paras = listed.slice(a.block, lastBlock + 1).map((p, i) => ({ index: a.block + i, start: p.start, end: p.end, xml: p.xml, container: p.container ?? null, cells: cellsOf(p.container) }));
  const boxes = new Set(paras.map((p) => (/^x\d+/.exec(p.container ?? '')?.[0] ?? '')));
  if (boxes.size > 1) return null;
  const { body } = doc._body();

  let depth = Math.min(...paras.map((p) => p.cells.length));
  const same = (d) => paras.every((p) => ['table', 'row', 'cell'].every((k) => p.cells[d][k] === paras[0].cells[d][k]));
  for (let d = 0; d < depth; d += 1) if (!same(d)) depth = d;

  const single = paras.length === 1 && !markOnly;
  const cut = (p) => {
    const length = lengthOf(parseRuns(p.xml));
    const start = p.index === a.block ? a.offset : 0;
    const stop = p.index === b.block ? b.offset : length;
    // Only the end of a line, its mark: a new line, and not one more item of its list.
    if (!single && start >= length && length > 0) return '<w:p/>';
    if (start <= 0 && stop >= length && !(single && !PLACED.test(p.xml))) return p.xml;
    return '<w:p>' + (single && !PLACED.test(p.xml) ? '' : propsOf(p.xml)) + sliceOf(p.xml, start, stop, view.doc.sliceRuns) + '</w:p>';
  };

  const rels = new Map(doc.pkg.rels(doc.mainPart).map((r) => [r.Id, r]));
  const kindOf = (id) => {
    const rel = rels.get(id);
    const type = REL.exec(rel?.Type ?? '')?.[1];
    if (type === 'hyperlink') return 'link';
    return type === 'image' && rel.TargetMode !== 'External' && PICTURES[rel.Target.split('.').pop().toLowerCase()] ? 'picture' : null;
  };
  let pieces = piecesOf({ body, cut }, paras, depth).map((xml) => clean(xml, (id) => kindOf(id) !== null));
  pieces = wholeFields(pieces).map((xml) => unwrap(xml, 'w:hyperlink', (tag) => relIds(tag).some((id) => kindOf(id) !== 'link')));
  if (!pieces.length) return null;

  const all = pieces.join('');
  const pictures = {};
  const links = {};
  for (const id of new Set(relIds(all))) {
    const rel = rels.get(id);
    if (kindOf(id) === 'link') { links[id] = { url: unesc(rel.Target), target: rel.Target }; continue; }
    const part = rel.Target.startsWith('/') ? rel.Target.slice(1) : new URL(rel.Target, 'x://x/' + doc.mainPart).pathname.slice(1);
    const name = doc.pkg.has(part) ? part : decodeURIComponent(part);
    if (!doc.pkg.has(name)) continue;
    const ext = name.split('.').pop().toLowerCase();
    pictures[id] = { bytes: Buffer.from(doc.pkg.read(name)), type: PICTURES[ext], ext: ext === 'jpg' ? 'jpeg' : ext, target: rel.Target };
  }

  // The styles it uses, each with the ones it builds on.
  const catalogue = styleParts(textOfPart(doc, 'word/styles.xml'));
  const plainStyle = [...catalogue.values()].find((s) => s.type === 'paragraph' && s.base)?.id ?? 'Normal';
  const styles = {};
  const want = (type, id) => {
    const style = catalogue.get(type + ' ' + id);
    if (!style || styles[type + ' ' + id]) return;
    styles[type + ' ' + id] = { ...style, xml: schemaOnly(style.xml) };
    for (const under of idsIn(style.xml, 'basedOn')) want(type, under);
  };
  const isPlain = new RegExp(`<w:pStyle\\b[^>]*\\bw:val="${esc(plainStyle).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`, 'g');
  pieces = pieces.map((xml) => xml.replace(isPlain, '').replace(/<w:pPr>\s*<\/w:pPr>/g, ''));
  for (const [tag, type] of Object.entries(STYLED)) for (const id of idsIn(pieces.join(''), tag)) want(type, id);

  const numbering = textOfPart(doc, 'word/numbering.xml');
  const lists = {};
  for (const id of new Set([all, ...Object.values(styles).map((s) => s.xml)].flatMap((xml) => idsIn(xml, 'numId')))) {
    const list = id === '0' ? null : listOf(numbering, id);
    if (list) lists[id] = list;
  }

  const blocks = pieces.map((xml) => {
    if (xml.startsWith('<w:tbl')) return { xml, plain: false, bare: false };
    if (single && !PLACED.test(xml)) return { xml, plain: true, bare: true };
    const props = inside(propsOf(xml) || '<w:pPr/>');
    const plain = !PLACED.test(xml) && !/<w:(?:pStyle|framePr)\b/.test(props) && !idsIn(props, 'numId').some((id) => id !== '0');
    return { xml, plain, bare: plain && !strip(props, 'w:rPr').trim() };
  });
  if (markOnly && blocks[blocks.length - 1].plain) blocks.push({ xml: '<w:p/>', plain: true, bare: true });

  const root = rootOf(doc);
  const declared = namespaces(root);
  const used = [...prefixesIn(pieces.join(''))].filter((p) => declared.has(p));
  return {
    blocks, pictures, links, styles, lists,
    namespaces: Object.fromEntries(used.map((p) => [p, declared.get(p)])),
    ignorable: ignorable(root).filter((p) => used.includes(p)),
    from: new WeakRef(doc),
  };
}

/* ── putting it in ────────────────────────────────────────────────────────── */

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** The prefixes the copy is written with declared on the document, where they are not already. */
function declare(doc, copy) {
  const open = /<w:document\b[^>]*>/.exec(doc.xml);
  const have = namespaces(open[0]);
  const wanted = { ...copy.namespaces, ...(copy.ignorable.length ? { mc: MC } : {}) };
  const missing = Object.entries(wanted).filter(([p]) => !have.has(p));
  const skip = ignorable(open[0]);
  const more = copy.ignorable.filter((p) => !skip.includes(p));
  if (!missing.length && !more.length) return;
  let tag = open[0].replace(/^<w:document\b/, () => '<w:document' + missing.map(([p, uri]) => ` xmlns:${p}="${uri}"`).join(''));
  if (more.length) {
    const value = ` mc:Ignorable="${[...skip, ...more].join(' ')}"`;
    tag = / mc:Ignorable="/.test(tag) ? tag.replace(/ mc:Ignorable="[^"]*"/, () => value) : tag.replace(/\/?>$/, (end) => value + end);
  }
  doc.xml = doc.xml.slice(0, open.index) + tag + doc.xml.slice(open.index + open[0].length);
  doc.dirty = true;
}

/** The copy's list numbers as this document's: the same list in its own document, a new one like it in another. */
function putLists(target, doc, copy, same) {
  const out = new Map();
  const fresh = [];
  const numbering = same ? textOfPart(doc, 'word/numbering.xml') : '';
  for (const [id, list] of Object.entries(copy.lists)) {
    const here = same ? listOf(numbering, id) : null;
    if (here && here.num === list.num && here.abstract === list.abstract) out.set(id, id);
    else fresh.push([id, list]);
  }
  if (!fresh.length) return out;
  target.addNumbering(({ abstract, num }) => {
    const abstracts = [];
    const nums = [];
    const made = new Map();
    const own = (xml) => ['w:nsid', 'w:tmpl', 'w:name', 'w:styleLink', 'w:numStyleLink', 'w:lvlPicBulletId', 'w:pStyle'].reduce(strip, schemaOnly(xml));
    for (const [id, list] of fresh) {
      if (!made.has(list.abstract)) {
        made.set(list.abstract, abstract + made.size);
        abstracts.push(own(list.abstract).replace(/\bw:abstractNumId="[^"]*"/, () => `w:abstractNumId="${made.get(list.abstract)}"`));
      }
      out.set(id, String(num + nums.length));
      nums.push(own(list.num).replace(/\bw:numId="[^"]*"/, () => `w:numId="${out.get(id)}"`)
        .replace(/(<w:abstractNumId\b[^>]*\bw:val=")[^"]*"/, (whole, head) => `${head}${made.get(list.abstract)}"`));
    }
    return { abstracts: abstracts.join(''), nums: nums.join('') };
  });
  return out;
}

/** What each of the copy's styles is called here, and those there is none of. */
function matchStyles(doc, copy) {
  const here = styleParts(textOfPart(doc, 'word/styles.xml'));
  const names = new Map([...here.values()].map((s) => [s.type + ' ' + s.name, s.id]));
  const ids = new Set([...here.values()].map((s) => s.id));
  const to = new Map();
  const missing = [];
  for (const [key, style] of Object.entries(copy.styles)) {
    let id = names.get(style.type + ' ' + style.name);
    if (id === undefined) {
      id = style.id;
      for (let n = 1; ids.has(id); n += 1) id = style.id + n;
      ids.add(id);
      missing.push([key, style]);
    }
    to.set(key, id);
  }
  return { to, missing };
}

const relist = (xml, lists) => xml.replace(/<w:numId\b[^>]*\/>/g, (tag) => {
  const id = attrs(tag)['w:val'];
  return id === '0' ? tag : lists.has(id) ? setVal(tag, lists.get(id)) : '';
});

function putStyles(doc, { to, missing }, lists) {
  if (!missing.length) return;
  const xml = missing.map(([key, style]) => {
    let one = ['w:link', 'w:next', 'w:autoRedefine'].reduce(strip, style.xml)
      .replace(/^<w:style\b[^>]*>/, (tag) => tag.replace(/\sw:default="[^"]*"/, '').replace(/\bw:styleId="[^"]*"/, () => `w:styleId="${esc(to.get(key))}"`));
    one = one.replace(/<w:basedOn\b[^>]*\/>/g, (tag) => {
      const under = to.get(style.type + ' ' + unesc(attrs(tag)['w:val'] ?? ''));
      return under === undefined ? '' : setVal(tag, under);
    });
    return relist(one, lists);
  }).join('');
  doc.pkg.write_('word/styles.xml', doc.pkg.text('word/styles.xml').replace('</w:styles>', () => xml + '</w:styles>'));
}

/** The copy's pictures and links as relationships of this document: the old id to the new, one that cannot be here left out. */
function putParts(target, doc, copy, same) {
  const rels = same ? new Map(doc.pkg.rels(doc.mainPart).map((r) => [r.Id, r.Target])) : new Map();
  const out = new Map();
  const urls = new Map();
  for (const [id, { bytes, type, ext, target: was }] of Object.entries(copy.pictures)) {
    out.set(id, rels.get(id) === was ? id : target.addPicture(bytes, type, ext));
  }
  for (const [id, { url, target: was }] of Object.entries(copy.links)) {
    if (rels.get(id) === was) out.set(id, id);
    else if (WEB.test(url)) urls.set(id, url);
  }
  if (urls.size) {
    const made = target.addLinks(urls.values());
    for (const [id, url] of urls) out.set(id, /r:id="([^"]+)"/.exec(made.get(url))[1]);
  }
  return out;
}

/** A table as lines of words, a row a line with a tab between its cells. */
function rowsAsLines(target, xml) {
  const TAB = '<w:r><w:tab/></w:r>';
  const SPACE = '<w:r><w:t xml:space="preserve"> </w:t></w:r>';
  const wordsOf = (cell) => elements(cell, ['w:p']).map((p) => renderRuns(target.runsOfXml(cell.slice(p.start, p.end)))).filter(Boolean).join(SPACE);
  return elements(xml, ['w:tr']).map((row) => {
    const inner = xml.slice(row.open, row.close);
    return '<w:p>' + elements(inner, ['w:tc']).map((c) => wordsOf(inner.slice(c.start, c.end))).join(TAB) + '</w:p>';
  }).filter((line) => line.includes('<w:t')).map((line) => ({ xml: line, plain: true, bare: true }));
}

/** A block recorded as put in: its words, its paragraph marks and its rows. */
function tracked(xml, meta) {
  const by = `w:id="${esc(meta.id)}" w:author="${esc(meta.author)}" w:date="${esc(meta.date)}"`;
  const words = (inner) => mapElements(inner, ['w:r', 'm:oMath', 'm:oMathPara'], (run) => `<w:ins ${by}>${run}</w:ins>`);
  const paragraph = (p, { open, close }) => {
    if (open === p.length) return p.replace(/\s*\/>$/, () => `><w:pPr><w:rPr><w:ins ${by}/></w:rPr></w:pPr></w:p>`);
    const props = propsOf(p);
    const rest = p.slice(open, close).replace(props, () => '');
    const mark = `<w:ins ${by}/>`;
    const inner = props ? inside(props) : '';
    const own = elements(inner).find((el) => el.name === 'w:rPr');
    const with_ = own
      ? inner.slice(0, own.start) + '<w:rPr>' + mark + inner.slice(own.open, own.close) + '</w:rPr>' + inner.slice(own.end)
      : inner + `<w:rPr>${mark}</w:rPr>`;
    return p.slice(0, open) + `<w:pPr>${with_}</w:pPr>` + words(rest) + p.slice(close);
  };
  const table = (t) => t.slice(0, t.indexOf('>') + 1) + mapElements(t.slice(t.indexOf('>') + 1, t.lastIndexOf('</')), ['w:tr'], (row, { open, close }) => {
    const inner = row.slice(open, close);
    const props = elements(inner).find((el) => el.name === 'w:trPr');
    const before = elements(inner).find((el) => el.name === 'w:tblPrEx');
    const at = props ? props.start : before ? before.end : 0;
    const marked = `<w:trPr>${props ? inner.slice(props.open, props.close) : ''}<w:ins ${by}/></w:trPr>`;
    return row.slice(0, open) + inner.slice(0, at) + marked + mapElements(inner.slice(props ? props.end : at), ['w:tbl', 'w:p'], one) + row.slice(close);
  }) + t.slice(t.lastIndexOf('</'));
  const one = (el, at) => (el.startsWith('<w:tbl') ? table(el) : paragraph(el, at));
  return mapElements(xml, ['w:tbl', 'w:p'], one);
}

/** Whether the document gives a prefix of the copy's another meaning, so that the copy's XML would say something else there. */
const atOdds = (doc, copy) => {
  const have = namespaces(rootOf(doc));
  return !have.size || Object.entries(copy.namespaces).some(([p, uri]) => have.has(p) && have.get(p) !== uri);
};

/**
 * Put a copy `takeCopy` made in at the caret, one undo step. `text` is what
 * goes in instead where the copy cannot: in a body that takes only words, or
 * with no copy. Returns 'copy' or 'words'.
 */
export function pasteCopy(view, { copy, text = '', instead = () => view.pasteText(text) }) {
  const doc = view.doc?.doc;
  if (!copy || !view.takesBlocks || typeof doc?.editParagraphs !== 'function' || atOdds(doc, copy)) {
    instead();
    return 'words';
  }
  const same = copy.from.deref() === doc;
  const found = matchStyles(doc, copy);
  view.pasteBlocks(({ doc: target, inCell, meta }) => {
    const inBox = inCell && /^x\d/.test(String(view._containerOf(view.focus.block) ?? ''));
    declare(doc, copy);
    const styles = matchStyles(doc, copy);
    const lists = putLists(target, doc, copy, same);
    putStyles(doc, styles, lists);
    const parts = putParts(target, doc, copy, same);
    let drawing = target.nextDrawingId();
    const fit = (xml) => {
      let out = xml.replace(/<w:(pStyle|rStyle|tblStyle)\b[^>]*\/>/g, (tag, name) => {
        const id = styles.to.get(STYLED[name] + ' ' + unesc(attrs(tag)['w:val'] ?? ''));
        return id === undefined ? '' : setVal(tag, id);
      });
      out = relist(out, lists).replace(/<w:numPr>(?:\s*<w:ilvl\b[^>]*\/>)?\s*<\/w:numPr>/g, '');
      // A link to an address that cannot be here, or to a place in the document it came from, leaves its words.
      out = unwrap(out, 'w:hyperlink', (tag) => (relIds(tag).length ? !relIds(tag).every((id) => parts.has(unesc(id))) : !same));
      out = out.replace(/<a:hlink(?:Click|Hover)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:hlink(?:Click|Hover)>)/g, (el) => (relIds(el).every((id) => parts.has(id)) ? el : ''));
      out = dropRuns(out, (run) => relIds(run).some((id) => !parts.has(id)) || (inBox && /<wp:anchor\b|<w:txbxContent\b/.test(run)));
      out = out.replace(/(\sr:\w+=")([^"]+)"/g, (whole, head, id) => `${head}${esc(parts.get(unesc(id)) ?? unesc(id))}"`);
      // A content control's number is its own, and so is a drawing's.
      out = out.replace(/<w:sdtPr\b[^>]*>[\s\S]*?<\/w:sdtPr>/g, (props) => (same ? props : strip(props, 'w:dataBinding')).replace(/<w:id\b[^>]*\/>/, ''));
      return out.replace(/(<wp:docPr\b[^>]*?\sid=")\d+"/g, (whole, head) => `${head}${drawing++}"`);
    };
    return copy.blocks.flatMap((block) => {
      const one = { ...block, xml: fit(block.xml) };
      if (inCell && one.xml.startsWith('<w:tbl')) return rowsAsLines(target, one.xml);
      return [one];
    }).map((one) => (meta ? { ...one, xml: tracked(one.xml, meta) } : one));
  }, { styles: found.missing.length > 0 });
  return 'copy';
}
