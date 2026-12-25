// A copy made in Documents and pasted in Documents: the formatting, the lists,
// the tables and the pictures come with the words (office-formats/own-copy.js),
// within one document and from one to another. No test here touches the
// computer's clipboard.
import test from 'node:test';
import assert from 'node:assert/strict';
import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { openHtml } from '@rutba/doc-view/backends/html';
import { buildDocx, OoxmlPackage } from '@rutba/ooxml';
import { pasteHtml } from '@rutba/office-formats/html-paste';
import { takeCopy, pasteCopy } from '@rutba/office-formats/own-copy';
import { SAMPLES, WORDS, PICTURE } from './paste-samples.js';

const open = (paragraphs = ['Before', 'After']) => openDocx(buildDocx({ styles: true, paragraphs }));
const caret = (view, block, offset) => view.setSelection({ block, offset }, { block, offset });
const words = (view) => view.blocks.map((b) => b.text);
const packed = (view) => OoxmlPackage.read(view.save());
const main = (view) => packed(view).text('word/document.xml');
const at = (view, text) => {
  const i = view.blocks.findIndex((b) => b.text === text);
  assert.notEqual(i, -1, `there is a line "${text}" in ${JSON.stringify(words(view))}`);
  return i;
};
const find = (view, text) => view.blocks[at(view, text)];
const end = (view, block) => ({ block, offset: view.blocks[block].text.length });

/** Every element closed in order, and no attribute named twice. */
const wellFormed = (xml) => {
  const stack = [];
  for (const m of xml.matchAll(/<(\/?)([\w:]+)((?:\s+[\w:]+="[^"<]*")*)\s*(\/?)>|<\?[^>]*\?>|<|&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[\da-f]+);)/gi)) {
    if (m[0].startsWith('<?')) continue;
    if (!m[2]) return `at ${xml.slice(m.index, m.index + 60)}`;
    const names = [...m[3].matchAll(/([\w:]+)=/g)].map((a) => a[1]);
    if (new Set(names).size !== names.length) return `twice in ${m[0]}`;
    if (m[4]) continue;
    if (m[1]) { if (stack.pop() !== m[2]) return `closing ${m[2]}`; } else stack.push(m[2]);
  }
  return stack.length ? `open ${stack.at(-1)}` : 'yes';
};
/** The file is whole: its XML, and everything the page names in it. */
const sound = (view) => {
  const pkg = packed(view);
  const has = (p) => (pkg.has(p) ? pkg.text(p) : '');
  const [page, styles, numbering, rels] = ['word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/_rels/document.xml.rels'].map(has);
  for (const xml of [page, styles, numbering, rels]) if (xml) assert.equal(wellFormed(xml), 'yes');
  const held = new Set([...rels.matchAll(/\bId="([^"]*)"/g)].map((m) => m[1]));
  for (const m of page.matchAll(/\sr:\w+="([^"]*)"/g)) assert.ok(held.has(m[1]), `${m[1]} is in the relationships`);
  for (const m of rels.matchAll(/Target="(media\/[^"]*)"/g)) assert.ok(pkg.has(`word/${m[1]}`), m[1]);
  for (const m of page.matchAll(/<w:numId w:val="(\d+)"/g)) assert.ok(m[1] === '0' || numbering.includes(`<w:num w:numId="${m[1]}"`), `list ${m[1]} is defined`);
  for (const m of page.matchAll(/<w:(?:pStyle|rStyle|tblStyle) w:val="([^"]*)"/g)) assert.ok(styles.includes(`w:styleId="${m[1]}"`), `style ${m[1]} is defined`);
  const root = /<w:document\b[^>]*>/.exec(page)[0];
  for (const p of new Set([...page.matchAll(/<\/?(\w+):/g)].map((m) => m[1]))) assert.ok(page.includes(`xmlns:${p}=`), `${p} is declared: ${root}`);
  const drawn = [...page.matchAll(/<wp:docPr\b[^>]*\sid="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(drawn).size, drawn.length, 'each drawing has a number of its own');
};
const listOf = (view, block) => {
  if (!block.numbering) return null;
  const xml = packed(view).text('word/numbering.xml');
  const num = new RegExp(`<w:num w:numId="${block.numbering.numId}"[^>]*>[\\s\\S]*?</w:num>`).exec(xml)[0];
  const abstract = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${/w:abstractNumId w:val="(\d+)"/.exec(num)[1]}"[\\s\\S]*?</w:abstractNum>`).exec(xml)[0];
  const level = new RegExp(`<w:lvl w:ilvl="${block.numbering.level}"[\\s\\S]*?</w:lvl>`).exec(abstract)[0];
  return `${block.numbering.level} ${/w:numFmt w:val="(\w+)"/.exec(level)[1]}`;
};

const LINE = 'Water the beans in the morning, not at noon, says the red label on the packet.';
/** A document with a heading, words of every look, a link, two lists, a table and a picture. */
const garden = () => {
  const view = open(['Before']);
  caret(view, 0, 6);
  pasteHtml(view, { html: Object.values(SAMPLES)[0], text: WORDS });
  return view;
};
const copyAll = (view) => takeCopy(view, { from: { block: 0, offset: 0 }, to: end(view, view.blocks.length - 1) });
const copyOf = (view, text, from = 0, to = undefined) => {
  const block = at(view, text);
  return takeCopy(view, { from: { block, offset: from }, to: { block, offset: to ?? text.length } });
};
const pasted = (view, copy, text = 'the words') => { assert.equal(pasteCopy(view, { copy, text }), 'copy'); sound(view); return view; };
const looks = (block) => block.runs.filter((r) => r.text).map((r) => [r.text, Boolean(r.bold), Boolean(r.italic), Boolean(r.link)]);

for (const [where, target] of [['the same document', (v) => v], ['another document', () => open(['Here', 'There'])]]) {
  test(`${where}: words pasted into a line keep their look`, () => {
    const source = garden();
    const from = LINE.indexOf('beans');
    const copy = copyOf(source, LINE, from, LINE.indexOf(',', from) + 5);
    const view = target(source);
    caret(view, 0, 3);
    const lines = view.blocks.length;
    pasted(view, copy);
    assert.equal(view.blocks.length, lines, 'no new paragraph');
    const mid = view.blocks[0].runs.filter((r) => r.text);
    assert.equal(mid.filter((r) => r.bold).map((r) => r.text).join(''), 'beans');
    assert.equal(mid.filter((r) => r.italic).map((r) => r.text).join(''), 'morning');
    assert.equal(mid.map((r) => r.text).join('').slice(3, 3 + 25), 'beans in the morning, not');
  });

  test(`${where}: the whole of it, heading, lists, link, table and picture`, () => {
    const source = garden();
    const copy = copyAll(source);
    const view = target(source);
    const last = view.blocks.length - 1;
    const lines = view.blocks.length;
    const bodyEnd = view.blocks.findLastIndex((b) => !b.container);
    caret(view, bodyEnd, view.blocks[bodyEnd].text.length);
    assert.ok(bodyEnd === last);
    pasted(view, copy);
    const now = view.blocks.slice(lines - 1);
    const get = (text) => now.find((b) => b.text === text);
    assert.equal(get('Garden notes').style, 'Heading2');
    assert.deepEqual(looks(get(LINE)), looks(find(garden(), LINE)));
    assert.deepEqual(['Seeds', 'Round ones', 'Pots', 'Dig', 'Sow', 'Two to a hole', 'Wait'].map((t) => listOf(view, get(t))),
      ['0 bullet', '1 bullet', '0 bullet', '0 decimal', '0 decimal', '1 lowerLetter', '0 decimal']);
    assert.deepEqual(now.filter((b) => b.container).map((b) => b.text), ['Plant', 'Weeks', 'Bean', 'Nine']);
    assert.equal((main(view).match(/w:fill="FFF2CC"/g) || []).length, where === 'the same document' ? 2 : 1);
    const picture = view.blocks.flatMap((b) => b.images || []);
    assert.deepEqual(picture.map((i) => [i.widthPx, i.heightPx, i.descr]), Array(where === 'the same document' ? 2 : 1).fill([40, 30, 'A red square']));
    assert.ok(Buffer.from(packed(view).read(picture[0].part)).equals(Buffer.from(PICTURE, 'base64')));
    assert.match(packed(view).text('word/_rels/document.xml.rels'), /Target="https:\/\/example\.test\/beans\?a=1&amp;b=2"/);
  });

  test(`${where}: one Undo takes the paste away, and one Redo brings it back`, () => {
    const source = garden();
    const copy = copyAll(source);
    const view = target(source);
    caret(view, 0, 2);
    const [was, had] = [main(view), words(view)];
    pasteCopy(view, { copy, text: '' });
    const now = main(view);
    assert.notEqual(now, was);
    view.undo();
    assert.deepEqual(words(view), had);
    assert.equal(main(view), was);
    view.redo();
    assert.equal(main(view), now);
    sound(view);
  });
}

test('a list pasted in its own document goes on being that list, and in another begins one', () => {
  const source = garden();
  const copy = takeCopy(source, { from: { block: at(source, 'Dig'), offset: 0 }, to: end(source, at(source, 'Sow')) });
  const id = find(source, 'Dig').numbering.numId;
  const other = garden();
  caret(source, 0, 6);
  pasted(source, copy);
  assert.equal(source.blocks.filter((b) => b.text === 'Dig').length, 2);
  assert.ok(source.blocks.filter((b) => b.text === 'Dig').every((b) => b.numbering.numId === id));
  caret(other, 0, 6);
  const had = find(other, 'Dig').numbering.numId;
  pasted(other, copy);
  const ids = other.blocks.filter((b) => b.text === 'Dig').map((b) => b.numbering.numId);
  assert.equal(ids.length, 2);
  assert.ok(ids.includes(had) && new Set(ids).size === 2);
});

test('the copy is whole after the words it came from are deleted, and after the document is changed', () => {
  const source = garden();
  const copy = copyAll(source);
  source.setSelection({ block: 0, offset: 0 }, end(source, at(source, 'Wait')));
  source.deleteSelection();
  source.setSelection({ block: at(source, 'Plant'), offset: 0 }, end(source, at(source, 'Plant')));
  source.deleteSelection();
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, copy);
  assert.deepEqual(words(view).filter(Boolean).slice(0, 3), ['HereBefore', 'Garden notes', LINE]);
  assert.equal(view.blocks.flatMap((b) => b.images || []).length, 1);
  caret(source, 0, 0);
  pasted(source, copy);
  assert.equal(source.blocks.flatMap((b) => b.images || []).length, 2);
  assert.equal(source.blocks.filter((b) => b.text === 'Plant').length, 1);
});

test('part of a table is copied as a table of the rows it reaches', () => {
  const source = garden();
  const copy = takeCopy(source, { from: { block: at(source, 'Weeks'), offset: 0 }, to: { block: at(source, 'Bean'), offset: 4 } });
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, copy);
  assert.deepEqual(view.blocks.filter((b) => b.container).map((b) => `${b.container.split(':').slice(1).join(' ')} ${b.text}`), ['r0 c0 ', 'r0 c1 Weeks', 'r1 c0 Bean', 'r1 c1 ']);
});

test('words inside one cell are copied as words, and a table goes into a cell as lines of words', () => {
  const source = garden();
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, copyOf(source, 'Plant'));
  assert.deepEqual(words(view), ['HerePlant']);
  assert.ok(view.blocks[0].runs.at(-1).bold);
  const table = takeCopy(source, { from: { block: at(source, 'Plant'), offset: 0 }, to: end(source, at(source, 'Nine')) });
  caret(source, at(source, 'Nine'), 4);
  pasted(source, table);
  assert.equal((main(source).match(/<w:tbl>/g) || []).length, 1, 'no table in the cell');
  assert.ok(words(source).some((t) => /^(Nine)?Plant\tWeeks$/.test(t)), JSON.stringify(words(source)));
});

test('a line copied with its end brings the new line, and a heading copied so is a heading', () => {
  const source = garden();
  const plain = takeCopy(source, { from: { block: 0, offset: 0 }, to: { block: 1, offset: 0 } });
  const view = open(['Here', 'There']);
  caret(view, 1, 0);
  pasted(view, plain);
  assert.deepEqual(words(view), ['Here', 'Before', 'There']);
  const heading = at(source, 'Garden notes');
  const copy = takeCopy(source, { from: { block: heading, offset: 0 }, to: { block: heading + 1, offset: 0 } });
  caret(view, 1, 0);
  pasted(view, copy);
  assert.deepEqual(words(view), ['Here', 'Garden notes', 'Before', 'There']);
  assert.deepEqual(view.blocks.map((b) => b.style === 'Heading2'), [false, true, false, false]);
});

/** A document with a style, a list by a style and marks no copy should carry. */
const styled = (extra = '') => {
  const pkg = OoxmlPackage.read(buildDocx({ styles: true, paragraphs: ['Loud words', 'Quiet words', 'End'] }));
  pkg.write_('word/styles.xml', pkg.text('word/styles.xml').replace('</w:styles>',
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Base1"><w:name w:val="Base one"/><w:rPr><w:i/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Loud"><w:name w:val="Loud"/><w:basedOn w:val="Base1"/><w:next w:val="Normal"/><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style>'
    + '<w:style w:type="character" w:customStyle="1" w:styleId="Shout"><w:name w:val="Shout"/><w:rPr><w:caps/></w:rPr></w:style></w:styles>'));
  pkg.write_('word/document.xml', pkg.text('word/document.xml')
    .replace(/<w:p>(?:(?!<\/w:p>)[\s\S])*Loud words[\s\S]*?<\/w:p>/, '<w:p w:rsidR="00AA00AA"><w:pPr><w:pStyle w:val="Loud"/></w:pPr><w:bookmarkStart w:id="7" w:name="here"/><w:r><w:t>Loud words</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>')
    .replace(/<w:p>(?:(?!<\/w:p>)[\s\S])*Quiet words[\s\S]*?<\/w:p>/, '<w:p><w:ins w:id="3" w:author="Ann" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:rStyle w:val="Shout"/></w:rPr><w:t xml:space="preserve">Quiet </w:t></w:r></w:ins><w:del w:id="4" w:author="Ann" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del><w:r><w:t>words</w:t></w:r></w:p>' + extra));
  return openDocx(pkg.write());
};

test('a style the other document has not got comes with the copy, with the one it builds on', () => {
  const view = open(['Here', 'There']);
  caret(view, 0, 4);
  pasted(view, copyAll(styled()));
  const loud = find(view, 'Loud words');
  const styles = packed(view).text('word/styles.xml');
  assert.equal(loud.style, 'Loud');
  assert.match(styles, /w:styleId="Loud"[^>]*><w:name w:val="Loud"\/><w:basedOn w:val="Base1"\/><w:rPr>/);
  assert.match(styles, /w:styleId="Base1"/);
  assert.match(styles, /w:styleId="Shout"/);
  const again = packed(view).text('word/styles.xml').match(/w:styleId="Loud/g).length;
  pasted(view, copyAll(styled()));
  assert.equal(packed(view).text('word/styles.xml').match(/w:styleId="Loud/g).length, again, 'brought in once');
});

test('tracked changes, bookmarks and the ids of paragraphs stay in the document they are in', () => {
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, copyAll(styled()));
  const xml = main(view);
  assert.ok(words(view).includes('Quiet words'));
  assert.doesNotMatch(xml, /<w:(?:ins|del|bookmarkStart|bookmarkEnd)\b|gone|w:rsid/);
});

test('half a field brings its words and no loose field marks; a whole one stays a field', () => {
  const field = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const doc = () => styled(`<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o </w:instrText></w:r>${field('separate')}<w:r><w:t>First entry</w:t></w:r></w:p><w:p><w:r><w:t>Second entry</w:t></w:r>${field('end')}</w:p>`);
  const half = doc();
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, takeCopy(half, { from: { block: 0, offset: 0 }, to: end(half, at(half, 'First entry')) }));
  assert.ok(words(view).includes('First entry'));
  assert.doesNotMatch(main(view), /fldChar|instrText/);
  const whole = open(['Here']);
  caret(whole, 0, 4);
  pasted(whole, copyAll(doc()));
  assert.equal((main(whole).match(/<w:fldChar\b/g) || []).length, 3);
});

test('with Track Changes on, a paste is recorded: accepted it stays, rejected it goes', () => {
  const copy = copyAll(garden());
  for (const keep of [true, false]) {
    const view = open(['Here', 'There']);
    view.setTrackChanges(true, 'Ann');
    caret(view, 0, 4);
    pasted(view, copy);
    assert.match(main(view), /<w:trPr><w:ins /);
    if (keep) view.acceptChanges({ all: true }); else view.rejectChanges({ all: true });
    sound(view);
    assert.doesNotMatch(main(view), /<w:ins\b/);
    if (keep) assert.ok(words(view).includes('Garden notes'));
    else assert.deepEqual(words(view).join(' ').trim(), 'Here There');
  }
});

test('a picture inside the words comes with them, and the words on either side do not', () => {
  const source = open(['one two']);
  caret(source, 0, 3);
  source.insertImage({ name: 'p.png', data: PICTURE, contentType: 'image/png', widthPx: 40, heightPx: 30 });
  const block = source.blocks.findIndex((b) => b.images?.length);
  const all = takeCopy(source, { from: { block: 0, offset: 1 }, to: end(source, source.blocks.length - 1) });
  assert.notEqual(block, -1);
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, all);
  assert.equal(view.blocks.flatMap((b) => b.images || []).length, 1);
  assert.ok(words(view).join('').startsWith('Here' + 'ne'));
});

test('a picture selected by itself is copied, and the paragraph it has to itself', () => {
  const source = garden();
  const block = source.blocks.findIndex((b) => b.images?.length);
  const view = open(['Here']);
  caret(view, 0, 4);
  pasted(view, takeCopy(source, { from: { block, offset: 0 }, to: { block, offset: 0 } }));
  assert.equal(view.blocks.flatMap((b) => b.images || []).length, 1);
  assert.deepEqual(words(view).filter(Boolean), ['Here']);
});

test('a copy to a prefix with another meaning, no copy, and a mail body: the words alone', () => {
  const copy = copyAll(garden());
  const odd = open(['Here']);
  odd.doc.doc.xml = odd.doc.doc.xml.replace(/<w:document\b/, '<w:document xmlns:w9="urn:x"');
  caret(odd, 0, 4);
  assert.equal(pasteCopy(odd, { copy: { ...copy, namespaces: { ...copy.namespaces, w9: 'urn:other' } }, text: ' and on' }), 'words');
  assert.deepEqual(words(odd), ['Here and on']);
  assert.equal(pasteCopy(odd, { copy: null, text: '!' }), 'words');
  assert.deepEqual(words(odd), ['Here and on!']);
  const mail = openHtml('<p>Hi</p>');
  mail.setSelection({ block: 0, offset: 2 }, { block: 0, offset: 2 });
  assert.equal(pasteCopy(mail, { copy, text: ' there' }), 'words');
  assert.equal(mail.blocks[0].text, 'Hi there');
  assert.equal(takeCopy(mail, { from: { block: 0, offset: 0 }, to: { block: 0, offset: 2 } }), null);
  const view = open();
  assert.equal(takeCopy(view, { from: { block: 0, offset: 2 }, to: { block: 0, offset: 2 } }), null, 'nothing selected');
});
