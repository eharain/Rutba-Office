// Pasting into Documents with its formatting: what a browser, Word, Google
// Docs and a mail program put on the clipboard (paste-samples.js, written by
// hand), handed straight to the paste. No test here touches the computer's
// clipboard.
import test from 'node:test';
import assert from 'node:assert/strict';
import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { openHtml } from '@rutba/doc-view/backends/html';
import { buildDocx, OoxmlPackage } from '@rutba/ooxml';
import { pasteHtml } from '@rutba/office-formats/html-paste';
import { SAMPLES, WORDS, PICTURE, onWindows } from './paste-samples.js';

const open = (paragraphs = ['Before', 'After']) => openDocx(buildDocx({ styles: true, paragraphs }));
const caret = (view, block, offset) => view.setSelection({ block, offset }, { block, offset });
const words = (view) => view.blocks.map((b) => b.text);
const packed = (view) => OoxmlPackage.read(view.save());
const main = (view) => packed(view).text('word/document.xml');
const partsOf = (pkg) => ['word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/_rels/document.xml.rels'].filter((p) => pkg.has(p)).map((p) => pkg.text(p));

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
const sound = (view) => {
  const pkg = packed(view);
  for (const xml of partsOf(pkg)) assert.equal(wellFormed(xml), 'yes');
  const rels = pkg.text('word/_rels/document.xml.rels');
  const held = new Set([...rels.matchAll(/\bId="([^"]*)"/g)].map((m) => m[1]));
  for (const m of pkg.text('word/document.xml').matchAll(/\br:(?:id|embed)="([^"]*)"/g)) assert.ok(held.has(m[1]), `${m[1]} is in the relationships`);
  for (const m of rels.matchAll(/Target="(media\/[^"]*)"/g)) assert.ok(pkg.has(`word/${m[1]}`), m[1]);
};
/** What a list paragraph is numbered with: 'bullet', 'decimal', 'lowerLetter'… and its level. */
const listOf = (view, block) => {
  if (!block.numbering) return null;
  const xml = packed(view).text('word/numbering.xml');
  const num = new RegExp(`<w:num w:numId="${block.numbering.numId}"[^>]*>[\\s\\S]*?</w:num>`).exec(xml)[0];
  const abstract = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${/w:abstractNumId w:val="(\d+)"/.exec(num)[1]}"[\\s\\S]*?</w:abstractNum>`).exec(xml)[0];
  const level = new RegExp(`<w:lvl w:ilvl="${block.numbering.level}"[\\s\\S]*?</w:lvl>`).exec(abstract)[0];
  return `${block.numbering.level} ${/w:numFmt w:val="(\w+)"/.exec(level)[1]}`;
};

for (const [source, html] of Object.entries(SAMPLES)) {
  const pasted = () => {
    const view = open(['Before']);
    caret(view, 0, 6);
    assert.equal(pasteHtml(view, { html, text: WORDS }), 'page');
    return view;
  };
  const find = (view, text) => view.blocks.find((b) => b.text === text);
  const line = (view) => view.blocks.find((b) => b.text.startsWith('Water'));

  test(`${source}: every line arrives once, in order, and nothing else does`, () => {
    const view = pasted();
    assert.deepEqual(words(view).filter(Boolean), ['Before', 'Garden notes', 'Water the beans in the morning, not at noon, says the red label on the packet.',
      'Seeds', 'Round ones', 'Pots', 'Dig', 'Sow', 'Two to a hole', 'Wait', 'Plant', 'Weeks', 'Bean', 'Nine']);
    sound(view);
  });
  test(`${source}: bold, italic, underline, strikethrough and colour`, () => {
    const runs = line(pasted()).runs;
    const only = (key) => runs.filter((r) => r[key] && !r.link).map((r) => r.text);
    assert.deepEqual([only('bold'), only('italic'), only('underline'), only('strike')], [['beans'], ['morning'], ['not'], ['noon']]);
    assert.match(runs.find((r) => r.text === 'red').rPr, /<w:color w:val="C00000"\/>/);
  });
  test(`${source}: a link goes to its address`, () => {
    const view = pasted();
    const link = line(view).runs.filter((r) => r.link);
    assert.deepEqual(link.map((r) => r.text), ['the packet']);
    const id = /r:id="([^"]*)"/.exec(link[0].link)[1];
    assert.match(packed(view).text('word/_rels/document.xml.rels'), new RegExp(`Id="${id}"[^>]*Target="https://example\\.test/beans\\?a=1&amp;b=2"[^>]*TargetMode="External"`));
  });
  test(`${source}: a heading is a heading of the document's own`, () => {
    const view = pasted();
    assert.equal(find(view, 'Garden notes').style, 'Heading2');
    assert.match(packed(view).text('word/styles.xml'), /w:styleId="Heading2"/);
  });
  test(`${source}: bullets and numbers, nested, each list numbered for itself`, () => {
    const view = pasted();
    const kinds = ['Seeds', 'Round ones', 'Pots', 'Dig', 'Sow', 'Two to a hole', 'Wait'].map((t) => listOf(view, find(view, t)));
    assert.deepEqual(kinds, ['0 bullet', '1 bullet', '0 bullet', '0 decimal', '0 decimal', '1 lowerLetter', '0 decimal']);
    assert.equal(find(view, 'Dig').numbering.numId, find(view, 'Wait').numbering.numId);
    assert.notEqual(find(view, 'Dig').numbering.numId, find(view, 'Pots').numbering.numId);
  });
  test(`${source}: a table, its heavy words and its shaded cell`, () => {
    const view = pasted();
    const cells = view.blocks.filter((b) => b.container);
    assert.deepEqual(cells.map((b) => `${b.container.split(':').slice(1).join(' ')} ${b.text}`), ['r0 c0 Plant', 'r0 c1 Weeks', 'r1 c0 Bean', 'r1 c1 Nine']);
    assert.ok(cells[0].runs[0].bold && !cells[2].runs[0].bold);
    assert.equal((main(view).match(/<w:tbl>/g) || []).length, 1);
    assert.equal((main(view).match(/w:fill="FFF2CC"/g) || []).length, 1);
  });
  test(`${source}: the picture the clipboard holds, at its size`, () => {
    const view = pasted();
    const held = view.blocks.flatMap((b) => b.images || []);
    assert.deepEqual(held.map((i) => [i.widthPx, i.heightPx, i.descr]), [[40, 30, 'A red square']]);
    assert.ok(Buffer.from(packed(view).read(held[0].part)).equals(Buffer.from(PICTURE, 'base64')));
  });
  test(`${source}: one Undo takes the whole paste away, and one Redo brings it back`, () => {
    const view = open();
    caret(view, 0, 3);
    const was = main(view);
    pasteHtml(view, { html, text: WORDS });
    const then = main(view);
    assert.notEqual(then, was);
    view.undo();
    assert.equal(main(view), was);
    assert.deepEqual(view.focus, { block: 0, offset: 3 });
    assert.equal(view.canUndo ?? false, false, 'there was one step only');
    view.redo();
    assert.equal(main(view), then);
    sound(view);
    // And once more after an Undo: the lists still find their numbers.
    view.undo();
    pasteHtml(view, { html, text: WORDS });
    assert.equal(listOf(view, view.blocks.find((b) => b.text === 'Dig')), '0 decimal');
    sound(view);
  });
  test(`${source}: the page as Windows wraps it reads the same`, () => {
    const view = open(['Before']);
    caret(view, 0, 6);
    pasteHtml(view, { html: onWindows(html), text: WORDS });
    assert.deepEqual(words(view), words(pasted()));
  });
  test(`${source}: recorded as an insertion while Track Changes is on, and Reject All leaves nothing`, () => {
    const view = open();
    caret(view, 0, 3);
    view.setTrackChanges(true, 'Ann');
    pasteHtml(view, { html, text: WORDS });
    const xml = main(view);
    sound(view);
    for (const run of xml.replace(/<w:(ins|del)\b[^>]*[^/]>[\s\S]*?<\/w:\1>/g, '').matchAll(/<w:t\b[^>]*>([^<]*)/g)) assert.ok(['Bef', 'ore', 'After'].includes(run[1]), `"${run[1]}" is recorded`);
    view.rejectChanges({ all: true });
    assert.deepEqual(words(view), ['Before', 'After']);
    assert.doesNotMatch(main(view), /<w:tbl>|<w:drawing>/);
  });
}

test('where the caret is: one line joins the words round it, several stand between them', () => {
  const at = (block, offset, html, paragraphs) => {
    const view = open(paragraphs);
    caret(view, block, offset);
    pasteHtml(view, { html });
    sound(view);
    return [words(view), view.focus];
  };
  assert.deepEqual(at(0, 3, '<p>a <b>b</b></p>'), [['Befa bore', 'After'], { block: 0, offset: 6 }]);
  assert.deepEqual(at(0, 3, '<h1>H</h1>'), [['Bef', 'H', 'ore', 'After'], { block: 1, offset: 1 }]);
  assert.deepEqual(at(0, 3, '<p>one</p><h1>H</h1><p>two</p>'), [['Befone', 'H', 'twoore', 'After'], { block: 2, offset: 3 }]);
  assert.deepEqual(at(0, 6, '<p>one</p><p>two</p>'), [['Beforeone', 'two', 'After'], { block: 1, offset: 3 }]);
  assert.deepEqual(at(0, 0, '<h1>H</h1><p>two</p>'), [['H', 'twoBefore', 'After'], { block: 1, offset: 3 }]);
  assert.deepEqual(at(0, 6, '<table><tr><td>x<td>y</table>'), [['Before', 'x', 'y', '', 'After'], { block: 3, offset: 0 }]);
  assert.deepEqual(at(1, 0, '<h1>H</h1><p>two</p>', ['Before', '', 'After']), [['Before', 'H', 'two', 'After'], { block: 2, offset: 3 }]);
  assert.deepEqual(at(0, 0, '<table border=1><tr><td>x</table><table border=1><tr><td>y</table>', ['']), [['x', '', 'y', ''], { block: 3, offset: 0 }]);
  // A table of one cell with no line round it only places words on a web page.
  assert.deepEqual(at(0, 3, '<table><tr><td>x</table>'), [['Befxore', 'After'], { block: 0, offset: 4 }]);
});

test('a selection gives way to the paste, and one Undo brings it back', () => {
  const view = open();
  const was = main(view);
  view.setSelection({ block: 0, offset: 2 }, { block: 1, offset: 2 });
  pasteHtml(view, { html: '<p>x</p><ul><li>y</ul>' });
  assert.deepEqual(words(view), ['Bex', 'y', 'ter']);
  view.undo();
  assert.equal(main(view), was);
});

test('in a table cell a pasted table comes as lines, and the cell keeps the rest', () => {
  const view = open();
  caret(view, 0, 6);
  view.insertTable(1, 2);
  caret(view, view.blocks.findIndex((b) => b.container), 0);
  pasteHtml(view, { html: SAMPLES.browser });
  sound(view);
  const cell = view.blocks.filter((b) => b.container?.endsWith('r0:c0'));
  assert.deepEqual(cell.map((b) => b.text).filter(Boolean).slice(-2), ['Plant\tWeeks', 'Bean\tNine']);
  assert.equal((main(view).match(/<w:tbl>/g) || []).length, 1);
  assert.equal(cell.flatMap((b) => b.images || []).length, 1);
});

test('nothing in a pasted page runs, is fetched, or reaches the file', (t) => {
  const asked = [];
  t.mock.method(globalThis, 'fetch', async (url) => { asked.push(String(url)); throw new Error('no'); });
  const html = `<p onclick="alert(1)">Safe<script>globalThis.__ran = 1; document.write('W')</script><style>@import url(https://bad.test/a.css); p{background:url(https://bad.test/b.png)}</style></p>
    <img src=x onerror="globalThis.__ran = 1"><iframe src="https://bad.test/frame" srcdoc="<p>framed</p>">inside</iframe><object data="https://bad.test/o">obj</object><embed src="https://bad.test/e">
    <p><img src="https://bad.test/cat.png" alt="A cat" width="300" height="200"> <img src="file:///C:/Windows/win.ini" alt="ini"><img src="\\\\\\\\bad.test\\\\share\\\\p.png" alt="share"></p>
    <p><a href="javascript:alert(1)">js</a> <a href=" java&#10;script:alert(1)">split</a> <a href="file:///C:/x.exe">file</a> <a href="data:text/html,<script>1</script>">data</a> <a href="ms-msdt:/id">scheme</a> <a href="\\\\\\\\bad.test\\\\s">unc</a> <a href="https://good.test/?q=&quot;/&gt;&lt;w:p&gt;">good</a></p>
    <svg onload="alert(1)"><text>svg</text></svg><math><mi>q</mi></math><form action="https://bad.test/f"><input value="typed"><button>Go</button></form>
    <p style="font-family:'x&quot;/><w:instrText>DDEAUTO</w:instrText>'">&lt;w:fldSimple w:instr="DDEAUTO"/&gt; ]]&gt; &#0;&#x1F;&#xFFFF;&#xD800; end</p>
    <p><img src="data:image/svg+xml,<svg onload=alert(1)>" alt="drawn"><img src="data:image/png;base64,bm90IGEgcGljdHVyZQ==" alt="not one"></p>`;
  const view = open(['Before']);
  caret(view, 0, 6);
  assert.equal(pasteHtml(view, { html }), 'page');
  sound(view);
  const pkg = packed(view);
  const rels = pkg.text('word/_rels/document.xml.rels');
  assert.deepEqual([...rels.matchAll(/Target="([^"]*)" TargetMode="External"/g)].map((m) => m[1]), ['https://good.test/?q=%22/%3E%3Cw:p%3E']);
  assert.doesNotMatch(partsOf(pkg).join(''), /bad\.test|javascript:|msdt|onerror|onclick|<w:instrText|<w:fldSimple|<w:drawing/);
  assert.equal(globalThis.__ran, undefined);
  assert.deepEqual(asked, []);
  const said = words(view).join('\n');
  assert.match(said, /A cat/);
  assert.match(said, /<w:fldSimple w:instr="DDEAUTO"\/>/);
  assert.doesNotMatch(said, /alert|framed|document\.write/);
});

test('pages made to break a reader end quickly, and leave a sound document or the plain words', () => {
  const pages = {
    deep: '<div>'.repeat(60000) + 'x',
    'deep lists': '<ul><li>'.repeat(3000) + 'x',
    'deep tables': '<table><tr><td>'.repeat(2000) + 'x',
    'wide spans': '<table><tr><td colspan=999999999 rowspan=999999999>x</table>',
    'many spans': `<table>${'<tr><td colspan=1000 rowspan=1000>x'.repeat(300)}</table>`,
    'open tags': '<a <b <c '.repeat(40000),
    entities: '&#x110000;&bogus;&amp'.repeat(20000),
    'style soup': `<p style="${'color:rgb(;font-size:1e999px;margin-left:-1e99px;'.repeat(5000)}">x</p>`,
    'huge sizes': '<p style="font-size:9999999px;margin-left:99999999px;text-indent:-9999999px">x</p>',
    'word lists': `<p style='mso-list:l999999999999 level999 lfo99999999999'>x</p>`,
    header: 'Version:0.9\r\nStartHTML:99999999999\r\nEndHTML:-1\r\n<p>x</p>',
    'own names': '<p style="constructor:1;__proto__:2;toString:3">x</p><constructor>y</constructor><__proto__>z</__proto__>',
  };
  for (const [name, html] of Object.entries(pages)) {
    const view = open();
    caret(view, 0, 3);
    const was = main(view);
    const from = process.cpuUsage();
    pasteHtml(view, { html, text: 'plain x' });
    const used = process.cpuUsage(from);
    assert.ok((used.user + used.system) / 1e6 < 15, `${name}: ${(used.user + used.system) / 1e6} s of work`);
    assert.notEqual(main(view), was, name);
    sound(view);
    view.undo();
    assert.equal(main(view), was, name);
  }
});

test('a page that cannot be used leaves its words, and one that fails half way leaves nothing of itself', () => {
  for (const html of ['', '   ', '<p> </p><p></p>', '<script>1</script>']) {
    const view = open(['Before']);
    caret(view, 0, 6);
    assert.equal(pasteHtml(view, { html, text: ' words' }), 'words');
    assert.deepEqual(words(view), ['Before words']);
  }
  const view = open();
  const was = main(view);
  assert.throws(() => view.pasteBlocks(({ doc }) => { doc.addLinks(['https://example.test/']); throw new Error('half way'); }), /half way/);
  assert.equal(main(view), was);
  assert.equal(view.canUndo ?? false, false);
  // An email body takes no paragraphs of a document: its own paste is as it was.
  const letter = openHtml('<p>Dear</p>');
  letter.setSelection({ block: 0, offset: 4 }, { block: 0, offset: 4 });
  assert.equal(pasteHtml(letter, { html: '<b>x</b>', text: ' Sam' }), 'words');
  assert.equal(letter.blocks[0].text, 'Dear Sam');
});

test('pale words from a dark page can be read on a white one, and stay pale on a dark cell', () => {
  const view = open(['Before']);
  caret(view, 0, 6);
  pasteHtml(view, { html: '<p></p><p>first</p><p style="color:#eee">seen</p><p style="color:#c00">red</p><table><tr><td style="background:#222;color:#eee">cell</table>' });
  const colour = (text) => /<w:color w:val="(\w+)"/.exec(view.blocks.flatMap((b) => b.runs).find((r) => r.text === text).rPr || '')?.[1];
  assert.deepEqual([colour('seen'), colour('red'), colour('cell')], [undefined, 'CC0000', 'EEEEEE']);
});

test('two hundred pages paste in a few seconds, and leave with one Undo', () => {
  const say = 'A line of made up words that says nothing in particular but fills the width of a page. ';
  let html = '';
  for (let p = 0; p < 200; p += 1) {
    html += `<h2>Part ${p}</h2>${`<p>${say.repeat(3)}<b>bold</b> ${say}<a href="https://example.test/${p}">link</a></p>`.repeat(8)}<ul><li>one<li>two<li>three</ul><table><tr><td>a<td>b<tr><td>c<td>d</table>`;
  }
  const view = open();
  caret(view, 0, 3);
  const was = main(view);
  // The processor's time and not the clock's: another program's work is not this one's.
  let from = process.cpuUsage();
  pasteHtml(view, { html });
  let used = process.cpuUsage(from);
  assert.ok((used.user + used.system) / 1e6 < 12, `the page took ${(used.user + used.system) / 1e6} s`);
  assert.equal(view.blocks.filter((b) => b.style === 'Heading2').length, 200);
  view.undo();
  assert.equal(main(view), was);
  from = process.cpuUsage();
  view.pasteText(Array.from({ length: 6000 }, (_, i) => say + i).join('\n'));
  used = process.cpuUsage(from);
  assert.ok((used.user + used.system) / 1e6 < 12, `the words took ${(used.user + used.system) / 1e6} s`);
  assert.equal(view.blocks.length, 6001);
  view.undo();
  assert.equal(main(view), was);
});

test('a long paste of words makes the very paragraphs typing its lines one by one makes', () => {
  const lines = Array.from({ length: 16 }, (_, i) => (i % 5 === 3 ? '' : i % 7 === 2 ? `tab\there <&> ${i}` : `line ${i}`));
  const places = {
    middle: (v) => caret(v, 1, 3),
    end: (v) => caret(v, 1, 5),
    bold: (v) => { v.setSelection({ block: 1, offset: 0 }, { block: 1, offset: 5 }); v.toggleFormat('b'); caret(v, 1, 3); },
    selection: (v) => v.setSelection({ block: 0, offset: 2 }, { block: 1, offset: 3 }),
    list: (v) => { caret(v, 1, 5); v.setParagraphFormat({ list: 'bullet' }); },
    tracked: (v) => { v.setTrackChanges(true, 'Ann'); caret(v, 1, 3); },
    cell: (v) => { caret(v, 1, 5); v.insertTable(2, 2); caret(v, v.blocks.findIndex((b) => b.container), 0); },
  };
  for (const [name, put] of Object.entries(places)) {
    for (const text of [lines.join('\n'), ['', ...lines, ''].join('\r\n')]) {
      const [quick, slow] = [false, true].map((byLine) => {
        const view = open(['First', 'Hello', 'Last']);
        put(view);
        if (byLine) Object.defineProperty(view, 'takesBlocks', { value: false });
        view.pasteText(text);
        return [main(view).replace(/w:(id|date)="[^"]*"/g, ''), view.focus];
      });
      assert.deepEqual(quick, slow, name);
    }
  }
});
