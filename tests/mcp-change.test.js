// The AI tools that change a document, a workbook or a presentation and save it
// as a new copy. On real sample files, not only on files Office made: the
// original is only read, every part the changes did not name comes through byte
// for byte, a change that cannot be made leaves no file, and nothing is ever
// written over a file that is there.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createTools, documentText, presentationText, workbookText } from '../apps/desktop/main/mcp/tools.js';
import { MODE_KEY, FOLDERS_KEY, readLog } from '../apps/desktop/main/mcp/access.js';
import { CHANGE_MAX_BYTES } from '../apps/desktop/main/mcp/change-tools.js';
import { TOOL_PACK } from '@rutba/office-shell/pack-tools';
import { OoxmlPackage } from '@rutba/ooxml/package';
import { Document } from '@rutba/ooxml/document';
import { Workbook } from '@rutba/ooxml/workbook';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sample = (name) => fs.readFileSync(path.join(HERE, name));
const textOf = (r) => r.content.map((c) => c.text).join('\n');

function setup() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-change-'));
  const work = path.join(dir, 'work');
  const read = path.join(dir, 'read-only');
  fs.mkdirSync(work);
  fs.mkdirSync(read);
  const settings = { [MODE_KEY]: 'always', [FOLDERS_KEY]: [work, { path: read, step: 'read' }] };
  const tools = createTools({ settings: () => settings, dataDir: dir });
  const put = (name, bytes, folder = work) => {
    fs.writeFileSync(path.join(folder, name), bytes);
    return path.join(folder, name);
  };
  const get = (name) => fs.readFileSync(path.join(work, name));
  return { dir, work, read, tools, put, get };
}

/** Which parts of the package differ between two files. */
function diff(before, after) {
  const a = OoxmlPackage.read(before);
  const b = OoxmlPackage.read(after);
  return {
    changed: a.partNames().filter((n) => b.has(n) && !a.read(n).equals(b.read(n))).sort(),
    added: b.partNames().filter((n) => !a.has(n)).sort(),
    removed: a.partNames().filter((n) => !b.has(n)).sort(),
  };
}
const only = (...changed) => ({ changed: changed.sort(), added: [], removed: [] });

/** One call on a sample file: the answer, what was written, and the check that the original was only read. */
async function change(ctx, tool, source, changes, name = 'copy' + path.extname(source)) {
  const original = sample(source);
  const from = ctx.put('original' + path.extname(source), original);
  const result = await ctx.tools.call(tool, { path: from, to: name, changes });
  assert.ok(fs.readFileSync(from).equals(original), 'the original is only read');
  const written = fs.existsSync(path.join(ctx.work, name)) ? ctx.get(name) : null;
  return { result, text: textOf(result), original, written };
}

/** A sample with one part rewritten, added where it was not there. */
function altered(bytes, part, edit) {
  const pkg = OoxmlPackage.read(bytes);
  if (pkg.has(part)) {
    const next = edit(pkg.text(part));
    assert.notEqual(next, pkg.text(part), 'the sample was altered');
    pkg.write_(part, next);
  } else {
    pkg.addPart(part, edit(''), 'application/xml');
  }
  return pkg.write();
}

/** A Word sample with a setting added, its settings part made where it has none. */
function withSetting(bytes, element) {
  if (OoxmlPackage.read(bytes).has('word/settings.xml')) return altered(bytes, 'word/settings.xml', (x) => x.replace('</w:settings>', element + '</w:settings>'));
  const pkg = OoxmlPackage.read(bytes);
  pkg.addPart('word/settings.xml', '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + element + '</w:settings>', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
  pkg.addRelationshipTo(pkg.mainDocument(), 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', 'settings.xml');
  return pkg.write();
}

const paragraphs = (bytes) => {
  const doc = Document.open(bytes);
  return doc.editParagraphs().map((p) => String(p.text ?? ''));
};

test('the three change tools are listed, each under the app it needs', async () => {
  const { tools } = setup();
  const listed = (await tools.list()).map((t) => t.name);
  for (const [name, pack] of [['change_document', 'word'], ['change_workbook', 'sheets'], ['change_presentation', 'slides']]) {
    assert.ok(listed.includes(name), name);
    assert.equal(TOOL_PACK[name], pack);
  }
});

test('a Word document: words replaced everywhere or in one place, list items, table rows and paragraphs, in the body part alone', async () => {
  const ctx = setup();
  const source = 'corpus-public/docx/complex-parts.docx';
  const before = paragraphs(sample(source));
  const { result, text, original, written } = await change(ctx, 'change_document', source, [
    { do: 'add_list_items', items: ['Credits issued after the period'] },
    { do: 'add_table_rows', table: 1, rows: [['Carried forward', '1,000']] },
    { do: 'add_paragraphs', after_heading: 'confirmation of balance', paragraphs: ['Added under the heading.'] },
    { do: 'add_paragraphs', paragraphs: ['Added at the end.'] },
  ]);
  assert.equal(result.isError, undefined, text);
  assert.match(text, /The original was not changed/);
  assert.match(text, /Change 2 \(add_table_rows\): 1 row$/m);
  assert.deepEqual(diff(original, written), only('word/document.xml'));
  const after = paragraphs(written);
  for (const added of ['Credits issued after the period', 'Carried forward', 'Added under the heading.', 'Added at the end.']) {
    assert.ok(after.includes(added), added);
  }
  const heading = after.findIndex((p) => p.trim().toLowerCase() === 'confirmation of balance');
  assert.equal(after[heading + 1], 'Added under the heading.');
  assert.equal(after.filter(Boolean).at(-1), 'Added at the end.');
  // What was there is all still there, in its order.
  let at = 0;
  for (const line of before) {
    const found = after.indexOf(line, at);
    assert.ok(found >= 0, 'kept: ' + line);
    at = found + 1;
  }
});

test('a Word document: a place by its number, words split over runs, and the footnotes and headers', async () => {
  const ctx = setup();
  const source = 'corpus-public/docx/office-showcase.docx';
  const all = await change(ctx, 'change_document', source, [{ do: 'replace_words', find: 'the', with: 'THE' }], 'all.docx');
  assert.equal(all.result.isError, undefined, all.text);
  const places = Number(/(\d+) places/.exec(all.text)[1]);
  assert.ok(places > 5);
  const parts = diff(all.original, all.written);
  assert.deepEqual([parts.added, parts.removed], [[], []]);
  assert.ok(parts.changed.every((p) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(p)), parts.changed.join());

  const one = await change(ctx, 'change_document', source, [{ do: 'replace_words', find: 'the', with: 'Qqq', occurrence: 2 }], 'one.docx');
  assert.equal(one.result.isError, undefined, one.text);
  assert.equal(documentText(one.written).match(/Qqq/g).length, 1);

  // A text box is written twice in the file, for newer and older readers: both change alike.
  const box = await change(ctx, 'change_document', source, [{ do: 'replace_words', find: 'floating', with: 'drifting' }], 'box.docx');
  assert.equal(box.result.isError, undefined, box.text);
  const boxes = (bytes, word) => OoxmlPackage.read(bytes).text('word/document.xml').match(/<w:txbxContent\b[\s\S]*?<\/w:txbxContent>/g).filter((x) => x.includes(word)).length;
  assert.equal(boxes(box.original, 'floating'), 2);
  assert.equal(boxes(box.written, 'floating'), 0);
  assert.equal(boxes(box.written, 'drifting'), 2);

  const header = await change(ctx, 'change_document', source, [{ do: 'replace_words', find: 'header', with: 'heading line' }], 'header.docx');
  assert.equal(header.result.isError, undefined, header.text);
  assert.ok(diff(header.original, header.written).changed.includes('word/header2.xml'));
  assert.match(OoxmlPackage.read(header.written).text('word/header2.xml'), /heading line/);

  // One word written as three runs is found, and takes the first run's look.
  const split = altered(sample('corpus-public/docx/letter.docx'), 'word/document.xml', (s) => s.replace('</w:body>', '')
    .replace('<w:body>', '<w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Zor</w:t></w:r><w:r><w:t>blax</w:t></w:r><w:r><w:t xml:space="preserve"> ends</w:t></w:r></w:p>') + '</w:body>');
  ctx.put('split.docx', split);
  const r = await ctx.tools.call('change_document', { path: 'split.docx', to: 'joined.docx', changes: [{ do: 'replace_words', find: 'Zorblax', with: 'Joined' }] });
  assert.equal(r.isError, undefined, textOf(r));
  assert.match(OoxmlPackage.read(ctx.get('joined.docx')).text('word/document.xml'), /<w:r><w:rPr><w:b\/><\/w:rPr><w:t(?: [^>]*)?>Joined<\/w:t><\/w:r>/);
});

test('a Word document: content controls are filled by title or tag', async () => {
  const ctx = setup();
  const source = 'corpus-public/docx/complex-parts.docx';
  const { result, text, original, written } = await change(ctx, 'change_document', source, [
    { do: 'fill_field', field: 'Outstanding balance', value: '2,082,600' },
    { do: 'fill_field', field: 'RUTBA_AS_OF', value: '31 December 2026' },
  ]);
  assert.equal(result.isError, undefined, text);
  assert.deepEqual(diff(original, written), only('word/document.xml'));
  const read = documentText(written);
  assert.match(read, /2,082,600/);
  assert.match(read, /31 December 2026/);
  const controls = (bytes) => OoxmlPackage.read(bytes).text('word/document.xml').match(/<w:sdtPr>[\s\S]*?<\/w:sdtPr>/g).length;
  assert.equal(controls(written), controls(original), 'every control is still a control');
});

test('a Word document with tracked changes on: the change is a tracked change, and rejecting it gives the words back', async () => {
  const ctx = setup();
  for (const source of ['corpus-public/docx/letter.docx', 'fixtures/word-edits.docx', 'corpus-public/docx/complex-parts.docx']) {
    const on = withSetting(sample(source), '<w:trackRevisions/>');
    ctx.put('tracked.docx', on);
    const name = 'out-' + path.basename(source);
    const r = await ctx.tools.call('change_document', { path: 'tracked.docx', to: name, changes: [
      { do: 'replace_words', find: 'the', with: 'THE', occurrence: 2 },
      { do: 'add_paragraphs', paragraphs: ['A tracked line'] },
    ] });
    assert.equal(r.isError, undefined, source + ': ' + textOf(r));
    const doc = Document.open(ctx.get(name));
    const changes = doc.trackedChanges();
    assert.ok(changes.length >= 2 && changes.every((c) => c.author === 'AI app'), source);
    doc.rejectAllChanges();
    assert.deepEqual(paragraphs(doc.save()).filter(Boolean), paragraphs(on).filter(Boolean), source);
  }
  const rows = await ctx.tools.call('change_document', { path: 'tracked.docx', to: 'rows.docx', changes: [{ do: 'add_table_rows', rows: [['a']] }] });
  assert.equal(rows.isError, true);
  assert.match(textOf(rows), /tracked changes are on/);
  assert.ok(!fs.existsSync(path.join(ctx.work, 'rows.docx')));
});

test('tracked changes beside a table: what is added at the end or after a heading rejects away to the file as it was', async () => {
  const ctx = setup();
  const made = await ctx.tools.call('create_document', { path: 'base.docx', blocks: [
    { type: 'heading', level: 1, text: 'Figures' },
    { type: 'table', rows: [['a', 'b'], ['c', 'd']] },
  ] });
  assert.equal(made.isError, undefined, textOf(made));
  const on = withSetting(ctx.get('base.docx'), '<w:trackRevisions/>');
  const tables = (bytes) => OoxmlPackage.read(bytes).text('word/document.xml').match(/<w:tbl>/g).length;
  for (const [name, extra] of [['end.docx', {}], ['head.docx', { after_heading: 'Figures' }]]) {
    ctx.put('tracked.docx', on);
    const r = await ctx.tools.call('change_document', { path: 'tracked.docx', to: name, changes: [{ do: 'add_paragraphs', paragraphs: ['First', 'Second'], ...extra }] });
    assert.equal(r.isError, undefined, textOf(r));
    const doc = Document.open(ctx.get(name));
    assert.ok(doc.trackedChanges().length, name);
    doc.rejectAllChanges();
    const back = doc.save();
    assert.equal(tables(back), tables(on), name);
    assert.deepEqual(paragraphs(back).filter(Boolean), paragraphs(on).filter(Boolean), name);
  }
});

/** Every cell of every sheet: what it shows, its formula and its look, by sheet and address. */
function cellsOf(bytes) {
  const wb = Workbook.open(bytes);
  const out = new Map();
  for (const name of wb.sheetNames()) {
    for (const c of wb.cells(name)) {
      const formula = c.cached !== undefined;
      out.set(name + '!' + c.ref, { value: formula ? c.cached : c.value, formula: formula ? c.value : null, style: c.style ?? null });
    }
  }
  return out;
}

test('a workbook: a cell written keeps its look, the results that hang on it are worked out again, and nothing else moves', async () => {
  const ctx = setup();
  const source = 'corpus-public/xlsx/office-showcase.xlsx';
  const wb = Workbook.open(sample(source));
  const sheet = wb.sheetNames()[0];
  const number = [...wb.cells(sheet)].find((c) => c.ref === 'B2');
  const { result, text, original, written } = await change(ctx, 'change_workbook', source, [{ do: 'set_cell', sheet, cell: number.ref, value: number.value + 1000 }]);
  assert.equal(result.isError, undefined, text);
  const parts = diff(original, written);
  assert.deepEqual(parts.added, []);
  assert.ok(parts.removed.every((p) => p === 'xl/calcChain.xml'), parts.removed.join());
  assert.ok(parts.changed.every((p) => /^xl\/worksheets\/|^xl\/workbook\.xml$|_rels\/|^\[Content_Types\]\.xml$/.test(p)), parts.changed.join());
  // Outside its cells each sheet reads as it did.
  const outside = (bytes, part) => OoxmlPackage.read(bytes).text(part).replace(/<sheetData[\s\S]*<\/sheetData>/, '');
  for (const part of parts.changed.filter((p) => p.startsWith('xl/worksheets/sheet'))) assert.equal(outside(written, part), outside(original, part), part);

  const a = cellsOf(original);
  const b = cellsOf(written);
  assert.deepEqual([...b.keys()].sort(), [...a.keys()].sort());
  const moved = [...a.keys()].filter((k) => a.get(k).value !== b.get(k).value);
  assert.ok(moved.includes(sheet + '!' + number.ref));
  for (const key of moved) {
    if (key !== sheet + '!' + number.ref) assert.ok(a.get(key).formula, key + ' moved and is no formula');
  }
  assert.ok(moved.length > 1, 'a result that hung on the cell was worked out again');
  for (const key of a.keys()) {
    assert.equal(b.get(key).style, a.get(key).style, key);
    assert.equal(b.get(key).formula, a.get(key).formula, key);
  }
});

test('a workbook: rows under the last used row, and a new sheet with a formula', async () => {
  const ctx = setup();
  for (const source of ['corpus-public/xlsx/budget.xlsx', 'corpus-public/xlsx/complex-parts.xlsx', 'fixtures/excel-structure.xlsx', 'fixtures/strict/showcase-strict.xlsx']) {
    const wb = Workbook.open(sample(source));
    const sheet = wb.sheetNames()[0];
    const name = path.basename(source);
    const { result, text, original, written } = await change(ctx, 'change_workbook', source, [
      { do: 'add_rows', sheet, rows: [['New row', 5, true]] },
      { do: 'add_sheet', name: 'Added', rows: [['a', 2], ['=1+1', '=SUM(B1:B1)']] },
    ], 'rows-' + name);
    assert.equal(result.isError, undefined, source + ': ' + text);
    const a = cellsOf(original);
    const b = cellsOf(written);
    for (const key of a.keys()) {
      assert.deepEqual(b.get(key).value, a.get(key).value, source + ' ' + key);
      assert.equal(b.get(key).style, a.get(key).style, source + ' ' + key);
    }
    assert.equal(b.get('Added!A2').value, 2, source);
    assert.equal(b.get('Added!B2').value, 2, source);
    assert.ok([...b.entries()].some(([k, c]) => k.startsWith(sheet + '!') && c.value === 'New row'), source);
    const parts = diff(original, written);
    assert.ok(parts.removed.every((p) => p === 'xl/calcChain.xml'), parts.removed.join());
    assert.equal(parts.added.filter((p) => p.startsWith('xl/worksheets/')).length, 1, parts.added.join());
    assert.ok(parts.changed.every((p) => /^xl\/worksheets\/|^xl\/workbook\.xml$|_rels\/|^\[Content_Types\]\.xml$|^docProps\/app\.xml$|^xl\/(sharedStrings|styles)\.xml$/.test(p)), source + ': ' + parts.changed.join());
    assert.match(workbookText(written), /New row/);
    assert.equal(/Charts keep the figures/.test(text), OoxmlPackage.read(original).partNames().some((p) => p.startsWith('xl/charts/chart')), source + ': ' + text);
  }
});

test('a workbook: a protected sheet, a merged cell, an array formula and a formula that cannot be worked out are refused', async () => {
  const ctx = setup();
  const made = await ctx.tools.call('create_workbook', { path: 'base.xlsx', sheets: [{ name: 'Data', rows: [[1, 2], [3, 4], [5, 6]] }] });
  assert.equal(made.isError, undefined, textOf(made));
  const base = ctx.get('base.xlsx');
  const part = 'xl/worksheets/sheet1.xml';
  const cases = [
    [(s) => s.replace('</sheetData>', '</sheetData><sheetProtection sheet="1"/>'), 'A1', /is protected/],
    [(s) => s.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>'), 'B1', /inside the merged cells A1:B1; only A1/],
    [(s) => s.replace('</row>', '<c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row>'), 'C2', /part of the array formula over C1:C3/],
  ];
  for (const [edit, cell, why] of cases) {
    ctx.put('case.xlsx', altered(base, part, edit));
    const r = await ctx.tools.call('change_workbook', { path: 'case.xlsx', to: 'no.xlsx', changes: [{ do: 'set_cell', sheet: 'Data', cell, value: 9 }] });
    assert.equal(r.isError, true, cell);
    assert.match(textOf(r), why);
    assert.ok(!fs.existsSync(path.join(ctx.work, 'no.xlsx')));
  }
  ctx.put('case.xlsx', altered(base, part, (s) => s.replace('</row>', '<c r="C1"><f>NOSUCHFUNCTION(A1)</f><v>7</v></c></row>')));
  const r = await ctx.tools.call('change_workbook', { path: 'case.xlsx', to: 'no.xlsx', changes: [{ do: 'set_cell', sheet: 'Data', cell: 'A1', value: 9 }] });
  assert.equal(r.isError, true, textOf(r));
  assert.match(textOf(r), /cannot work it out/);
  assert.ok(!fs.existsSync(path.join(ctx.work, 'no.xlsx')));
});

test('a presentation: words replaced in shapes, tables and notes, on one slide or all, in those parts alone', async () => {
  const ctx = setup();
  const source = 'corpus-public/pptx/office-showcase.pptx';
  const { result, text, original, written } = await change(ctx, 'change_presentation', source, [{ do: 'replace_words', find: 'Rutba', with: 'Sample' }]);
  assert.equal(result.isError, undefined, text);
  const parts = diff(original, written);
  assert.deepEqual([parts.added, parts.removed], [[], []]);
  assert.ok(parts.changed.length && parts.changed.every((p) => /^ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml$/.test(p)), parts.changed.join());
  assert.ok(!presentationText(written).includes('Rutba'));
  // Nothing but the words of the runs is different.
  const bare = (bytes, part) => OoxmlPackage.read(bytes).text(part).replace(/<a:t(?: [^>]*)?(?:\/>|>[^<]*<\/a:t>)/g, '<a:t/>');
  for (const part of parts.changed) assert.equal(bare(written, part), bare(original, part), part);

  const table = await change(ctx, 'change_presentation', source, [{ do: 'replace_words', find: 'North', with: 'Upper' }], 'table.pptx');
  assert.equal(table.result.isError, undefined, table.text);
  assert.match(presentationText(table.written), /Upper/);
  const notes = await change(ctx, 'change_presentation', source, [{ do: 'replace_words', find: 'Speaker notes', with: 'Talking points' }], 'notes.pptx');
  assert.equal(notes.result.isError, undefined, notes.text);
  assert.ok(diff(notes.original, notes.written).changed.every((p) => p.startsWith('ppt/notesSlides/')));

  const wrong = await change(ctx, 'change_presentation', source, [{ do: 'replace_words', find: 'North', with: 'x', slide: 1 }], 'wrong.pptx');
  assert.equal(wrong.result.isError, true);
  assert.match(wrong.text, /Change 1 \(replace_words\): nothing on slide 1 reads "North"/);
  assert.equal(wrong.written, null);
});

test('all or nothing: one change that finds nothing means no file, and the answer names it', async () => {
  const ctx = setup();
  const { result, text, written } = await change(ctx, 'change_document', 'corpus-public/docx/letter.docx', [
    { do: 'replace_words', find: 'the', with: 'THE' },
    { do: 'replace_words', find: 'Quixotic zebra words', with: 'x' },
  ]);
  assert.equal(result.isError, true);
  assert.match(text, /Change 2 \(replace_words\): nothing in the document reads "Quixotic zebra words"/);
  assert.equal(written, null);
  // The log says which change, without the words looked for.
  const last = readLog(ctx.dir).at(-1);
  assert.equal(last.ok, false);
  assert.equal(last.error, 'Change 2 (replace_words) could not be made.');
  assert.ok(!JSON.stringify(readLog(ctx.dir)).includes('zebra'));
});

test('refused with the reason, and no file: password, signature, final, locked, macros, size', async () => {
  const ctx = setup();
  const letter = sample('corpus-public/docx/letter.docx');
  const change1 = [{ do: 'replace_words', find: 'the', with: 'x' }];
  const refused = async (tool, name, bytes, why, changes = change1) => {
    ctx.put(name, bytes);
    const to = 'no' + path.extname(name).replace(/m$/, 'x');
    const r = await ctx.tools.call(tool, { path: name, to, changes });
    assert.equal(r.isError, true, name);
    assert.match(textOf(r), why, name);
    assert.ok(!fs.existsSync(path.join(ctx.work, to)), name);
  };
  await refused('change_document', 'secret.docx', sample('fixtures/encrypted.docx'), /has a password/);
  await refused('change_document', 'signed.docx', altered(letter, '_xmlsignatures/origin.sigs', () => 'x'), /is signed/);
  await refused('change_document', 'final.docx', altered(letter, 'docProps/custom.xml', () => '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="_MarkAsFinal"><vt:bool>true</vt:bool></property></Properties>'), /marked as final/);
  await refused('change_document', 'locked.docx', withSetting(letter, '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'), /locked for editing/);
  await refused('change_document', 'write.docx', withSetting(letter, '<w:writeProtection w:hash="AAAA" w:salt="BBBB"/>'), /locked for editing/);
  await refused('change_document', 'macros.docm', letter, /holds macros/);
  await refused('change_document', 'renamed.docx', altered(letter, 'word/vbaProject.bin', () => 'x'), /holds macros/);
  await refused('change_document', 'big.docx', Buffer.alloc(CHANGE_MAX_BYTES + 1), /larger than 50 MB/);
  await refused('change_document', 'broken.docx', Buffer.from('not a document'), /can be read/);
  const cell = [{ do: 'add_sheet', name: 'x' }];
  const budget = sample('corpus-public/xlsx/budget.xlsx');
  await refused('change_workbook', 'shared.xlsx', altered(budget, 'xl/workbook.xml', (s) => s.replace(/<workbookPr\b|<bookViews\b|<sheets\b/, (m) => '<fileSharing userName="a" reservationPassword="ABCD"/>' + m)), /locked for editing/, cell);
  await refused('change_workbook', 'macros.xlsm', budget, /holds macros/, cell);
  const pitch = sample('corpus-public/pptx/agenda.pptx');
  await refused('change_presentation', 'locked.pptx', altered(pitch, 'ppt/presentation.xml', (s) => s.replace('</p:presentation>', '<p:modifyVerifier hashData="AAAA" saltData="BBBB"/></p:presentation>')), /locked for editing/);
  await refused('change_presentation', 'macros.pptm', pitch, /holds macros/);
});

test('the folders and the names: the source read, the new file made only where new files may be, and never over one', async () => {
  const ctx = setup();
  const letter = sample('corpus-public/docx/letter.docx');
  const changes = [{ do: 'replace_words', find: 'the', with: 'x' }];
  const held = ctx.put('letter.docx', letter, ctx.read);
  const call = (args) => ctx.tools.call('change_document', { changes, ...args });

  const inRead = await call({ path: held, to: path.join(ctx.read, 'copy.docx') });
  assert.equal(inRead.isError, true);
  assert.match(textOf(inRead), /Read/);
  assert.ok(!fs.existsSync(path.join(ctx.read, 'copy.docx')));

  const outside = path.join(ctx.dir, 'outside.docx');
  fs.writeFileSync(outside, letter);
  assert.match(textOf(await call({ path: outside, to: 'a.docx' })), /outside them/);
  assert.match(textOf(await call({ path: held, to: path.join(ctx.dir, 'a.docx') })), /outside them/);
  assert.match(textOf(await call({ path: held, to: 'a.pptx' })), /must end in \.docx/);

  ctx.put('there.docx', 'mine');
  assert.match(textOf(await call({ path: held, to: 'there.docx' })), /already exists, and the AI tools never overwrite/);
  assert.equal(ctx.get('there.docx').toString(), 'mine');
  // The original is not written over by giving its own name.
  const own = ctx.put('own.docx', letter);
  assert.match(textOf(await call({ path: own, to: 'own.docx' })), /already exists/);
  assert.ok(ctx.get('own.docx').equals(letter));

  // A file that appears between the look and the write is left as it is.
  const open = fs.openSync;
  const late = path.join(ctx.work, 'late.docx');
  fs.openSync = (file, flags, ...rest) => {
    if (file === late && flags === 'wx') fs.writeFileSync(late, 'someone else');
    return open(file, flags, ...rest);
  };
  let raced;
  try {
    raced = await call({ path: held, to: 'late.docx' });
  } finally {
    fs.openSync = open;
  }
  assert.equal(raced.isError, true);
  assert.match(textOf(raced), /appeared meanwhile/);
  assert.equal(fs.readFileSync(late, 'utf8'), 'someone else');

  const ok = await call({ path: held, to: 'fine.docx' });
  assert.equal(ok.isError, undefined, textOf(ok));
});
