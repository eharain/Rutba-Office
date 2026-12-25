// A formula that fills cells still fills them after the workbook is saved and
// opened again.
//
// Excel tells two arrays apart by the cell's `cm`: one that points at the
// workbook's dynamic-array metadata fills as many cells as its answer needs,
// and one without is an array somebody entered over a fixed block with
// Ctrl+Shift+Enter. Every array read from a file was taken for the second
// kind, so after a reopen the answer stopped growing and shrinking, and the
// cells it filled refused to be typed in.
//
// The workbooks "as Excel writes them" below are built here, from the XML
// Excel writes: the results are stored in every filled cell too, with no
// formula beside them.
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

const PART = 'xl/worksheets/sheet1.xml';
const XDA = 'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"';
const metadata = (types, future, cells) => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
  + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' + XDA + '>'
  + '<metadataTypes count="' + types.length + '">' + types.map((n) => '<metadataType name="' + n + '" minSupportedVersion="120000" cellMeta="1"/>').join('') + '</metadataTypes>'
  + future + cells + '</metadata>';
const about = (dynamic) => '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="' + dynamic + '" fCollapsed="0"/></ext></extLst></bk></futureMetadata>';
const PICTURES = '<futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" i="0"/></ext></extLst></bk></futureMetadata>';
const marks = (...types) => '<cellMetadata count="' + types.length + '">' + types.map((t) => '<bk><rc t="' + t + '" v="0"/></bk>').join('') + '</cellMetadata>';
const DYNAMIC = metadata(['XLDAPR'], about(1), marks(1));

/** A1 is 7, A2 the count, and B1 fills B1:B<count> with 1, 2, 3 … as Excel stores it. */
function excel({ n = 2, attrs = ' cm="1"', meta = DYNAMIC, formula = '_xlfn.SEQUENCE(A2)', filled = (i) => '<v>' + i + '</v>' } = {}) {
  const wb = Workbook.open(buildXlsx({ sheets: [{ name: 'Data', rows: [['x', ''], [n, '']] }] }));
  let rows = '';
  for (let i = 1; i <= Math.max(2, n); i++) {
    rows += '<row r="' + i + '">' + (i === 1 ? '<c r="A1"><v>7</v></c><c r="B1"' + attrs + '><f t="array" ref="B1:B' + n + '">' + formula + '</f><v>1</v></c>'
      : (i === 2 ? '<c r="A2"><v>' + n + '</v></c>' : '') + (i <= n ? '<c r="B' + i + '">' + filled(i) + '</c>' : '')) + '</row>';
  }
  wb.pkg.write_(PART, wb.pkg.text(PART).replace(/<sheetData>[\s\S]*<\/sheetData>/, () => '<sheetData>' + rows + '</sheetData>'));
  if (meta) {
    wb.pkg.addPart('xl/metadata.xml', Buffer.from(meta, 'utf8'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml');
    wb.pkg.addRelationshipTo(wb.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', 'metadata.xml');
  }
  return wb.pkg.write();
}
/** The same sheet, made here. */
function ours(n = 2) {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'Data', rows: [[7, ''], [n, '']] }] }));
  view.setCell(0, 1, '=SEQUENCE(A2)');
  return view.save();
}
const open = (bytes) => SheetView.open(Buffer.from(bytes));
const xmlOf = (bytes, part = PART) => Workbook.open(Buffer.from(bytes)).pkg.text(part);
const cellOf = (bytes, ref) => new RegExp('<c r="' + ref + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)').exec(xmlOf(bytes))?.[0] ?? null;
const col = (view, c = 1, rows = 6) => Array.from({ length: rows }, (_, r) => view.displayValue(r, c)?.text ?? '').join(',').replace(/,+$/, '');

for (const [name, book] of [['a workbook of ours', ours], ['a workbook as Excel writes it', (n) => excel({ n })]]) {
  test(name + ': the formula grows, shrinks and grows again, each time after a save and a reopen', () => {
    let view = open(book(3));
    assert.equal(col(view), '1,2,3');
    for (const [n, shown] of [[5, '1,2,3,4,5'], [2, '1,2'], [1, '1'], [4, '1,2,3,4']]) {
      view.setCell(1, 0, n);
      assert.equal(col(view), shown, 'with ' + n);
      const bytes = view.save();
      assert.match(cellOf(bytes, 'B1'), new RegExp('cm="1"[^>]*><f t="array" ref="B1' + (n > 1 ? ':B' + n : '') + '">'));
      view = open(bytes);
      assert.equal(col(view), shown, 'opened again with ' + n);
      assert.equal(view.editValue(3, 1), '', 'nothing it filled became a typed number');
    }
  });

  test(name + ': words typed in the way are kept, and the formula fills again once they go', () => {
    let view = open(book(4));
    view.setCell(2, 1, 'words');
    assert.equal(col(view), '#SPILL!,,words');
    view = open(view.save());
    assert.equal(col(view), '#SPILL!,,words');
    view.setCell(2, 1, '');
    assert.equal(col(view), '1,2,3,4');
    assert.equal(col(open(view.save())), '1,2,3,4');
  });

  test(name + ': the formula replaced or cleared takes what it filled with it, and undo brings it back', () => {
    for (const words of ['5', '']) {
      const view = open(book(4));
      view.setCell(0, 1, words);
      const bytes = view.save();
      assert.equal(col(open(bytes)), words, 'nothing left behind');
      view.undo();
      assert.equal(col(view), '1,2,3,4');
      assert.equal(col(open(view.save())), '1,2,3,4');
    }
  });

  test(name + ': rows put in and taken out through what it filled', () => {
    const view = open(book(4));
    view.insertRows(2, 1);
    assert.equal(col(view), '1,2,3,4', 'filled across the new row');
    assert.equal(col(open(view.save())), '1,2,3,4');
    view.deleteRows(2, 2);
    assert.equal(col(view), '1,2,3,4');
    view.undo();
    view.undo();
    assert.equal(col(view), '1,2,3,4');
    view.setCell(5, 0, 'end');
    view.deleteRows(0, 1);
    assert.equal(col(view), '', 'the formula went with its row, and its answers with it');
    assert.equal(col(open(view.save())), '');
    view.undo();
    assert.equal(col(view), '1,2,3,4');
  });

  test(name + ': words typed in the way stay when a row is put in somewhere else', () => {
    const view = open(book(4));
    view.setCell(2, 1, 'words');
    view.insertRows(5, 1);
    assert.equal(col(view), '#SPILL!,,words');
    assert.equal(col(open(view.save())), '#SPILL!,,words');
    view.undo();
    assert.equal(col(view), '#SPILL!,,words');
    view.undo();
    assert.equal(col(view), '1,2,3,4');
  });

  test(name + ': a recovery copy holds the change and does not count as a save', () => {
    const view = open(book(2));
    view.setCell(1, 0, 4);
    const copy = view.serialize();
    assert.equal(view.isDirty, true);
    assert.equal(col(open(copy)), '1,2,3,4');
    view.setCell(1, 0, 3);
    assert.equal(col(open(view.serialize())), '1,2,3');
    assert.equal(col(open(view.save())), '1,2,3');
  });
}

test('saved with nothing changed, the cells stay as Excel wrote them', () => {
  const words = excel({ n: 3, formula: 'IF({1;2;3}&gt;0,{&quot;a&quot;;&quot;b&quot;;&quot;c&quot;})', filled: (i) => '<v>' + i + '</v>' });
  assert.equal(col(open(words)), 'a,b,c');
  const bytes = excel({ n: 4 });
  const sheet = (b) => /<sheetData>[\s\S]*<\/sheetData>/.exec(xmlOf(b))[0];
  assert.equal(sheet(open(bytes).save()), sheet(bytes));
});

test('what Excel stored in the filled cells follows the answer: its value, its type, and its look when it goes', () => {
  const bytes = excel({ n: 3, formula: '_xlfn.SEQUENCE(A2,1,A1)', filled: (i) => '<v>' + (i + 6) + '</v>' });
  const view = open(bytes);
  view.setCell(0, 0, 20);
  assert.equal(cellOf(view.save(), 'B2'), '<c r="B2"><v>21</v></c>');
  view.setCell(1, 0, 2);
  assert.equal(cellOf(view.save(), 'B3'), '<c r="B3"/>');
});

test('an array entered over a fixed block stays fixed', () => {
  const other = metadata(['XLRICHVALUE'], PICTURES, marks(1));
  const both = metadata(['XLRICHVALUE', 'XLDAPR'], PICTURES + about(1), marks(1, 2));
  for (const [why, book] of [
    ['no cm', { attrs: '', meta: null }],
    ['no cm, in a workbook that has dynamic arrays', { attrs: '' }],
    ['cm="0" is none', { attrs: ' cm="0"' }],
    ['cm with no metadata', { meta: null }],
    ['cm about something else', { meta: other }],
    ['cm about something else, beside a dynamic one', { meta: both }],
    ['cm past the end', { attrs: ' cm="9"' }],
    ['metadata that says it is not dynamic', { meta: metadata(['XLDAPR'], about(0), marks(1)) }],
  ]) {
    let view = open(excel(book));
    for (let turn = 0; turn < 2; turn++) {
      view.setCell(1, 0, 4 + turn);
      assert.equal(col(view), '1,2', why);
      assert.throws(() => view.setCell(1, 1, 'z'), /part of an array \(B1:B2\)/, why);
      const bytes = view.save();
      assert.match(cellOf(bytes, 'B1'), /<f t="array" ref="B1:B2">/, why);
      view = open(bytes);
    }
    view.setCell(0, 1, '');
    assert.equal(col(open(view.save())), '', why + ': cleared, it leaves nothing behind');
  }
});

test('the mark is read whatever else the cell carries, and whichever entry it is', () => {
  const both = metadata(['XLRICHVALUE', 'XLDAPR'], PICTURES + about(1), marks(1, 2));
  for (const book of [{ attrs: ' s="0" cm="1"' }, { attrs: ' cm="1" vm="0"' }, { attrs: " cm='1'" }, { attrs: ' cm="2"', meta: both }]) {
    const view = open(excel(book));
    view.setCell(1, 0, 4);
    const again = open(view.save());
    assert.equal(col(again), '1,2,3,4', JSON.stringify(book.attrs));
    again.setCell(1, 0, 3);
    assert.equal(col(open(again.save())), '1,2,3');
  }
});

test('in a workbook whose metadata is about pictures, a formula that fills is still marked as one', () => {
  const wb = Workbook.open(excel({ attrs: '', meta: metadata(['XLRICHVALUE'], PICTURES, '').replace('</metadata>', () => '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>') }));
  const view = open(wb.pkg.write());
  view.setCell(0, 3, '=SEQUENCE(A2)');
  const bytes = view.save();
  const meta = xmlOf(bytes, 'xl/metadata.xml');
  assert.match(meta, /<metadataTypes count="2"><metadataType name="XLRICHVALUE"[^>]*\/><metadataType name="XLDAPR"/, 'what was there keeps its number');
  assert.match(meta, /name="XLRICHVALUE"[\s\S]*<\/futureMetadata><futureMetadata name="XLDAPR"[\s\S]*<\/futureMetadata><cellMetadata count="1"><bk><rc t="2" v="0"\/><\/bk><\/cellMetadata><valueMetadata count="1"><bk><rc t="1" v="0"\/><\/bk><\/valueMetadata><\/metadata>$/);
  const again = open(bytes);
  again.setCell(1, 0, 5);
  assert.equal(col(again, 3), '1,2,3,4,5');
  assert.equal(col(again), '1,2', 'the fixed one beside it stays fixed');
});

test('a formula that cannot be worked out here keeps its words, its block and its answers', () => {
  const bytes = excel({ n: 3, formula: '_xlfn.NOTYETKNOWN(A2)' });
  const view = open(bytes);
  assert.equal(col(view, 1, 1), '1');
  view.setCell(0, 0, 8);
  const saved = view.save();
  for (const cell of ['B1', 'B2', 'B3']) assert.equal(cellOf(saved, cell), cellOf(bytes, cell));
  assert.equal(cellOf(open(saved).save(), 'B3'), cellOf(bytes, 'B3'));
});

test('calculation by hand: a waiting change waits in the recovery copy, and is worked out by a save', () => {
  const view = open(excel({ n: 2 }));
  view.setCalcMode('manual');
  view.setCell(1, 0, 4);
  assert.equal(col(view), '1,2');
  assert.match(cellOf(view.serialize(), 'B1'), /ref="B1:B2"/);
  assert.equal(col(view), '1,2', 'still waiting');
  const bytes = view.save();
  assert.match(cellOf(bytes, 'B1'), /ref="B1:B4"/);
  assert.equal(col(open(bytes)), '1,2,3,4');
});

test('a formula that fills twenty thousand cells is saved without holding the window', () => {
  const view = open(excel({ n: 20000 }));
  view.setCell(1, 0, 10000);
  const from = process.cpuUsage();
  const bytes = view.save();
  const used = process.cpuUsage(from);
  assert.ok((used.user + used.system) / 1000 < 3000, Math.round((used.user + used.system) / 1000) + ' ms');
  const again = open(bytes);
  assert.equal(again.displayValue(9999, 1).text, '10000');
  assert.equal(again.editValue(10000, 1), '');
});
