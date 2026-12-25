// An array formula that cannot be worked out here shows the answers the file
// stored, in every cell it fills, and none of those cells takes words that
// would be gone when the workbook is opened again.
//
// Such a formula uses a function this program does not know, reads another
// workbook, or is written in a form it cannot read. Its stored answers were
// kept in the file and shown in its first cell only: the other cells looked
// empty, a sum over them was short, and words typed in one were saved into
// the file and then taken for an answer of the formula, so they were lost.
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

const PART = 'xl/worksheets/sheet1.xml';
const META = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
  + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
  + '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes>'
  + '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
  + '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

/** A1:A5 are 1 to 5, C1 sums B1:B3, and B1 fills B1:B3 with 10, 20, 30, as the file stored them. */
function book({ dynamic = true, formula = '_xlfn.NOTYETKNOWN(A2)', stored = ['<v>10</v>', '<v>20</v>', '<v>30</v>'], types = [] } = {}) {
  const wb = Workbook.open(buildXlsx({ sheets: [{ name: 'Data', rows: [[1, '', '']] }] }));
  let rows = '';
  for (let i = 1; i <= 5; i++) {
    const b = i > 3 ? '' : '<c r="B' + i + '"' + (types[i - 1] ? ' t="' + types[i - 1] + '"' : '') + (i === 1 && dynamic ? ' cm="1"' : '') + '>'
      + (i === 1 ? '<f t="array" ref="B1:B3">' + formula + '</f>' : '') + stored[i - 1] + '</c>';
    rows += '<row r="' + i + '"><c r="A' + i + '"><v>' + i + '</v></c>' + b + (i === 1 ? '<c r="C1"><f>SUM(B1:B3)</f><v>60</v></c>' : '') + '</row>';
  }
  wb.pkg.write_(PART, wb.pkg.text(PART).replace(/<sheetData>[\s\S]*<\/sheetData>/, () => '<sheetData>' + rows + '</sheetData>'));
  if (dynamic) {
    wb.pkg.addPart('xl/metadata.xml', Buffer.from(META, 'utf8'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml');
    wb.pkg.addRelationshipTo(wb.mainPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', 'metadata.xml');
  }
  return wb.pkg.write();
}
const open = (bytes) => SheetView.open(Buffer.from(bytes));
const cellOf = (bytes, ref) => new RegExp('<c r="' + ref + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)').exec(Workbook.open(Buffer.from(bytes)).pkg.text(PART))?.[0] ?? null;
const col = (view, c = 1, rows = 5) => Array.from({ length: rows }, (_, r) => view.displayValue(r, c)?.text ?? '').join(',').replace(/,+$/, '');
const REFUSED = /You cannot change part of an array \(B1:B3\)/;

const KINDS = [
  ['a function not known here', { formula: '_xlfn.NOTYETKNOWN(A2)' }],
  ['another workbook', { formula: '[1]Prices!$A$1:$A$3' }],
  ['a form that cannot be read', { formula: 'A1:A3 ~~ 2' }],
];
for (const dynamic of [true, false]) {
  for (const [why, how] of KINDS) {
    const name = why + (dynamic ? ', one that grows' : ', over a fixed block');
    const make = () => book({ dynamic, ...how });

    test(name + ': every cell shows the stored answer, a sum reads them, and a save keeps them', () => {
      const bytes = make();
      let view = open(bytes);
      for (let turn = 0; turn < 2; turn++) {
        assert.equal(col(view), '10,20,30');
        view.setCell(0, 0, 7 + turn);
        assert.equal(col(view), '10,20,30', 'after a change it reads');
        assert.equal(view.displayValue(0, 2).text, '60', 'the sum');
        view.setCell(4, 2, '=SUM(B1:B3)+' + turn);
        assert.equal(view.displayValue(4, 2).text, String(60 + turn), 'a sum entered now');
        const saved = view.save();
        for (const cell of ['B1', 'B2', 'B3']) assert.equal(cellOf(saved, cell), cellOf(bytes, cell));
        view = open(saved);
      }
    });

    test(name + ': words are not taken into part of it, however they are put there', () => {
      const bytes = make();
      const view = open(bytes);
      const ways = {
        typed: () => view.setCell(1, 1, 'words'),
        'the edit box': () => { view.selection.collapseTo(1, 1); view.updateDraft('words'); view.commitEdit(); },
        'words with a look': () => { view.selection.collapseTo(1, 1); view.updateDraft('words'); view.commitEdit({ runs: [{ text: 'words', bold: true }] }); },
        pasted: () => { view.selection.collapseTo(2, 1); view.pasteText('one\ntwo'); },
        cleared: () => { view.selection.collapseTo(1, 1); view.clearSelection(); },
        filled: () => { view.selection.collapseTo(1, 0); view.selection.extendTo(2, 0); view.fill({ top: 1, left: 0, bottom: 2, right: 1 }); },
      };
      for (const [way, act] of Object.entries(ways)) {
        assert.throws(act, REFUSED, way);
        assert.equal(col(view), '10,20,30', way);
      }
      assert.equal(view.isDirty, false, 'nothing was changed');
    });

    test(name + ': cleared whole it goes, undo brings it back, and both last through a save', () => {
      const bytes = make();
      for (const between of [false, true]) {
        const view = open(bytes);
        view.selection.collapseTo(0, 1);
        view.selection.extendTo(2, 1);
        view.clearSelection();
        assert.equal(col(view), '');
        assert.equal(view.displayValue(0, 2).text, '0');
        if (between) assert.equal(col(open(view.save())), '', 'cleared in the file too');
        view.undo();
        assert.equal(col(view), '10,20,30');
        assert.equal(view.displayValue(0, 2).text, '60');
        assert.throws(() => view.setCell(1, 1, 'words'), REFUSED);
        const saved = view.save();
        assert.match(cellOf(saved, 'B1'), dynamic ? / cm="1"/ : /^<c r="B1"(?![^>]* cm=)/);
        assert.match(cellOf(saved, 'B1'), /<f t="array" ref="B1:B3">/);
        const again = open(saved);
        assert.equal(col(again), '10,20,30');
        assert.throws(() => again.setCell(1, 1, 'words'), REFUSED);
        view.redo();
        assert.equal(col(open(view.save())), '');
      }
    });
  }
}

test('the first cell of one that grows can be typed over: the array goes, and undo brings it back', () => {
  const view = open(book());
  view.setCell(0, 1, 'words');
  assert.equal(col(view), 'words');
  assert.equal(col(open(view.save())), 'words');
  view.setCell(1, 1, 'more');
  assert.equal(col(open(view.save())), 'words,more');
  view.undo();
  view.undo();
  assert.equal(col(view), '10,20,30');
  assert.equal(col(open(view.save())), '10,20,30');
});

test('words, a yes and an error stored in the cells are shown as they are, and come back as they were', () => {
  const bytes = book({ stored: ['<v>one</v>', '<v>1</v>', '<v>#DIV/0!</v>'], types: ['str', 'b', 'e'] });
  const view = open(bytes);
  assert.equal(col(view), 'one,TRUE,#DIV/0!');
  view.setCell(4, 2, '=COUNTIF(B1:B3,"one")');
  assert.equal(view.displayValue(4, 2).text, '1');
  view.setCell(4, 2, '=ISERROR(B3)');
  assert.equal(view.displayValue(4, 2).text, 'TRUE');
  view.selection.collapseTo(0, 1);
  view.selection.extendTo(2, 1);
  view.clearSelection();
  view.save();
  view.undo();
  const saved = view.save();
  assert.equal(col(open(saved)), 'one,TRUE,#DIV/0!');
});

test('a look put on one of its cells is not a change to the array', () => {
  const view = open(book());
  view.selection.collapseTo(1, 1);
  view.setFormat({ bold: true });
  view.selection.collapseTo(0, 0);
  view.selection.extendTo(2, 0);
  view.setFormat({ italic: true });
  view.fill({ top: 0, left: 0, bottom: 2, right: 1 }, { mode: 'formats' });
  const again = open(view.save());
  assert.equal(again.styleFor(1, 1).font.italic, true);
  assert.equal(col(again), '10,20,30');
});

test('rows put in above it and taken out again keep it', () => {
  const view = open(book());
  view.insertRows(0, 2);
  assert.equal(col(view, 1, 7), ',,10,20,30');
  assert.equal(col(open(view.save()), 1, 7), ',,10,20,30');
  view.undo();
  assert.equal(col(view), '10,20,30');
  assert.equal(col(open(view.save())), '10,20,30');
});

test('words still open in one of its cells are seen in the recovery copy', () => {
  for (const dynamic of [true, false]) {
    const copy = open(book({ dynamic })).putEntry({ sheet: 'Data', row: 1, col: 1, text: 'Half a wor' }).save();
    assert.equal(col(open(copy)), '10,Half a wor,30');
  }
});

test('a fill over all of its cells takes its place, for good, and undo brings it back', () => {
  const view = open(book());
  view.selection.collapseTo(0, 0);
  view.selection.extendTo(2, 0);
  view.fill({ top: 0, left: 0, bottom: 2, right: 1 });
  const filled = col(view);
  assert.notEqual(filled, '10,20,30');
  assert.equal(filled.split(',').length, 3);
  assert.equal(col(open(view.save())), filled);
  view.undo();
  assert.equal(col(view), '10,20,30');
  assert.equal(col(open(view.save())), '10,20,30');
});

test('looks alone, pasted on part of it with Paste Special, are not a change to the array', () => {
  for (const dynamic of [true, false]) {
    const view = open(book({ dynamic }));
    view.selection.collapseTo(4, 0);
    view.setFormat({ bold: true });
    view.markClipboard();
    view.selection.collapseTo(1, 1);
    view.pasteSpecial({ what: 'formats' });
    assert.equal(view.styleFor(1, 1).font.bold, true);
    assert.throws(() => view.pasteSpecial({ what: 'values' }), REFUSED);
    assert.equal(col(open(view.save())), '10,20,30');
  }
});

// A function that takes one value answers for the first of a list only. An
// array formula that hands it one has several answers in the file, and a save
// used to write that one, or nothing, over the rest.
const LISTS = [
  ['LEN', 'LEN(A1:A3)'], ['MATCH inside IFERROR', 'IFERROR(MATCH(A1:A3,A1:A5,0),0)'], ['the second place of ROUND', 'ROUND(2.345,A1:A3)'],
  ['VLOOKUP under an operator', 'VLOOKUP(A1:A3,A1:A5,1,FALSE)*10'], ['SMALL with its places', 'SMALL(A1:A5,ROW(1:3))'], ['EDATE', 'EDATE(A1:A3,1)'],
  ['ROW of a range', 'ROW(A1:A3)*10'], ['ROW of a reference worked out', 'ROW(INDIRECT("1:3"))'],
  ['a list written out', 'LEN({"a";"bb";"ccc"})'], ['a list worked out', 'ABS(A1:A3-9)'], ['inside SUMPRODUCT', 'A1:A3+SUMPRODUCT(LEN(A1:A3))'],
  ['a name given by LET', '_xlfn.LET(_xlpm.x,A1:A3,LEN(_xlpm.x))'], ['CHOOSE', 'CHOOSE(A1:A3,7,8,9)'], ['INDEX', 'INDEX(A1:A5,A1:A3)'],
];
for (const dynamic of [true, false]) {
  for (const [why, formula] of LISTS) {
    test('a list given to a function that takes one value, ' + why + (dynamic ? ', one that grows' : ', over a fixed block') + ': the stored answers stay', () => {
      const bytes = book({ dynamic, formula });
      let view = open(bytes);
      for (let turn = 0; turn < 2; turn++) {
        assert.equal(col(view), '10,20,30');
        view.setCell(4, 0, 50 + turn);
        assert.equal(col(view), '10,20,30', 'after a change');
        assert.equal(view.displayValue(0, 2).text, '60', 'the sum');
        const saved = view.save();
        for (const cell of ['B1', 'B2', 'B3']) assert.equal(cellOf(saved, cell), cellOf(bytes, cell));
        view = open(saved);
      }
    });
  }

  for (const [formula, first, then] of [
    ['A1:A3*2', '2,4,6', '14,4,6'], ['IF(A1:A3>1,A1:A3,0)', '0,2,3', '7,2,3'], ['COUNTIF(A1:A5,A1:A3)', '1,1,1', '1,1,1'], ['SUM(A1:A5)+A1:A3', '16,17,18', '28,23,24'],
    ['_xlfn.XMATCH(A1:A3,A1:A5)', '1,2,3', '1,2,3'], ['IFERROR(6/(A1:A3-2),0)', '-6,0,6', '1.2,0,6'], ['TRANSPOSE(TRANSPOSE(A1:A3))', '1,2,3', '7,2,3'],
    ['A1:A3*COLUMN(A1:A3)', '1,2,3', '7,2,3'],
  ]) {
    test(formula + (dynamic ? ', one that grows' : ', over a fixed block') + ' is worked out afresh, not held', () => {
      const view = open(book({ dynamic, formula }));
      view.setCell(0, 0, 7);
      assert.equal(col(view), then);
      view.setCell(0, 0, 1);
      assert.equal(col(view), first);
      const again = open(view.save());
      assert.equal(col(again), first);
    });
  }
}

test('IFERROR and IFNA over a list change the errors in it and nothing else', () => {
  const view = open(buildXlsx({ sheets: [{ name: 'Data', rows: [[1, 8], [0, 9], ['x', 10]] }] }));
  const at = (formula, c = 3) => { view.setCell(0, c, formula); const got = [0, 1, 2].map((r) => view.displayValue(r, c)?.text ?? ''); view.setCell(0, c, ''); return got.join(','); };
  assert.equal(at('=IFERROR(1/A1:A3,"none")'), '1,none,none');
  assert.equal(at('=IFERROR(1/A1:A3,B1:B3)'), '1,9,10');
  assert.equal(at('=IFERROR(1/A1:A3,B1:B2)'), '1,9,#N/A');
  assert.equal(at('=IFERROR(A1:A3,"none")'), '1,0,x');
  assert.equal(at('=IFNA(IF(A1:A3=0,NA(),1/A1:A3),"none")'), '1,none,#VALUE!');
  assert.equal(at('=SUM(IFERROR(1/A1:A3,5))'), '11,,');
});
