// An argument left empty: IF(A1>1,,5), SUM(A1,,A2), ROUND(A1/3,).
//
// No form of it could be read, so a workbook with one kept the file's old
// number when the cells it reads changed, and one typed here was refused.
import test from 'node:test';
import assert from 'node:assert/strict';
import { Spreadsheet, FormulaStepper, FUNCTIONS, parse } from '@rutba/formula';
import { tableNames } from '../packages/formula/src/empty-arguments.js';
import { SheetView } from '@rutba/sheet-view';
import { Workbook } from '@rutba/ooxml';
import { buildXlsx } from '@rutba/ooxml/build';

const PART = 'xl/worksheets/sheet1.xml';
const plain = (v) => v?.type ?? v;

/** A1 is 7, A2 is 8, B1:B9 are empty; the formula stands in D1. */
function worked(formula) {
  const ss = new Spreadsheet();
  ss.setByRef('Data', 'A1', 7);
  ss.setByRef('Data', 'A2', 8);
  ss.setByRef('Data', 'D1', '=' + formula);
  ss.recalculate();
  return plain(ss.getByRef('Data', 'D1'));
}

const ANSWERS = [
  // 0 where a number is asked for.
  ['ROUND(A1/3,)', 2], ['ROUND(,2)', 0], ['TRUNC(7.8,)', 7], ['PMT(0.1,3,100,,1)', -36.55589123867066], ['DATE(2020,,1)', 43800],
  ['RANK(7,A1:A2,)', 2], ['SUM(INDEX(A1:A2,,1))', 15],
  // An answer left empty is 0; one not written at all is FALSE.
  ['IF(A1>1,,5)', 0], ['IF(A1>9,5,)', 0], ['IF(A1>9,5)', false], ['IF(,1,2)', 2], ['SUM(IF({1,0},,5))', 5],
  ['IFERROR(1/0,)', 0], ['IFNA(NA(),)', 0], ['CHOOSE(2,1,,3)', 0],
  // Empty text where words are asked for.
  ['SUBSTITUTE("aba","a",)', 'b'], ['CONCAT("a",,"b")', 'ab'], ['LEFT("abc",)', ''],
  // FALSE where a yes or no is: the exact value, and R1C1.
  ['VLOOKUP(7,A1:A2,1,)', 7], ['VLOOKUP(9,A1:A2,1,)', '#N/A'], ['VLOOKUP(9,A1:A2,1)', 8], ['HLOOKUP(9,A1:B2,2,)', '#N/A'],
  ['MATCH(7,A1:A2,)', 1], ['MATCH(9,A1:A2,)', '#N/A'], ['MATCH(9,A1:A2)', 2], ['INDIRECT("R2C1",)', 8],
  // Counted as a 0 or a FALSE of its own, which an empty cell is not.
  ['SUM(A1,,A2)', 15], ['SUM(,)', 0], ['COUNT(1,,2)', 3], ['COUNT(1,B9,2)', 2], ['COUNTA(1,,2)', 3], ['AVERAGE(1,,2)', 1],
  ['MIN(5,)', 0], ['MIN(5,B9)', 5], ['MAX(-5,)', 0], ['AND(TRUE,)', false], ['OR(FALSE,)', false], ['XOR(TRUE,)', true],
  // The same as nothing written there.
  ['XLOOKUP(7,A1:A2,A1:A2,,0)', 7], ['XLOOKUP(9,A1:A2,A1:A2,,0)', '#N/A'], ['XLOOKUP(9,A1:A2,A1:A2,,-1)', 8], ['XMATCH(8,A1:A2,,-1)', 2],
  ['OFFSET(A1,1,,1,1)', 8], ['SUM(OFFSET(A1:A2,,,,1))', 15], ['SUM(OFFSET(A1:A2,,,1,))', 7],
  ['SUM(SEQUENCE(2,,A1))', 15], ['SUM(SEQUENCE(,3))', 6], ['TEXTJOIN(",",,A1:A4)', '7,8'], ['TEXTJOIN(",",FALSE,A1:A4)', '7,8,,'],
  ['INDEX(SORT(A1:A2,,-1),1)', 8], ['SUM(TAKE(A1:B2,,1))', 15], ['TEXTJOIN("+",,TEXTSPLIT("a;b",,";"))', 'a+b'],
];
for (const [formula, answer] of ANSWERS) {
  test('=' + formula + ' is ' + JSON.stringify(answer), () => {
    const got = worked(formula);
    if (typeof answer === 'number') assert.ok(Math.abs(got - answer) < 1e-9, String(got));
    else assert.equal(got, answer);
  });
}

test('a list in braces, brackets with nothing in them and a call left open are refused as before', () => {
  for (const f of ['SUM({1,,2})', '(,)', '(A1,)', 'SUM(A1,', 'SUM(,', '+(,A1)']) assert.throws(() => parse('=' + f), undefined, f);
  assert.equal(worked('ROUND(PI(),)'), 3, 'and a call with nothing at all has no argument');
});

/** D1 holds `formula` and the answer 99 that the file stored. */
function book(formula) {
  const wb = Workbook.open(buildXlsx({ sheets: [{ name: 'Data', rows: [['']] }] }));
  wb.pkg.write_(PART, wb.pkg.text(PART).replace(/<sheetData>[\s\S]*<\/sheetData>/, () => '<sheetData><row r="1"><c r="A1"><v>7</v></c>'
    + '<c r="D1"><f>' + formula.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + '</f><v>99</v></c></row><row r="2"><c r="A2"><v>8</v></c></row></sheetData>'));
  return wb.pkg.write();
}
const stored = (bytes) => /<c r="D1"[^>]*>[\s\S]*?<\/c>/.exec(Workbook.open(Buffer.from(bytes)).pkg.text(PART))[0];

test('one in a file is worked out again when a cell it reads changes, and is saved as it was written', () => {
  for (const [formula, before, after] of [
    ['SUM(A1,,A2)', 15, 18], ['IF(A1&gt;9,,5)', 5, 0], ['ROUND(A1/3,)', 2, 3], ['IF(A1&gt;9,5,)', 0, 5], ['SUBSTITUTE(A1,1,)', 7, 0], ['MATCH(10,A1:A2,)', '#N/A', 1],
  ]) {
    const text = formula.replaceAll('&gt;', '>');
    let view = SheetView.open(book(text));
    view.setCell(0, 0, 10);
    assert.equal(view.displayValue(0, 3).text, String(after), text);
    const saved = view.save();
    assert.match(stored(saved), new RegExp('<f>' + formula.replace(/[()]/g, '\\$&') + '</f><v>' + after + '</v>'), text);
    view = SheetView.open(Buffer.from(saved));
    view.setCell(0, 0, 7);
    assert.equal(view.displayValue(0, 3).text, String(before), text + ', opened again');
  }
});

test('one typed here is taken, and saved as it was typed', () => {
  const view = SheetView.open(book('A1'));
  view.setCell(0, 3, '=IF(A1>1,,5)');
  assert.equal(view.displayValue(0, 3).text, '0');
  assert.match(stored(view.save()), /<f>IF\(A1&gt;1,,5\)<\/f><v>0<\/v>/);
});

test('where the meaning is not known the stored answer stays, whatever changes, and the formula is saved as it was', () => {
  for (const formula of [
    'PRODUCT(A1,)', 'MEDIAN(A1,,A2)', 'SUBTOTAL(9,)', 'SUMIF(A1:A2,)', 'COUNTIF(A1:A2,)', 'LOG(A1,)', 'FIND("a","aba",)', 'WEEKDAY(A1,)', 'FIXED(A1,)',
    '_xlfn.CEILING.MATH(A1,)', '_xlfn._xlws.FILTER(A1:A2,A1:A2>99,)', '_xlfn.LET(_xlpm.x,,A1)', '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x)(A1,)',
  ]) {
    const view = SheetView.open(book(formula));
    view.setCell(0, 0, 10);
    assert.equal(view.displayValue(0, 3).text, '99', formula);
    assert.ok(stored(view.save()).includes('<f>' + formula.replaceAll('>', '&gt;') + '</f><v>99</v>'), formula + ' ' + stored(view.save()));
  }
});

test('a part of a formula never looked at does not hold the rest back', () => {
  assert.equal(worked('IF(A1>1,A2,PRODUCT(A1,))'), 8);
});

test('every name in the tables is a function here', () => {
  for (const name of tableNames()) assert.ok(Object.hasOwn(FUNCTIONS, name) || name === 'OFFSET', name);
});

test('the step by step view goes through one with an argument left empty', () => {
  const cells = { '0,0': 7, '1,0': 8 };
  const resolver = { getCell: (s, r, c) => cells[r + ',' + c] ?? null, getRange: () => [[7], [8]], getName: () => null, now: () => new Date(0) };
  const stepper = new FormulaStepper('=IF(A1>9,5,)+SUM(A1,,A2)', resolver, { sheet: 'Data', row: 0, col: 3 });
  assert.equal(stepper.error, null);
  for (let i = 0; i < 20 && !stepper.done; i++) stepper.evaluate();
  assert.ok(stepper.done);
  assert.equal(stepper.valueOf(stepper.ast), 15);
});
