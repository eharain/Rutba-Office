/**
 * Formats set by a script are drawn at once (B76, B71). In 2.28.0 a script's
 * bold, fill, font colour or number format was written to the file but the
 * view kept drawing from the styles it had read when the workbook opened,
 * so nothing changed on the screen until the workbook was opened again,
 * with a styles part or without one.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { buildXlsx } from '@rutba/ooxml/build';
import { SheetView } from '@rutba/sheet-view';
import { runScript } from '@rutba/sheet-view/scripts';

const ROWS = [['Item', 'Price'], ['Ink', 2.5], ['Paper', 1.25]];
const SCRIPT = `function main(workbook) {
  const s = workbook.getActiveWorksheet();
  s.getRange('A1:B1').getFormat().getFont().setBold(true);
  s.getRange('A1:B1').getFormat().getFill().setColor('#FFFF00');
  s.getRange('A2').getFormat().getFont().setColor('#C00000');
  s.getRange('B2:B3').setNumberFormat('0.000');
}`;
const cell = (view, ref) => view.render().cells.find((c) => c.ref === ref);

const check = (view) => {
  view.render();
  const out = runScript(SCRIPT, view.scriptSnapshot());
  assert.equal(out.error, null);
  view.applyScriptEdits(out.edits);
  assert.equal(cell(view, 'A1').style?.font?.bold, true, 'bold drawn at once');
  assert.match(String(cell(view, 'B1').style.fill?.colour ?? cell(view, 'B1').style.fill?.color ?? JSON.stringify(cell(view, 'B1').style.fill)), /FFFF00/i, 'the fill drawn at once');
  assert.match(String(cell(view, 'A2').style?.font?.colour), /C00000/i, 'the font colour drawn at once');
  assert.equal(cell(view, 'B2').text, '2.500', 'the number format drawn at once');
  assert.equal(cell(view, 'B3').text, '1.250');
  view.undo();
  assert.equal(cell(view, 'A1').style?.font?.bold ?? false, false, 'one undo takes the look back off the screen');
  assert.equal(cell(view, 'B2').text, '2.5');
};

test('a workbook with no styles part (as make-xlsx writes one) draws a script\'s formats at once', () => {
  const view = new SheetView(buildXlsx({ sheets: [{ name: 'S', rows: ROWS }] }));
  assert.equal(view.pkg.has('xl/styles.xml'), false);
  check(view);
});

test('a workbook with a styles part draws them at once too', () => {
  const made = new SheetView(buildXlsx({ sheets: [{ name: 'S', rows: ROWS }] }));
  made.select(2, 0);
  made.setFormat({ italic: true });
  const view = SheetView.open(made.save());
  assert.equal(view.pkg.has('xl/styles.xml'), true);
  check(view);
});
