/**
 * A theme's fonts reach cells that carry a font of their own from the
 * theme (B90). In 2.28.0 Page Layout, Fonts changed the cells left in the
 * Normal font, but a heading made bold or larger kept the old face: its
 * font was a copy of the body face that did not say it was the theme's.
 * Such a font now follows the theme as Excel's does, while a face chosen
 * from the Font box is the cell's own: it shows, and a theme leaves it be.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetView } from '@rutba/sheet-view';
import { buildXlsx } from '@rutba/ooxml/build';
import { stylesFollowingFonts } from '../packages/sheet-view/src/themes.js';

const NEW = { major: 'Georgia', minor: 'Verdana' };
const fontAt = (view, row, col) => view.styleFor(row, col)?.font?.family ?? view.render().defaultFont ?? null;

test('a bold or larger cell in the body face takes the theme\'s new face', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows: [['Plain', 'Bold', 'Big', 'Arial'], [1, 2, 3, 4]] }] }));
  view.select(0, 1); view.setFormat({ bold: true });
  view.select(0, 2); view.setFormat({ fontSize: 16 });
  view.select(0, 3); view.setFormat({ fontName: 'Arial' });
  view.setWorkbookTheme({ fonts: NEW, name: 'Test' });
  assert.equal(fontAt(view, 0, 1), 'Verdana', 'bold');
  assert.equal(fontAt(view, 0, 2), 'Verdana', 'larger');
  assert.equal(fontAt(view, 0, 3), 'Arial', 'a face chosen stays');
  assert.equal(view.styleFor(0, 1).font.bold, true, 'and keeps the rest of its look');
  assert.equal(view.styleFor(0, 2).font.sizePt, 16);
  // And on again, now that the fonts say they are the theme's.
  view.setWorkbookTheme({ fonts: { major: 'Cambria', minor: 'Segoe UI' }, name: 'Again' });
  assert.equal(fontAt(view, 0, 1), 'Segoe UI');
  assert.equal(fontAt(view, 0, 3), 'Arial');
  // A cell made bold after the theme carries it too.
  view.select(1, 0); view.setFormat({ bold: true });
  view.setWorkbookTheme({ fonts: NEW, name: 'Third' });
  assert.equal(fontAt(view, 1, 0), 'Verdana');
});

test('the heading face, where a font is in it, follows as the heading face', () => {
  const styles = '<styleSheet><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="18"/><name val="Calibri Light"/></font><font><sz val="11"/><name val="Arial"/></font></fonts><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs></styleSheet>';
  const out = stylesFollowingFonts(styles, NEW, { major: 'Calibri Light', minor: 'Calibri' });
  assert.match(out, /<font><sz val="11"\/><name val="Verdana"\/><scheme val="minor"\/><\/font>/);
  assert.match(out, /<font><b\/><sz val="18"\/><name val="Georgia"\/><scheme val="major"\/><\/font>/);
  assert.match(out, /<font><sz val="11"\/><name val="Arial"\/><\/font>/);
});

test('in a file that marks the theme\'s fonts, as Excel\'s do, a font that does not was chosen as itself', () => {
  const styles = '<styleSheet><fonts count="3"><font><sz val="11"/><name val="Calibri"/><scheme val="minor"/></font><font><b/><sz val="11"/><name val="Calibri"/><scheme val="minor"/></font><font><sz val="11"/><name val="Calibri"/></font></fonts><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs></styleSheet>';
  const out = stylesFollowingFonts(styles, NEW, { major: 'Calibri Light', minor: 'Calibri' });
  assert.match(out, /<font><b\/><sz val="11"\/><name val="Verdana"\/><scheme val="minor"\/><\/font>/);
  assert.match(out, /<font><sz val="11"\/><name val="Calibri"\/><\/font><\/fonts>/, 'Calibri chosen as Calibri stays');
});

test('a face chosen on a theme font shows, and the scheme goes from it', () => {
  // A font as Excel writes it: the body face, marked as the theme's.
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows: [['Words']] }] }));
  view.setWorkbookTheme({ fonts: NEW, name: 'Test' });
  view.select(0, 0);
  view.setFormat({ fontName: 'Arial' });
  assert.equal(fontAt(view, 0, 0), 'Arial', 'in 2.28.0 the theme face went on showing');
  assert.doesNotMatch(view.pkg.text('xl/styles.xml').match(/<font>(?:(?!<\/font>)[\s\S])*Arial[\s\S]*?<\/font>/)[0], /<scheme/);
});

test('a plain cell takes the new body face at once, while the workbook keeps Office\'s colours (B285)', () => {
  const view = SheetView.open(buildXlsx({ sheets: [{ name: 'S', rows: [['Plain'], [1]] }] }));
  assert.equal(view.render().defaultFont, null, 'a workbook that wears no theme stays in the window\'s own face');
  view.setWorkbookTheme({ fonts: 'classic' });
  assert.equal(view.workbookDesign().colorName, 'Office', 'the colours were not touched');
  assert.equal(view.render().defaultFont, 'Georgia');
  view.setWorkbookTheme({ fonts: 'readable' });
  assert.equal(view.render().defaultFont, 'Verdana', 'and the next pair as well');
  // Saved and opened again it is the same.
  assert.equal(SheetView.open(view.save()).render().defaultFont, 'Verdana');
  view.undo();
  view.undo();
  assert.equal(view.render().defaultFont, null, 'undone, the plain face is back');
  // Effects alone, or Office's own fonts written in the file, change no face.
  view.setWorkbookTheme({ effects: 'soft' });
  assert.equal(view.render().defaultFont, null);
});
