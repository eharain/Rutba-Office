/** Insert → Picture with the caret in a table cell or a text box: the picture lands there, and one wider than its cell is made to fit. */
import test from 'node:test';
import assert from 'node:assert/strict';

import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { buildDocx } from '@rutba/ooxml/build';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const picture = (widthPx, heightPx) => ({ name: 'Logo', contentType: 'image/png', data: PNG, widthPx, heightPx });

function table({ rows = 2, cols = 3 } = {}) {
  const view = openDocx(buildDocx({ paragraphs: ['Before', 'After'] }));
  view.collapseTo({ block: 0, offset: 0 });
  view.insertTable({ rows, cols });
  return view;
}
const withPicture = (view) => view.render().blocks.filter((b) => b.images?.length);
const texts = (view) => view.blocks.map((b) => b.text);

test('a picture goes into the cell the caret is in, and one Undo takes it out', () => {
  const view = table();
  view.tabCell({});
  const home = view.blocks[view.focus.block].container;
  view.insertText('Our logo');
  const before = texts(view);
  view.insertImage(picture(60, 30));

  assert.equal(view.blocks[view.focus.block].container, home, 'the caret stays in the cell, after the picture');
  for (const v of [view, openDocx(view.save())]) {
    const [block, ...more] = withPicture(v);
    assert.equal(more.length, 0);
    assert.equal(block.container, v.blocks.find((b) => b.text === 'Our logo').container, 'in the same cell as its words');
    assert.deepEqual([Math.round(block.images[0].widthPx), Math.round(block.images[0].heightPx)], [60, 30], 'at its own size, as it fits');
  }
  view.undo();
  assert.deepEqual(texts(view), before);
  assert.equal(withPicture(view).length, 0);
});

test('a picture wider than its cell is made to fit, its shape kept', () => {
  const view = table({ cols: 3 });
  const column = view.blocks[view.focus.block].gridPx[0];
  view.insertImage(picture(600, 300));
  const [image] = withPicture(view)[0].images;
  assert.ok(image.widthPx < column && image.widthPx > column - 20, `${image.widthPx} in a column of ${column}`);
  assert.ok(Math.abs(image.widthPx / image.heightPx - 2) < 0.02, 'twice as wide as high, as it was');
});

test('a merged cell gives the picture the room of all its columns', () => {
  const view = table({ rows: 1, cols: 3 });
  const [a, b, c] = view.blocks[view.focus.block].gridPx;
  const cells = view.blocks.filter((p) => p.container).map((p) => p.index);
  view.setSelection({ block: cells[1], offset: 0 }, { block: cells[2], offset: 0 });
  view.tableOp('mergeCells');
  const wide = view.blocks.find((p) => p.cellSpan === 2);
  assert.ok(wide, 'the last two cells are one');
  view.collapseTo({ block: wide.index, offset: 0 });
  view.insertImage(picture(1200, 600));
  const [image] = withPicture(view)[0].images;
  assert.ok(image.widthPx > a && image.widthPx < b + c, `${image.widthPx} in ${b} and ${c}`);
});

test('a picture in the body and in a text box keeps the size it is given', () => {
  const view = openDocx(buildDocx({ paragraphs: ['Before', 'After'] }));
  view.collapseTo({ block: 0, offset: 0 });
  view.insertImage(picture(600, 300));
  assert.equal(Math.round(withPicture(view)[0]?.images[0].widthPx ?? view.block(1).images[0].widthPx), 600);

  const boxed = openDocx(buildDocx({ paragraphs: ['Before', 'After'] }));
  boxed.collapseTo({ block: 0, offset: 0 });
  boxed.insertTextBox({});
  const box = boxed.blocks.find((p) => p.box);
  boxed.collapseTo({ block: box.index, offset: 0 });
  boxed.insertImage(picture(120, 60));
  const inBox = openDocx(boxed.save()).blocks.filter((p) => p.box);
  assert.equal(inBox.length, 2, 'a paragraph of its own, in the box');
  assert.equal(inBox[1].images.length, 1);
});
