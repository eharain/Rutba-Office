/**
 * Alt and Down on a cell with a list rule (B89). The key presses the arrow
 * beside the cell, and a click made by a key has no pointer, so in 2.28.0
 * the list opened at the window's top-left corner (8, 8). The list now drops
 * under the cell, from its left edge, as Excel's does, for the arrow's click
 * and for the key alike.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { listDropAt } from '../apps/desktop/renderer/apps/sheets/press.js';

// B3 at 100%: a cell 64 wide and 20 high at grid (64, 40); its arrow one pixel past its right edge.
const CELL = { x: 64, y: 40, right: 128, bottom: 60 };
const arrowAt = (left, top, zoom = 1) => ({ left, top, right: left + 18, bottom: top + 20 * zoom });

test('the list drops under the cell, from its left edge', () => {
  // The grid starts at (300, 200) on the screen: the arrow is at (300+129, 200+40).
  assert.deepEqual(listDropAt(arrowAt(429, 240), CELL), { x: 364, y: 261 });
});

test('at another zoom the cell is drawn bigger, and the list still drops under it', () => {
  // At 150% the cell is 96 by 30 on the screen.
  assert.deepEqual(listDropAt(arrowAt(300 + 193.5, 200 + 60, 1.5), CELL, false, 1.5), { x: 396.5, y: 291 });
});

test('a sheet drawn right to left: the arrow on the cell\'s left, the list from just past it', () => {
  assert.deepEqual(listDropAt(arrowAt(500, 240), CELL, true), { x: 519, y: 261 });
});

test('the arrow\'s click opens the list where listDropAt says, and Alt+Down presses the arrow', () => {
  const src = readFileSync(new URL('../apps/desktop/renderer/apps/sheets.js', import.meta.url), 'utf8');
  const arrow = src.slice(src.indexOf('className="sh-vlist"'), src.indexOf('<Icon name="chevronDown"', src.indexOf('className="sh-vlist"')));
  assert.match(arrow, /listDropAt\(e\.currentTarget\.getBoundingClientRect\(\), at, Boolean\(model\.rtl\), view\.zoom \|\| 1\)/);
  assert.match(arrow, /clientX: drop\.x, clientY: drop\.y/);
  assert.match(arrow, /detail: e\.detail/, 'a key\'s click still opens the list for the keys');
  assert.match(src, /e\.key === 'ArrowDown' && modelRef\.current\?\.validation\?\.list\) \{\s*const opener = document\.querySelector\('\.sh-vlist'\);/);
});
