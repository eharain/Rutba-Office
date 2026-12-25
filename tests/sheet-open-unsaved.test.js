/**
 * Open… in Worksheets with unsaved changes in the window (B94). 2.28.0 asked
 * first whether to save, and the films saw the chosen file open nowhere and
 * no word said. Opening a file never takes this window's place: it opens in
 * a window of its own, as in Word, Presentations and Excel, and the unsaved
 * work stays where it is. So nothing is asked and the file opens.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const read = (rel) => readFileSync(new URL('../' + rel, import.meta.url), 'utf8');
const openFileOf = (src) => {
  const at = src.indexOf('const openFile = useCallback(');
  assert.ok(at > 0, 'an openFile');
  return src.slice(at, src.indexOf('}, [', at));
};

test('Open in Worksheets opens the chosen file in a window of its own, whatever this one holds', () => {
  const body = openFileOf(read('apps/desktop/renderer/apps/sheets.js'));
  assert.match(body, /pickOpen\(shell, 'sheets'\)/);
  assert.match(body, /openInApp\(shell, file, 'sheets'\)/);
  assert.doesNotMatch(body, /dirty|confirmDiscard|save\(/, 'no question of saving stands in the way');
});

test('as Word and Presentations do', () => {
  for (const app of ['word', 'slides']) {
    const body = openFileOf(read(`apps/desktop/renderer/apps/${app}.js`));
    assert.match(body, new RegExp(`openInApp\\(shell, file, '${app}'\\)`), app);
    assert.doesNotMatch(body, /confirmDiscard/, app);
  }
});

test('the shell opens a file in a new window, or brings forward the one that has it', () => {
  const src = read('packages/office-shell/src/electron/windows.js');
  const at = src.indexOf('function open({ app: appKey, file, query, besideId = null })');
  assert.ok(at > 0, 'open() is where this test looks for it');
  const open = src.slice(at);
  assert.match(open.slice(0, 600), /findByFile\(file, appKey\)/);
  assert.match(open.slice(0, 600), /return create\(\{ app: appKey, file, query, besideId \}\)/);
});
