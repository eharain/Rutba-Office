// Shell defects that no unit test would catch, pinned by reading the source.
//
// Both of these were shipped in this repository, both looked like the product
// simply not working, and both are one line:
//
// 1. React's `onBeforeInput` is not the `beforeinput` event. It is a synthetic
//    event react-dom assembles from `keypress`, `textInput` and
//    `compositionend` — a polyfill older than the standard — and it carries no
//    `inputType`. The document editor cancelled the browser's own insertion and
//    then asked what to do about `undefined`, which is nothing: typing did
//    absolutely nothing, silently. Backspace never even arrived, because
//    `keypress` does not fire for it.
//
// 2. `position: sticky` keeps a box in normal flow. Column headers that are
//    block-level and carry an inline `left` therefore each start a new line
//    further right than the last, and the header row renders as a staircase
//    descending across the sheet.
//
// The first of these was introduced here by deleting the very test that had
// been written to prevent it, which is the argument for this file existing in
// the same repository as the code it guards.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, dirname, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { codeOnly } from '../tools/check-recursive-removals.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const RENDERER = join(ROOT, 'apps', 'desktop', 'renderer');

function sources(dir) {
  const out = [];
  const walk = (d) => {
    for (const entry of readdirSync(d)) {
      if (entry === 'node_modules' || entry === 'build') continue;
      const path = join(d, entry);
      if (statSync(path).isDirectory()) walk(path);
      else if (entry.endsWith('.js')) out.push(path);
    }
  };
  walk(dir);
  return out;
}

const FILES = sources(RENDERER).map((path) => ({ path, name: relative(ROOT, path), text: readFileSync(path, 'utf8') }));

test('the renderer has sources to check', () => {
  assert.ok(FILES.length >= 8, `found ${FILES.length} renderer sources`);
});

test('no editor relies on React onBeforeInput — it carries no inputType', () => {
  const offenders = FILES.filter((f) => /onBeforeInput\s*=\s*\{/.test(f.text)).map((f) => f.name);
  assert.deepEqual(
    offenders,
    [],
    'React\'s onBeforeInput is a polyfill with no inputType and no backspace. ' +
      'Attach a native listener: el.addEventListener("beforeinput", …).'
  );
});

/**
 * Does this source read `inputType`, as an editor's handler does? One that
 * only makes an event with it (`new InputEvent('beforeinput', { inputType: … })`,
 * as the Edit menu does to paste into an editor) does not: those calls are
 * taken out first, and comments and the words of strings do not count.
 */
function readsInputType(text) {
  if (/\[\s*['"`]inputType['"`]\s*\]/.test(text)) return true;
  let code = codeOnly(text);
  for (let at; (at = code.search(/\bnew\s+InputEvent\s*\(/)) >= 0;) {
    let end = code.indexOf('(', at) + 1;
    for (let depth = 1; depth > 0 && end < code.length; end++) depth += code[end] === '(' ? 1 : code[end] === ')' ? -1 : 0;
    code = code.slice(0, at) + code.slice(end);
  }
  return /\binputType\b/.test(code);
}
const LISTENS = /addEventListener\(\s*['"]beforeinput['"]/;

test('a source that reads inputType is told from one that only makes an event with it', () => {
  const reads = [
    'const handle = (e) => { if (e.inputType === "insertText") e.preventDefault(); };',
    'const handle = ({ inputType, data }) => { act(inputType, data); };',
    'const handle = (e) => { const { inputType: kind } = e; act(kind); };',
    "const handle = (e) => act(e['inputType']);",
    'const handle = (e) => act(e?.inputType);',
    // One that does both is a reader.
    "page.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data(a, (b)) }));\nconst handle = (e) => act(e.inputType);",
    // And one that hands on what it read in an event of its own.
    "const handle = (e) => { const kind = e.inputType; page.dispatchEvent(new InputEvent('beforeinput', { inputType: kind })); };",
  ];
  for (const text of reads) {
    assert.equal(readsInputType(text), true, text);
    assert.doesNotMatch(text, LISTENS, 'with no native listener: the test below would fail for it');
  }
  const makes = [
    "const event = new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true });\nel.dispatchEvent(event);",
    "el.dispatchEvent(new InputEvent('beforeinput', {\n  inputType: pick(a, (b)),\n}));",
    '// The event carries `inputType`.\n/* inputType */ const said = "inputType";',
  ];
  for (const text of makes) assert.equal(readsInputType(text), false, text);
});

test('every editor that cancels beforeinput also listens for it natively', () => {
  const cancels = FILES.filter((f) => readsInputType(f.text));
  for (const editor of ['word.js', 'rich-editor.js']) assert.ok(cancels.some((f) => f.name.endsWith(editor)), `${editor} reads inputType`);
  for (const file of cancels) {
    assert.match(
      file.text,
      LISTENS,
      `${file.name} reads inputType but never attaches a native beforeinput listener`
    );
  }
});

test('a cancelled beforeinput is always turned into an operation', () => {
  // Cancelling the browser's edit and then not replacing it is the failure
  // mode; every handler that calls preventDefault must dispatch something.
  const word = FILES.find((f) => f.name.endsWith('word.js'));
  assert.ok(word, 'the document editor is present');
  // From the handler's definition to where it is attached — bounded by two
  // things that can only appear in that order.
  const from = word.text.indexOf('const handleBeforeInput');
  const to = word.text.indexOf("addEventListener('beforeinput'", from);
  assert.ok(from >= 0 && to > from, 'the handler is defined before it is attached');
  const handler = word.text.slice(from, to);
  assert.match(handler, /e\.preventDefault\(\)/, 'the browser edit is cancelled');
  assert.match(handler, /apply\(/, 'and something is applied in its place');
  for (const inputType of ['insertText', 'insertParagraph', 'deleteContentBackward', 'deleteContentForward']) {
    assert.match(handler, new RegExp(`'${inputType}'`), `${inputType} is handled`);
  }
});

test('the sheet grid does not lay its headers out with sticky block elements', () => {
  // The staircase: sticky keeps a box in flow, so block-level headers with an
  // inline `left` each start a new line further across than the last.
  const sheets = FILES.find((f) => f.name.endsWith('sheets.js'));
  assert.ok(sheets, 'the sheet is present');
  assert.match(sheets.text, /\.sh-canvas \{ display: grid; \}/, 'the grid panes are laid out with CSS grid');
  assert.match(sheets.text, /grid-row: 1; grid-column: 2;/, 'the column headers have a track of their own');
  assert.match(sheets.text, /grid-row: 2; grid-column: 1;/, 'the row headers have a track of their own');
});

test('the cell editor keeps its own text while it is being typed', () => {
  // Sending every keystroke to the engine and reading the value back made the
  // field lag the keyboard; fast typing dropped and reordered characters.
  const sheets = FILES.find((f) => f.name.endsWith('sheets.js'));
  assert.match(sheets.text, /const \[draft, setDraft\] = useState\(null\)/, 'there is a local draft');
  assert.doesNotMatch(
    sheets.text,
    /onChange=\{\(e\) => dispatch\(\{ op: 'updateDraft'/,
    'the editor no longer round-trips per character'
  );
  assert.match(sheets.text, /startingRef/, 'starting an edit is decided synchronously');
});

test('a cell left with Enter is left at once, and an answer sent before that does not open it again', () => {
  const sheets = FILES.find((f) => f.name.endsWith('sheets.js'));
  const commit = sheets.text.slice(sheets.text.indexOf('const commitDraft = '), sheets.text.indexOf('const commitRich = '));
  assert.match(commit, /closeEditor\(\);\s*return dispatch\(/, 'the editor goes before the engine answers');
  assert.match(sheets.text, /const closeEditor = [\s\S]{0,200}putDraft\(null\);\s*startingRef\.current = false;\s*setModel\(\(m\) => \(m\?\.editing \? \{ \.\.\.m, editing: null \} : m\)\);/);
  assert.match(sheets.text, /turn === editTurn\.current\) setModel\(next\.model\);\s*else setModel\(\(m\) => \(\{ \.\.\.next\.model, editing: m\?\.editing \?\? null \}\)\)/, 'an older answer leaves the editor as it is');
  assert.match(sheets.text, /const turn = editTurn\.current;\s*const next = await shell\.doc\.viewport\([\s\S]{0,250}setModel\(\(m\) => \(turn === editTurn\.current \? next : \{ \.\.\.next, editing: m\?\.editing \?\? null \}\)\)/, 'and so does an older picture of the cells in view');
  assert.match(sheets.text, /startingRef\.current && draftRef\.current != null && !e\.ctrlKey[\s\S]{0,400}await commitDraft\(ends\)/, 'Enter ends an entry whose editor is not drawn yet');
});

test('typing into a document sends a patch, not the whole document', () => {
  const service = readFileSync(join(ROOT, 'apps', 'desktop', 'main', 'documents.js'), 'utf8');
  assert.match(service, /function docDelta/, 'the service can answer with a difference');
  assert.match(service, /session\.lastBlocks/, 'and remembers what the window already has');

  const word = FILES.find((f) => f.name.endsWith('word.js'));
  assert.match(word.text, /next\.patch/, 'the editor applies a patch when it gets one');
  assert.match(word.text, /React\.memo/, 'and unchanged paragraphs do not re-render');
});
