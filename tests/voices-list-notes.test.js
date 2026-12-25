// What the Voices and languages window says of its list: none published for
// this version is not the same as a computer that is offline (B238). The
// service's half is in addons-service.test.js.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');

async function dialog() {
  const out = await esbuild.build({
    stdin: { contents: "export { listNotes } from './apps/desktop/renderer/voices-dialog.js';", resolveDir: root, loader: 'js' },
    bundle: true, format: 'esm', platform: 'node', write: false, logLevel: 'silent',
    loader: { '.js': 'jsx', '.css': 'empty' }, jsx: 'automatic', external: ['react', 'react-dom', 'react/jsx-runtime'],
  });
  const file = path.join(root, 'node_modules', `.voices-list-notes-${process.pid}.mjs`);
  fs.writeFileSync(file, out.outputFiles[0].text);
  try { return await import(`file://${file.replace(/\\/g, '/')}`); } finally { fs.rmSync(file, { force: true }); }
}

test('no list for this version is said as that, with no word of being offline', async () => {
  const { listNotes } = await dialog();
  const none = listNotes({ dir: 'x', feed: null, noList: true });
  assert.equal(none.length, 1);
  assert.match(none[0], /no list of voices and languages for this version/);
  assert.doesNotMatch(none[0], /online|network|offline/i);

  const offline = listNotes({ dir: 'x', feed: null, noList: false });
  assert.equal(offline.length, 2);
  assert.match(offline[0], /try again when this computer is online/);
  assert.equal(listNotes({ dir: 'x', feed: { from: 'bundled' }, noList: false }).length, 2);
  assert.deepEqual(listNotes({ dir: 'x', feed: { from: 'network' }, noList: false }), []);
  assert.deepEqual(listNotes(null), []);

  // Nor does a language's own row ask for a computer that is online.
  const source = fs.readFileSync(path.join(root, 'apps', 'desktop', 'renderer', 'voices-dialog.js'), 'utf8');
  assert.match(source, /online: Boolean\(list\?\.feed \|\| list\?\.noList\)/);
});
