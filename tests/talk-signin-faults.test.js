// B25's second extra (2.29.0): Talk's sign-in errors come from the main
// process in English, which reads no packs; the sign-in screen shows each of
// them from the catalogue, so a pack words them as it words every label.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { setBare, setLanguage } from '@rutba/office-ui/messages';
import { signInFault } from '../apps/desktop/renderer/apps/talk/signin-faults.js';
import { UNREACHED } from '../apps/desktop/main/talk-signin.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const read = (rel) => fs.readFileSync(path.join(HERE, '..', rel), 'utf8');

/** Every sentence an error is made with in a main file: literals as they are, a template's places filled with a sample. */
function sentencesOf(source) {
  const out = [];
  for (const m of source.matchAll(/new Error\((?:'((?:[^'\\]|\\.)*)'|`((?:[^`\\]|\\.)*)`)\)/g)) {
    if (m[1] != null) out.push(m[1].replace(/\\'/g, "'"));
    else out.push(m[2].replace(/\$\{[^}]*\}/g, '503'));
  }
  return out;
}

test('every sentence Rutba sign-in says is shown from the catalogue, never only in English', () => {
  const said = [...new Set([
    UNREACHED,
    ...sentencesOf(read('apps/desktop/main/talk-signin.js')),
    // Those written inside a longer expression, which the search above does not read.
    'Rutba sign-in answered 503.',
    'Sign-in did not finish (server_error).',
    'Sign in with Rutba to use Talk.',
    'This copy of Rutba Office cannot open a browser.',
  ])];
  assert.ok(said.length >= 8, said.join('\n'));
  setLanguage('en');
  // With no pack, a label shows its key's name: a sentence shown from the catalogue is no longer the English it came as.
  setBare(true);
  try {
    for (const sentence of said) {
      assert.notEqual(signInFault(sentence), sentence, sentence);
      assert.notEqual(signInFault(new Error(`Error invoking remote method 'talk:signInBrowser': Error: ${sentence}`)), sentence, `${sentence}, across the bridge`);
    }
    // Rutba sign-in's own words about a refused code are shown as they came.
    assert.equal(signInFault('The authorization code has expired.'), 'The authorization code has expired.');
  } finally {
    setBare(null);
  }
  // In English, the same words.
  assert.equal(signInFault(UNREACHED), UNREACHED);
  assert.equal(signInFault('Sign-in did not finish (server_error).'), 'Sign-in did not finish (server_error).');
  assert.equal(signInFault('Rutba sign-in could not be reached (502). Check the connection and try again.'), 'Rutba sign-in could not be reached (502). Check the connection and try again.');
  assert.equal(signInFault(''), '');
  assert.equal(signInFault(null), '');
});

test('the sign-in screen shows its error and its refusals through the catalogue', () => {
  const talk = read('apps/desktop/renderer/apps/talk.js');
  assert.match(talk, /<p className="tk-error" role="alert">\{signInFault\(state\.error\)\}<\/p>/);
  assert.match(talk, /toast\(signInFault\(err\), \{ tone: 'bad', ms: 6000 \}\);/);
});
