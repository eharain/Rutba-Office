// `npm run screens` reads the list of feature pictures in plain Node, before it
// starts the application, so nothing the list imports may need Electron (B248).
import test from 'node:test';
import assert from 'node:assert/strict';

test('the list of feature pictures loads in plain Node', async () => {
  assert.equal(process.versions.electron, undefined, 'this is plain Node');
  const { FEATURES } = await import('../apps/desktop/main/screen-features.js');
  assert.ok(FEATURES.length > 30, 'and has the pictures in it');
  assert.ok(FEATURES.every((f) => f.name && f.app && typeof f.setup === 'function'));
});
