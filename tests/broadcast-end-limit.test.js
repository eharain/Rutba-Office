// The encoders of a broadcast stop though the computer's own encoder never
// answers its last call (B235): waited for a moment, then closed as it is.
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const here = path.dirname(fileURLToPath(import.meta.url));

async function load(file) {
  const out = await esbuild.build({
    entryPoints: [path.join(here, '../apps/desktop/renderer/apps/broadcast', file)],
    bundle: true,
    format: 'esm',
    platform: 'node',
    write: false,
    logLevel: 'silent',
    plugins: [{
      name: 'stubs',
      setup(b) {
        b.onResolve({ filter: /^@rutba\/office-ui$/ }, () => ({ path: 'ui', namespace: 'stub' }));
        b.onLoad({ filter: /^ui$/, namespace: 'stub' }, () => ({ contents: 'export const t = (k) => k;', loader: 'js' }));
      },
    }],
  });
  return import(`data:text/javascript;base64,${Buffer.from(out.outputFiles[0].text).toString('base64')}`);
}

const never = () => new Promise(() => {});
const silent = () => { const did = []; return { did, state: 'configured', flush: () => { did.push('flush'); return never(); }, close() { did.push('close'); this.state = 'closed'; } }; };

test('a picture encoder that never answers is closed after a moment', async () => {
  const { LiveEncoder } = await load('live.js');
  const enc = new LiveEncoder({ shell: {}, program: {}, shape: 'wide', t0: 0 });
  enc.video = silent();
  await enc.stop();
  assert.deepEqual(enc.video.did, ['flush', 'close']);
});

test('the sound is let go at once, and its encoder is closed though nothing answers', async () => {
  const { LiveSound } = await load('live.js');
  const sound = new LiveSound({ shell: {}, rig: {}, t0: 0 });
  const did = [];
  sound.soundTrack = { stop: () => did.push('track') };
  sound.reader = { cancel: () => { did.push('reader'); return never(); } };
  sound.audio = silent();
  await sound.stop();
  assert.deepEqual(did, ['track', 'reader']);
  assert.deepEqual(sound.audio.did, ['flush', 'close']);
});

test('a wait that ends in time says so, and a failure counts as an end', async () => {
  const { within } = await load('within.js');
  assert.equal(await within(Promise.resolve(1), 50), true);
  assert.equal(await within(Promise.reject(new Error('no')), 50), true);
  assert.equal(await within(undefined, 50), true);
  assert.equal(await within(never(), 20), false);
});
