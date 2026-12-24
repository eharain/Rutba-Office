/**
 * The announcement check (apps/desktop/main/announce.js): what the program
 * keeps and shows after each kind of answer. The network is a stand-in; no
 * request leaves this test.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';

// The service asks Electron for the program's version, and nothing else of it.
registerHooks({
  resolve(specifier, context, next) {
    if (specifier !== 'electron') return next(specifier, context);
    return { url: 'data:text/javascript,export const app = { getVersion: () => "0.0.0" };', shortCircuit: true };
  },
});
const { createAnnouncementService } = await import('../apps/desktop/main/announce.js');

const OLD = { id: 'r1', title: 'An older notice', body: '', link: null, linkLabel: 'Read more', kind: 'news', at: '2026-01-01T00:00:00Z' };

/** A service holding the older notice, never asked before, with `answer` standing in for the network. */
function holding(t, answer) {
  const kept = new Map([['announcements.last', OLD]]);
  const settings = {
    get: (key, fallback) => (kept.has(key) ? kept.get(key) : fallback),
    set: (key, value) => { kept.set(key, value); },
    delete: (key) => { kept.delete(key); },
  };
  t.mock.method(globalThis, 'fetch', async () => answer());
  return { kept, service: createAnnouncementService({ stores: { settings } }) };
}

test('a 204 answer is an empty board: the notice held from before is cleared', async (t) => {
  const { kept, service } = holding(t, () => new Response(null, { status: 204 }));
  assert.equal((await service.check()).announcement, null);
  assert.equal(kept.has('announcements.last'), false);
  // And it stays cleared until the next request is due.
  assert.equal((await service.check()).announcement, null);
  assert.equal(globalThis.fetch.mock.callCount(), 1);
});

test('offline, the notice held from before is still shown', async (t) => {
  const { kept, service } = holding(t, () => { throw new TypeError('fetch failed'); });
  assert.deepEqual((await service.check()).announcement, OLD);
  assert.deepEqual(kept.get('announcements.last'), OLD);
});
