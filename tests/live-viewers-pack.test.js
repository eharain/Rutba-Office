// Live Broadcast with its viewers (B133), as the pack makes it: the real
// service and the real reader, with a stand-in for the platform's receiver and for YouTube.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { createWatchedLive } from '../apps/desktop/main/live-viewers.js';
import { METHODS, EVENTS } from '../packages/office-shell/src/contract.js';

const until = async (when, ms = 5000) => { for (let t = 0; t < ms; t += 10) { if (when()) return true; await new Promise((r) => setTimeout(r, 10)); } return false; };
const KEY = 'aaaa-bbbb-cccc-dddd';
const VIDEO = { width: 1280, height: 720, fps: 30, kbps: 4500, avcC: new Uint8Array([1, 66, 0, 31, 255, 225, 0, 0]) };

test('the number and the comments reach the window by themselves, and stop with it', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'live-viewers-'));
  const settings = new Map([['live.youtube.account', { email: 'shop@example.com' }]]);
  const secrets = new Map();
  const asked = [];
  const was = globalThis.fetch;
  globalThis.fetch = async (url) => {
    const what = new URL(url).pathname.replace('/youtube/v3/', '');
    asked.push(what);
    const items = {
      liveBroadcasts: [{ id: 'v', snippet: { liveChatId: 'c' }, contentDetails: { boundStreamId: 's' } }],
      liveStreams: [{ id: 's', cdn: { ingestionInfo: { streamName: KEY } } }],
      videos: [{ id: 'v', liveStreamingDetails: { concurrentViewers: '12' } }],
      'liveChat/messages': [{ id: 'm', snippet: { displayMessage: 'Hello' }, authorDetails: { displayName: 'Ann' } }],
    }[what];
    return { ok: true, status: 200, json: async () => ({ items }) };
  };
  const said = [];
  const win = new EventEmitter();
  win.isDestroyed = () => false;
  const live = createWatchedLive({
    stores: {
      dir,
      settings: { get: (k, f) => (settings.has(k) ? settings.get(k) : f), set: (k, v) => settings.set(k, v) },
      secrets: { available: () => true, get: (k) => secrets.get(k) || null, set: (k, v) => secrets.set(k, v), delete: (k) => secrets.delete(k) },
    },
    oauth: { provider: () => ({ configured: true }), accessToken: async () => ({ accessToken: 't', expiresIn: 3600 }), signOut: () => true },
    send: (w, event, what) => said.push([event, what]),
    makePublisher: () => {
      const pub = new EventEmitter();
      Object.assign(pub, { sent: 0, dropped: 0, queued: 0, close() {}, video() {}, audio() {}, start: async () => pub, connect: async () => pub });
      setTimeout(() => pub.emit('live'), 5);
      return pub;
    },
  });
  t.after(async () => { await live.stop({}); globalThis.fetch = was; fs.rmSync(dir, { recursive: true, force: true }); });

  const list = await live.saveDestination({ platform: 'youtube', name: 'YouTube', key: KEY });
  const id = (list.destinations || list).at(-1).id;
  await live.start({ ids: [id], video: VIDEO, audio: { sampleRate: 48000, channels: 2, kbps: 128 } }, win);
  const number = () => said.filter(([e]) => e === 'live:status').at(-1)?.[1].destinations[0]?.viewers;
  assert.ok(await until(() => number() === 12), `the window is told: ${JSON.stringify(said.at(-1))} ${asked}`);
  assert.equal((await live.status({})).destinations[0].viewers, 12);
  assert.ok(await until(() => said.some(([e, w]) => e === 'live:comments' && w.comments[0]?.text === 'Hello')));

  win.emit('closed');
  assert.deepEqual(live.comments(), { comments: [], state: 'off' });
});

test('what a window may ask is in the contract, and the keys are not', () => {
  for (const m of ['watchAccount', 'watchSignIn', 'watchSignOut', 'comments']) assert.ok(METHODS.live.includes(m), m);
  assert.ok(!METHODS.live.includes('keyOf') && !METHODS.live.includes('youtubeIds'));
  assert.ok(EVENTS.includes('live:comments'));
});
