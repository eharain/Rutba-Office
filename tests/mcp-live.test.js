// Live Broadcast's AI tools: Off until the person says so in AI Tools, then
// read, then read and prepare; no tool goes live or ends a broadcast; on air
// every change is refused; no stream key and no address with a key in it is in
// any answer or in the log. The main process's side (mcp/live-tools.js) is
// asked through createReachTools with a made-up service and window; the
// window's side (renderer/studio/live-remote.js) with the real stack.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createReachTools, REACH_TOOL_LIST } from '../apps/desktop/main/mcp/reach-tools.js';
import { FOLDERS_KEY, resolveIn, foldersOf } from '../apps/desktop/main/mcp/access.js';
import { LIVE_KEY, stepsFor, stepOf } from '../apps/desktop/main/mcp/reach.js';
import { scrub, LIVE_CHANGES } from '../apps/desktop/main/mcp/live-tools.js';
import { answerLive, spareOf, webName } from '../apps/desktop/renderer/studio/live-remote.js';
import { emptyStack, addItem, saveScene } from '../packages/studio/src/stack.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');
const LIVE_NAMES = REACH_TOOL_LIST.map((t) => t.name).filter((n) => n.startsWith('live_'));

function memorySettings(initial = {}) {
  const s = { ...initial };
  return { get: (k, f) => (k in s ? s[k] : f), set: (k, v) => { s[k] = v; } };
}

const STREAMS = [
  { id: 'd1', platform: 'youtube', name: 'Main channel', url: 'rtmp://a.example/live2', on: true, shape: 'wide', hasKey: true, keyHint: '••••aaaa' },
  { id: 'd2', platform: 'custom', name: 'Own server', url: 'rtmp://b.example/app', on: false, shape: 'tall', hasKey: true, keyHint: '••••bbbb' },
  { id: 'd3', platform: 'twitch', name: 'Not set up', url: 'rtmp://c.example/app', on: false, shape: 'wide', hasKey: false, keyHint: '' },
];

const VIEW = {
  phase: 'off',
  scenes: [{ name: 'Screen', current: true, fixed: false }, { name: 'Back soon', current: false, fixed: true }],
  sources: [{ kind: 'window', name: 'Sales', shown: true, stopped: false }],
  sounds: [{ name: 'Microphone', muted: false, stopped: false, level: 42 }],
  ticked: ['d1'],
  dropped: 3,
};

/** Live's service and its window as the tools reach them. */
function fakeLive({ streams = STREAMS, keys = [], status = { live: false, destinations: [], rates: {} }, view = VIEW, answer = null } = {}) {
  const asked = [];
  const now = { streams, keys, status, view, open: true };
  return {
    asked,
    now,
    service: { destinations: () => now.streams, status: () => now.status, keys: () => now.keys },
    remote: {
      ask: async (op, args = {}) => {
        asked.push({ op, args });
        if (!now.open) return null;
        if (answer) return answer(op, args);
        if (op === 'state') return now.view;
        if (op === 'sources') return [{ id: 'window:7:0', kind: 'window', name: 'Accounts' }];
        if (op === 'makeScene') return { name: args.name, number: 2 };
        if (op === 'renameScene') return { was: args.scene, name: args.name };
        if (op === 'moveScene') return { scenes: ['B', 'A'] };
        if (op === 'addSource') return { kind: 'window', name: 'Accounts' };
        if (op === 'chooseStreams') return { ids: args.ids };
        throw new Error(`no ${op}`);
      },
    },
  };
}

function setup(step = 'off', options = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-live-'));
  const settings = memorySettings({ [LIVE_KEY]: step, [FOLDERS_KEY]: [dir] });
  const live = fakeLive(options);
  const tools = createReachTools({
    settings,
    live,
    confirm: { ask: async () => ({}) },
    files: { readable: (given) => resolveIn(foldersOf({ [FOLDERS_KEY]: settings.get(FOLDERS_KEY) }), given), writable: () => dir },
  });
  const call = async (name, args = {}) => {
    const { result, log } = await tools.call(name, args);
    return { text: textOf(result), refused: Boolean(result.isError), log };
  };
  return { live, call, tools, settings };
}

const CHANGE_CALLS = [
  ['live_make_scene', { name: 'Two' }],
  ['live_rename_scene', { scene: 'Screen', name: 'Desk' }],
  ['live_order_scene', { scene: 'Screen', position: 1 }],
  ['live_add_source', { source: 'window:7:0' }],
  ['live_choose_streams', { streams: ['Own server'] }],
];

test('Live Broadcast is Off, read, or read and prepare: never act, and no tool goes live or ends a broadcast', () => {
  assert.deepEqual(stepsFor('live'), ['off', 'read', 'prepare']);
  assert.equal(stepOf('live', 'act'), 'off');
  assert.equal(stepOf('live', undefined), 'off');
  assert.deepEqual(LIVE_NAMES, ['live_state', 'live_sources', 'live_make_scene', 'live_rename_scene', 'live_order_scene', 'live_add_source', 'live_choose_streams']);
  assert.deepEqual(CHANGE_CALLS.map(([n]) => n), [...LIVE_CHANGES]);
});

test('Off, every Live tool is refused, naming where its setting is, and neither the window nor the streams are asked', async () => {
  const { live, call } = setup('off');
  live.service.destinations = () => assert.fail('the streams were read while Off');
  for (const name of LIVE_NAMES) {
    const got = await call(name, Object.fromEntries(CHANGE_CALLS)[name] || {});
    assert.equal(got.refused, true, name);
    assert.match(got.text, /Live Broadcast: it is set to Off.*AI Tools, under Live Broadcast/, name);
  }
  assert.equal(live.asked.length, 0);
});

test('set to read: the state and the sources are told, and nothing may be changed', async () => {
  const { live, call } = setup('read');
  const state = await call('live_state');
  assert.equal(state.refused, false);
  assert.match(state.text, /^Live Broadcast\topen\non air\tno\n/);
  assert.match(state.text, /1\tScreen\t\*\n2\tBack soon\t\(Office's own/);
  assert.match(state.text, /window\tSales\tin the frame/);
  assert.match(state.text, /Microphone\t42/);
  assert.match(state.text, /Main channel\tyoutube\twide\tticked\n/);
  assert.match(state.text, /Own server\tcustom\ttall\tnot ticked\n/);
  assert.match(state.text, /Not set up\ttwitch\twide\tnot ticked\tno stream key yet/);
  assert.doesNotMatch(state.text, /rtmp|aaaa|bbbb|speed/);
  assert.deepEqual(state.log, { kind: 'live', name: 'Live Broadcast', step: 'read' });
  const sources = await call('live_sources');
  assert.match(sources.text, /window:7:0\twindow\tAccounts/);
  live.asked.length = 0;
  for (const [name, args] of CHANGE_CALLS) {
    const got = await call(name, args);
    assert.equal(got.refused, true, name);
    assert.match(got.text, /set to Read only, and this needs Read and prepare/, name);
  }
  assert.equal(live.asked.length, 0);
});

test('with Live Broadcast not open: the streams are still told, and everything else says to open it', async () => {
  const { live, call } = setup('prepare');
  live.now.open = false;
  const state = await call('live_state');
  assert.match(state.text, /^Live Broadcast\tnot open\non air\tno\n/);
  assert.match(state.text, /Main channel\tyoutube\twide\tticked/);
  for (const [name, args] of [['live_sources', {}], ...CHANGE_CALLS]) {
    const got = await call(name, args);
    assert.equal(got.refused, true, name);
    assert.match(got.text, /Live Broadcast is not open/, name);
  }
});

test('set to read and prepare, off air: each change is asked of the window, a stream by its name', async () => {
  const { live, call } = setup('prepare');
  for (const [name, args] of CHANGE_CALLS) assert.equal((await call(name, args)).refused, false, name);
  assert.deepEqual(live.asked.map((a) => a.op), ['makeScene', 'renameScene', 'moveScene', 'addSource', 'chooseStreams']);
  assert.deepEqual(live.asked.at(-1).args, { ids: ['d2'] });
  live.asked.length = 0;
  assert.match((await call('live_choose_streams', { streams: [] })).text, /No stream is ticked/);
  assert.deepEqual(live.asked, [{ op: 'chooseStreams', args: { ids: [] } }]);
});

test('a stream that is not saved, or has no key yet, is not ticked, and nothing is changed', async () => {
  const { live, call } = setup('prepare');
  const unknown = await call('live_choose_streams', { streams: ['Main channel', 'Another'] });
  assert.equal(unknown.refused, true);
  assert.match(unknown.text, /no saved stream of that name\. The saved ones are: Main channel, Own server, Not set up/);
  const keyless = await call('live_choose_streams', { streams: ['Not set up'] });
  assert.equal(keyless.refused, true);
  assert.match(keyless.text, /no stream key yet/);
  assert.equal(live.asked.length, 0);
});

test('a name two saved streams share ticks neither: the ids are given, and an id ticks the one', async () => {
  const streams = [...STREAMS, { ...STREAMS[1], id: 'd4', name: 'main Channel', platform: 'custom' }];
  const { live, call } = setup('prepare', { streams });
  const got = await call('live_choose_streams', { streams: ['Own server', 'Main channel'] });
  assert.equal(got.refused, true);
  assert.match(got.text, /More than one saved stream is called "Main channel"\. Give the id of the one meant: d1 \(youtube, wide\), d4 \(custom, tall\)\. Nothing was changed/);
  assert.equal(live.asked.length, 0);
  assert.equal((await call('live_choose_streams', { streams: ['d4'] })).refused, false);
  assert.deepEqual(live.asked.at(-1).args, { ids: ['d4'] });
});

test('on air the tools only read: every change is refused with why, and the window is not asked', async () => {
  const status = { live: true, destinations: [{ id: 'd1', name: 'Main channel', shape: 'wide', state: 'live', dropped: 2, refused: false }], rates: { wide: { kbps: 3900, target: 4000 }, tall: { kbps: 0, target: 4000 } } };
  const { live, call } = setup('prepare', { status, view: { ...VIEW, phase: 'live' } });
  const state = await call('live_state');
  assert.match(state.text, /on air\tyes/);
  assert.match(state.text, /Main channel\tyoutube\twide\tticked\tlive\t2 pictures dropped/);
  assert.match(state.text, /speed, wide\t3900 of 4000 kbps/);
  assert.doesNotMatch(state.text, /speed, tall/);
  assert.match(state.text, /pictures dropped before sending\t3/);
  live.asked.length = 0;
  for (const [name, args] of CHANGE_CALLS) {
    const got = await call(name, args);
    assert.equal(got.refused, true, name);
    assert.match(got.text, /on air, so the AI tools only read it\. Nothing was changed/, name);
  }
  assert.equal(live.asked.length, 0);
});

test('while it is only being tried nothing is called on air, and every change is refused with why', async () => {
  const status = { live: true, trying: true, destinations: [{ id: 'try', name: 'try', shape: 'wide', state: 'live', dropped: 0, refused: false }], rates: { wide: { kbps: 3900, target: 4000 } } };
  for (const view of [{ ...VIEW, phase: 'trying' }, null]) {
    const { live, call } = setup('prepare', { status, view });
    const state = await call('live_state');
    assert.match(state.text, /on air\tno: it is being tried on this computer, and nobody can see it/);
    assert.doesNotMatch(state.text, /speed, wide/);
    live.asked.length = 0;
    for (const [name, args] of CHANGE_CALLS) {
      const got = await call(name, args);
      assert.equal(got.refused, true, name);
      assert.match(got.text, /being tried on this computer, so the AI tools only read it/, name);
    }
    assert.equal(live.asked.length, 0);
  }
  await assert.rejects(answerLive('makeScene', { name: 'x' }, fakeView({ phase: 'trying' })), /being tried/);
});

test('a marked stream key is in no answer and in no log, from wherever it could come', async () => {
  const KEY = 'sk-MARKEDKEY-4321';
  const PASS = 'MARKEDPASS';
  const HINT = '••••4321';
  const url = `rtmp://${PASS}-user:${PASS}@ingest.example/app/${KEY}?key=${KEY}`;
  const streams = [
    { id: 'd1', platform: 'custom', name: `Mine ${KEY}`, url, on: true, shape: 'wide', hasKey: true, keyHint: HINT },
    { id: 'd2', platform: 'custom', name: `Server ${url}`, url, on: false, shape: 'wide', hasKey: true, keyHint: HINT },
    { id: 'd3', platform: 'custom', name: `admin:${PASS}@ingest.example/x`, url, on: false, shape: 'wide', hasKey: false, keyHint: HINT },
  ];
  const view = {
    ...VIEW,
    scenes: [{ name: `Scene ${KEY}`, current: true, fixed: false }],
    sources: [{ kind: 'window', name: `Browser: https://studio.example/watch?v=1&token=${PASS}`, shown: true, stopped: false }, { kind: 'netcam', name: `rtsp://admin:${PASS}@10.0.0.9/stream`, shown: false, stopped: true }],
    sounds: [{ name: KEY, muted: true, stopped: false, level: 0 }],
  };
  const status = { live: false, destinations: [{ id: 'd1', name: `Mine ${KEY}`, shape: 'wide', state: 'error', detail: `could not reach ${url}`, refused: false, dropped: 0 }], rates: {} };
  const seen = [];
  const keep = async (promise) => { const got = await promise; seen.push(got.text, JSON.stringify(got.log || {})); return got; };

  const answering = setup('prepare', { streams, keys: [KEY], status, view });
  await keep(answering.call('live_state'));
  await keep(answering.call('live_choose_streams', { streams: [`Server ${url}`] }));
  await keep(answering.call('live_choose_streams', { streams: [KEY] }));
  await keep(answering.call('live_choose_streams', { streams: ['d1', 'd2'] }));
  await keep(answering.call('live_choose_streams', { streams: ['d3'] }));
  await keep(answering.call('live_make_scene', { name: KEY }));
  await keep(answering.call('live_make_scene', { name: url }));
  await keep(answering.call('live_rename_scene', { scene: KEY, name: 'x' }));
  await keep(answering.call('live_add_source', { source: url }));
  assert.ok(!answering.live.asked.some((a) => a.op === 'makeScene' || a.op === 'renameScene'), 'a key is never written as a name');

  // An error from the window or from the service that carries them.
  const failing = setup('prepare', { streams, keys: [KEY], answer: () => { throw new Error(`could not open ${url} with ${KEY}`); } });
  await keep(failing.call('live_state'));
  await keep(failing.call('live_sources'));
  for (const [name, args] of CHANGE_CALLS) await keep(failing.call(name, name === 'live_choose_streams' ? { streams: ['d1'] } : args));
  failing.live.service.destinations = () => { throw new Error(`no stream at ${url} (${KEY})`); };
  await keep(failing.call('live_state'));

  const said = seen.join('\n');
  for (const mark of [KEY, PASS, HINT, 'ingest.example', 'rtmp:', 'rtsp:']) assert.ok(!said.includes(mark), `${mark} got out:\n${said.split('\n').filter((l) => l.includes(mark)).join('\n')}`);
});

test('scrub takes addresses, names with passwords, secrets in a query and the keys kept out of any words', () => {
  assert.equal(scrub('see rtmps://x.example:443/app/abc now'), 'see (an address) now');
  assert.equal(scrub('admin:secret@10.0.0.9/1'), '(an address)');
  assert.equal(scrub('watch?v=1&token=abcdef&x=2'), 'watch?v=1&token=(hidden)&x=2');
  assert.equal(scrub('key is live_1234567', ['live_1234567']), 'key is (hidden)');
  assert.equal(scrub('Sales: Q3, the meeting @ 10:00'), 'Sales: Q3, the meeting @ 10:00');
});

// The window's side.

const SOURCES = [
  { id: 'screen:0:0', kind: 'screen', name: 'Entire screen', display: { width: 1920, height: 1080 } },
  { id: 'window:1:0', kind: 'window', name: 'Sales' },
  { id: 'window:2:0', kind: 'window', name: 'Accounts' },
  { id: 'window:3:0', kind: 'window', name: 'Accounts' },
];
const DEVICES = { cameras: [{ id: 'cam-a', name: 'Desk camera' }], mics: [{ id: 'mic-a', name: 'Headset' }, { id: 'mic-b', name: 'Table' }], labelled: true };

function fakeView({ phase = 'off', recording = false, devices = DEVICES, onFresh = null } = {}) {
  let stack = addItem({ ...emptyStack(), sounds: [{ id: 'mic-1', kind: 'mic', ref: 'mic-a', name: 'Headset', live: true, muted: false, gain: 1 }] }, { kind: 'window', ref: 'window:1:0', name: 'Sales', on: true }).stack;
  stack = saveScene(saveScene(saveScene(stack, 'One'), 'Two'), 'Three');
  const now = { phase, stack, added: [], sounds: [], chosen: null };
  return {
    now,
    loaded: () => true,
    phase: () => now.phase,
    recording: () => recording,
    stack: () => now.stack,
    air: () => ({ scene: now.stack.scenes[0]?.key }),
    fixed: () => [{ key: 'back-soon', name: 'Back soon' }],
    itemName: (it) => it.name,
    soundName: (s) => s.name,
    level: () => 0.5,
    ticked: () => ['d1'],
    dropped: () => 0,
    fresh: async () => { if (onFresh) onFresh(now); return { sources: SOURCES, devices }; },
    changeStack: (fn) => { now.stack = fn(now.stack); },
    addSpare: (sp) => now.added.push(sp),
    addSound: (sp) => now.sounds.push(sp),
    choose: (ids) => { now.chosen = ids; },
  };
}

const names = (view) => view.now.stack.scenes.map((s) => s.name);

test('the window tells its state: scenes with the one on, sources, sounds with their levels', async () => {
  const state = await answerLive('state', {}, fakeView());
  assert.deepEqual(state.scenes, [{ name: 'One', current: true, fixed: false }, { name: 'Two', current: false, fixed: false }, { name: 'Three', current: false, fixed: false }, { name: 'Back soon', current: false, fixed: true }]);
  assert.deepEqual(state.sources, [{ kind: 'window', name: 'Sales', shown: true, stopped: false }]);
  assert.deepEqual(state.sounds, [{ name: 'Headset', muted: false, stopped: false, level: 50 }]);
});

test('a scene is moved to the number asked, up or down, and renamed by name or number', async () => {
  for (const [scene, position, after] of [['Three', 1, ['Three', 'One', 'Two']], ['One', 3, ['Two', 'Three', 'One']], ['One', 2, ['Two', 'One', 'Three']], ['Two', 2, ['One', 'Two', 'Three']], ['3', 2, ['One', 'Three', 'Two']]]) {
    const view = fakeView();
    const got = await answerLive('moveScene', { scene, position }, view);
    assert.deepEqual(names(view), after, `${scene} to ${position}`);
    assert.deepEqual(got.scenes, after);
  }
  const view = fakeView();
  assert.deepEqual(await answerLive('renameScene', { scene: '2', name: 'Desk' }, view), { was: 'Two', name: 'Desk' });
  assert.deepEqual(names(view), ['One', 'Desk', 'Three']);
  assert.deepEqual(await answerLive('makeScene', { name: 'Four' }, view), { name: 'Four', number: 4 });
  await assert.rejects(answerLive('makeScene', { name: 'desk' }, view), /a scene of that name already/);
  await assert.rejects(answerLive('renameScene', { scene: 'One', name: 'Back soon' }, view), /a scene of that name already/);
  await assert.rejects(answerLive('renameScene', { scene: 'Back soon', name: 'Mine' }, view), /Office's own scene/);
  await assert.rejects(answerLive('moveScene', { scene: 'One', position: 9 }, view), /give a number from 1 to 4/);
  await assert.rejects(answerLive('moveScene', { scene: 'Nine', position: 1 }, view), /no scene of that name/);
});

test('a scene name that two share, or that is another scene\'s number, changes nothing', async () => {
  const view = fakeView();
  view.now.stack = { ...view.now.stack, scenes: view.now.stack.scenes.map((s, i) => ({ ...s, name: ['3', 'Two', 'Two'][i] })) };
  await assert.rejects(answerLive('renameScene', { scene: 'two', name: 'Desk' }, view), /More than one scene has that name: give its number/);
  await assert.rejects(answerLive('moveScene', { scene: '3', position: 2 }, view), /"3" is the number of the scene "Two" and the name of scene 1: give "Two" or 1/);
  assert.deepEqual(names(view), ['3', 'Two', 'Two']);
  assert.deepEqual(await answerLive('renameScene', { scene: '1', name: 'Desk' }, view), { was: '3', name: 'Desk' });
});

test('only what is not in the frame is listed to add; one is added by its id or its name', async () => {
  const view = fakeView();
  const list = await answerLive('sources', {}, view);
  assert.deepEqual(list.map((s) => `${s.kind} ${s.id}`), ['camera cam-a', 'screen screen:0:0', 'window window:2:0', 'window window:3:0', 'microphone mic-b']);
  assert.deepEqual(await answerLive('addSource', { source: 'desk camera' }, view), { kind: 'camera', name: 'Desk camera' });
  assert.deepEqual(await answerLive('addSource', { source: 'mic-b' }, view), { kind: 'microphone', name: 'Table' });
  assert.deepEqual(view.now.added.map((s) => s.ref), ['cam-a']);
  assert.deepEqual(view.now.sounds.map((s) => s.ref), ['mic-b']);
  await assert.rejects(answerLive('addSource', { source: 'Accounts' }, view), /More than one source/);
  await assert.rejects(answerLive('addSource', { source: 'Sales' }, view), /no such source/);
});

test('a camera or microphone the person has not allowed yet is not offered', async () => {
  const list = await answerLive('sources', {}, fakeView({ devices: { ...DEVICES, labelled: false } }));
  assert.ok(list.every((s) => s.kind === 'screen' || s.kind === 'window'));
});

test('on air or counting down the window itself refuses every change, and one that began while the list was read', async () => {
  for (const phase of ['counting', 'starting', 'live', 'ending']) {
    const view = fakeView({ phase });
    for (const [op, args] of [['makeScene', { name: 'x' }], ['renameScene', { scene: 'One', name: 'x' }], ['moveScene', { scene: 'One', position: 2 }], ['addSource', { source: 'cam-a' }], ['chooseStreams', { ids: ['d1'] }]]) {
      await assert.rejects(answerLive(op, args, view), /on air, so the AI tools only read it/, `${op} while ${phase}`);
    }
    assert.deepEqual(names(view), ['One', 'Two', 'Three']);
    assert.equal(view.now.chosen, null);
  }
  const view = fakeView({ onFresh: (now) => { now.phase = 'counting'; } });
  await assert.rejects(answerLive('addSource', { source: 'cam-a' }, view), /on air/);
  assert.equal(view.now.added.length, 0);
});

test('while Live Broadcast is recording no source is added, and the window takes no other request', async () => {
  await assert.rejects(answerLive('addSource', { source: 'cam-a' }, fakeView({ recording: true })), /is recording/);
  await assert.rejects(answerLive('goLive', {}, fakeView()), /does not take that request/);
});

test('a web page is named by the person\'s own name for it, else by its site alone', () => {
  assert.equal(webName({ ref: 'https://board.example/s?token=abc', label: 'Scores' }), 'Scores');
  assert.equal(webName({ ref: 'https://board.example/s?token=abc', label: 'board.example/s?token=abc' }), 'board.example');
  assert.equal(webName({ ref: 'https://board.example/s?token=abc' }), 'board.example');
  assert.equal(webName({ ref: 'not an address' }), 'Web page');
  assert.equal(spareOf(emptyStack(), null, { cameras: [], mics: [] }).length, 0);
});
