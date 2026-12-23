// The video tools of the AI tools (apps/desktop/main/mcp/video-tools.js) and
// Video's service behind them (apps/desktop/main/video.js): a new video from
// clips in order, each with a start and an end, and plain title cards. What
// must hold: the project is the clips and titles as asked; the export is a
// run of its own that is handed the packs folder and a profile of its own,
// never the person's; one export at a time; nothing is in the folder until
// the video is whole, and no file is written over; a full disk is said
// before anything starts; cancelling, the program ending, and a run that dies
// each leave no half file and nothing running; nothing in a Locker folder is
// used, by its name or by where a link leads; a profile with a password
// refuses as the other tools do; and a computer with no fast encoder is said
// before the wait.
//
// The render run here is a stand-in program (written below), so that no
// window is opened: the real run is checked in a window (verify-ai-video.js).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { once } from 'node:events';

import { createTools, TOOL_LIST } from '../apps/desktop/main/mcp/tools.js';
import { MODE_KEY, FOLDERS_KEY, readLog } from '../apps/desktop/main/mcp/access.js';
import { TOOL_PACK } from '../apps/desktop/main/pack-tools.js';
import { createVideoService, planVideo, readClip, renderEnv, videoBytes, TITLE_SECONDS, RENDER_FLAG } from '../apps/desktop/main/video.js';
import { RENDER_FLAG as CORE_FLAG } from '../apps/desktop/main/render-run.js';
import { exportWords } from '../apps/desktop/main/mcp/video-tools.js';
import { register } from '../apps/desktop/main/video-pack.js';
import { readRvid } from '../packages/studio/src/rvid.js';
import { Mp4Writer, memorySink, audioSpecificConfig } from '../packages/media/src/mp4-write.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');
const dirs = [];
const children = [];
test.after(() => {
  for (const c of children) {
    try { c.kill('SIGKILL'); } catch { /* gone */ }
  }
  for (const d of dirs) fs.rmSync(d, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
});

// An avcC as an encoder hands it over: version 1, High profile, level 4.0.
const AVCC = Uint8Array.of(1, 0x64, 0x00, 0x28, 0xff, 0xe1, 0x00, 0x04, 0x67, 0x64, 0x00, 0x28, 0x01, 0x00, 0x04, 0x68, 0xee, 0x3c, 0x80);

/** A small MP4 as a camera writes it: the pictures first, what says how long it is after them. */
async function clipBytes({ seconds = 4, sound = true, fps = 10 } = {}) {
  const sink = memorySink();
  const w = new Mp4Writer({
    sink,
    video: { codec: 'avc1.640028', width: 1280, height: 720 },
    audio: sound ? { codec: 'mp4a.40.2', sampleRate: 48000, channels: 2, bitrate: 128000 } : null,
  });
  await w.start();
  w.configure('video', { description: AVCC, colour: { primaries: 'bt709', transfer: 'bt709', matrix: 'bt709', fullRange: false } });
  if (sound) w.configure('audio', { description: audioSpecificConfig(48000, 2) });
  const frames = Math.round(seconds * fps);
  for (let i = 0; i < frames; i++) await w.add('video', { data: new Uint8Array(400).fill(i & 0xff), timestamp: Math.round((i * 1e6) / fps), duration: Math.round(1e6 / fps), key: i % 10 === 0 });
  const packets = sound ? Math.floor((seconds * 48000) / 1024) : 0;
  for (let a = 0; a < packets; a++) await w.add('audio', { data: new Uint8Array(60).fill(0xa0), timestamp: Math.round((a * 1024 * 1e6) / 48000), duration: Math.round((1024 * 1e6) / 48000) });
  await w.finish();
  return Buffer.from(sink.bytes());
}

// The stand-in for the render run. It is started as the real one is, with a
// profile and a job, says what the real one says, and does what VIDEO_STAND_IN
// names: `done` writes the film and ends; `hang` writes half of it and stays;
// `die` writes half and is gone without a word; `none` has no encoder; `slow`
// and `webm` say how the film is written; `wait` writes the film when a file
// named `go` appears beside this program; `big` writes a film that takes a
// while to copy.
const STAND_IN = `
import fs from 'node:fs';
import path from 'node:path';
const arg = (flag) => (process.argv.find((a) => a.startsWith(flag)) || '').slice(flag.length);
const job = JSON.parse(fs.readFileSync(arg('--render='), 'utf8'));
const mode = process.env.VIDEO_STAND_IN || 'done';
const here = path.dirname(process.argv[1]);
const say = (o) => process.stdout.write(JSON.stringify(o) + '\\n');
const seen = { pid: process.pid, argv: process.argv.slice(2), profile: arg('--user-data-dir='), job, env: Object.fromEntries(Object.entries(process.env).filter(([k]) => /^(RUTBA_|ELECTRON_)/i.test(k))) };
fs.writeFileSync(path.join(here, 'seen.json'), JSON.stringify(seen));
fs.writeFileSync(path.join(seen.profile, 'Preferences'), '{}');
// 'hold': it stands in its profile, which Windows then will not remove while it lives.
if (mode === 'hold') process.chdir(seen.profile);
const film = Buffer.alloc(mode === 'big' ? 300e6 : 5000, 7);
const finish = () => {
  fs.writeFileSync(job.export.to, film);
  say({ event: 'wrote', kind: 'film', file: job.export.to, bytes: film.length });
  say({ event: 'end', code: 'DONE', exit: 0 });
  process.exit(0);
};
say({ event: 'start', job: 'x' });
if (mode === 'none') { say({ event: 'end', code: 'NO_ENCODER', exit: 4, reason: 'no encoder' }); process.exit(4); }
say({ event: 'format', ext: mode === 'webm' ? 'webm' : 'mp4', fast: mode !== 'slow' && mode !== 'webm', hardware: false });
say({ event: 'step', step: 'frames' });
say({ event: 'progress', step: 'frames', done: 0.4 });
if (mode === 'done' || mode === 'slow' || mode === 'webm' || mode === 'big') finish();
fs.writeFileSync(job.export.to, film.subarray(0, 2500));
if (mode === 'die') process.exit(1);
if (mode === 'wait') setInterval(() => { if (fs.existsSync(path.join(here, 'go'))) finish(); }, 40);
else setInterval(() => {}, 1000);
`;

/** Every file below a folder, by its path from there. */
function below(dir, at = '') {
  return fs.readdirSync(path.join(dir, at), { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? below(dir, path.join(at, e.name)) : [path.join(at, e.name)])).sort();
}
const until = async (what, ms = 15000) => {
  const end = Date.now() + ms;
  while (Date.now() < end) {
    if (await what()) return true;
    await new Promise((r) => setTimeout(r, 25));
  }
  return false;
};
const gone = (child) => child.exitCode !== null || child.signalCode !== null;
const closed = (child) => (gone(child) ? Promise.resolve() : once(child, 'close'));

/**
 * A profile with a folder where new files may be made (`work`) and one only
 * read (`read`), two clips, and the tools over Video's service, whose render
 * run is the stand-in doing `mode`.
 */
async function setup({ mode = 'done', service = {}, tools: toolDeps = {}, installed = true } = {}) {
  const dir = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-mcp-video-')));
  dirs.push(dir);
  const work = path.join(dir, 'work');
  const read = path.join(dir, 'read-only');
  const temp = path.join(dir, 'temp');
  const bin = path.join(dir, 'bin');
  for (const d of [work, read, temp, bin]) fs.mkdirSync(d);
  const script = path.join(bin, 'stand-in.mjs');
  fs.writeFileSync(script, STAND_IN);
  const put = (name, bytes, folder = work) => {
    const file = path.join(folder, name);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, bytes);
    return file;
  };
  put('one.mp4', await clipBytes({ seconds: 4 }));
  put('two.mp4', await clipBytes({ seconds: 6, sound: false }), read);
  const started = [];
  const exits = [];
  const svc = createVideoService({
    launch: () => ({ exe: process.execPath, args: [script], packsDir: path.join(dir, 'packs') }),
    tempRoot: temp,
    formatWait: 15000,
    env: { ...process.env, VIDEO_STAND_IN: mode, RUTBA_OFFICE_VERIFY_APPS: 'video', RUTBA_PACK_PUBLIC_KEY: 'key-file', ELECTRON_RUN_AS_NODE: '1' },
    spawn: (...a) => { const c = spawn(...a); started.push(c); children.push(c); return c; },
    onExit: (fn) => exits.push(fn),
    ...service,
  });
  const settings = { [MODE_KEY]: 'always', [FOLDERS_KEY]: [work, { path: read, step: 'read' }] };
  const tools = createTools({ settings: () => settings, dataDir: dir, video: async () => (installed ? svc : null), ...toolDeps });
  const seen = () => JSON.parse(fs.readFileSync(path.join(bin, 'seen.json'), 'utf8'));
  const lock = path.join(dir, 'video-export.lock');
  const ITEMS = [{ title: 'Our week' }, { path: 'one.mp4', from: 1, to: 3 }, { path: path.join(read, 'two.mp4') }];
  return { dir, work, read, temp, bin, svc, tools, put, started, exits, seen, lock, settings, ITEMS };
}

/* ── the project ─────────────────────────────────────────────────────── */

test('the project is the clips in order, each from its start to its end, with the titles between them', () => {
  const read = (file) => ({ duration: file.endsWith('long.mp4') ? 20 : 10, hasAudio: !file.endsWith('mute.mp4'), width: 1920, height: 1080, size: 1 });
  const made = planVideo({
    items: [{ title: '  Our week  ' }, { file: 'C:/v/long.mp4', from: 2.5, to: 6 }, { file: 'C:/v/mute.mp4' }, { title: 'The end', seconds: 2 }, { file: 'C:/v/long.mp4', from: 15 }],
    shape: 'vertical', quality: 'low', fit: 'whole',
  }, { read });
  assert.equal(made.seconds, TITLE_SECONDS + 3.5 + 10 + 2 + 5);
  assert.deepEqual([made.clips, made.titles, made.sound], [3, 2, true]);
  assert.equal(made.doc.size, 'vertical');
  assert.equal(made.doc.options.quality, 'low');
  const rows = made.doc.patches.map((p) => [p.type, p.type === 'text' ? p.text : p.name, p.timing.start, p.timing.end, p.offset || 0]);
  assert.deepEqual(rows.filter((r) => r[0] !== 'sound'), [
    ['text', 'Our week', 0, 3, 0],
    ['video', 'long.mp4', 3, 6.5, 2.5],
    ['video', 'mute.mp4', 6.5, 16.5, 0],
    ['text', 'The end', 16.5, 18.5, 0],
    ['video', 'long.mp4', 18.5, 23.5, 15],
  ]);
  // The sound of a clip is cut with its picture; a clip with none has no sound of its own.
  assert.deepEqual(rows.filter((r) => r[0] === 'sound'), [['sound', 'long.mp4', 3, 6.5, 2.5], ['sound', 'long.mp4', 18.5, 23.5, 15]]);
  for (const p of made.doc.patches.filter((x) => x.type === 'video')) {
    assert.equal(p.fit, 'contain', 'shown whole, as asked');
    assert.equal(p.lane, 0);
    assert.ok(path.isAbsolute(p.url), 'the clip is named by its whole path');
  }
  assert.ok(videoBytes(made) > 100000, 'about how large it comes out is known before it starts');
  assert.equal(planVideo({ items: [{ file: 'C:/v/a.mp4' }] }, { read }).doc.patches[0].fit, 'cover', 'left out: the picture is filled');
});

test('a clip or a title that cannot be as asked is refused, naming which', () => {
  const read = () => ({ duration: 10, hasAudio: true, width: 1920, height: 1080, size: 1 });
  const clip = { file: 'C:/v/a.mp4' };
  const refused = (asked, says) => assert.throws(() => planVideo(asked, { read }), (err) => err.refused === true && says.test(err.message), String(says));
  refused({ items: [] }, /at least one/);
  refused({ items: Array.from({ length: 201 }, () => clip) }, /200/);
  refused({ items: [clip, { ...clip, from: 4, to: 4 }] }, /^Item 2 \(a\.mp4\)/);
  refused({ items: [{ ...clip, from: -1 }] }, /^Item 1 \(a\.mp4\)/);
  refused({ items: [{ ...clip, to: 11 }] }, /10 s long/);
  refused({ items: [{ ...clip, from: 10 }] }, /^Item 1/);
  refused({ items: [{ ...clip, from: 'x' }] }, /^Item 1/);
  refused({ items: [{ title: '   ' }] }, /no words/);
  refused({ items: [{ title: 'x'.repeat(201) }] }, /200 characters/);
  refused({ items: [{ title: 'x', seconds: 0.5 }] }, /1 to 30 seconds/);
  refused({ items: [{ title: 'x', seconds: 31 }] }, /1 to 30 seconds/);
  refused({ items: [{}] }, /neither a clip/);
  refused({ items: [clip], shape: 'round' }, /shape/);
  refused({ items: [clip], quality: 'best' }, /quality/);
  refused({ items: [clip], fit: 'stretch' }, /fills the frame/);
});

test('a video longer than four hours is refused', () => {
  const read = () => ({ duration: 3600, hasAudio: false, width: 1920, height: 1080, size: 1 });
  assert.throws(() => planVideo({ items: Array.from({ length: 5 }, () => ({ file: 'C:/v/a.mp4' })) }, { read }), /at most 4 h/);
});

test('a clip\'s length, picture and sound are read from the file, whole or too large to read whole', async () => {
  const { work, read, put } = await setup();
  const one = readClip(path.join(work, 'one.mp4'));
  assert.deepEqual([one.duration, one.hasAudio, one.width, one.height], [4, true, 1280, 720]);
  assert.deepEqual([readClip(path.join(read, 'two.mp4')).duration, readClip(path.join(read, 'two.mp4')).hasAudio], [6, false]);
  // Too large to read whole: the same answer from the parts that say what it is.
  assert.deepEqual(readClip(path.join(work, 'one.mp4'), { whole: 2000 }), one);
  put('words.mp4', 'these are words, not a video');
  put('notes.txt', 'words');
  put('folder.mp4/x', 'x');
  assert.throws(() => readClip(path.join(work, 'words.mp4')), /words\.mp4 is not a video with a picture/);
  assert.throws(() => readClip(path.join(work, 'notes.txt')), /a clip ends in \.mp4/);
  assert.throws(() => readClip(path.join(work, 'none.mp4')), /none\.mp4 was not found/);
  assert.throws(() => readClip(path.join(work, 'folder.mp4')), /not a file/);
});

/* ── the run ─────────────────────────────────────────────────────────── */

test('what the render run is started with: the packs folder and a profile of its own, and none of the checks\' or the tools program\'s settings', async () => {
  const env = renderEnv({ PATH: 'p', RUTBA_PACKS_DIR: 'old', RUTBA_PACK_PUBLIC_KEY: 'key', RUTBA_OFFICE_VERIFY_APPS: 'x', RUTBA_PROFILE_PEER: '1', RUTBA_OFFICE_SMOKE: '1', rutba_language: 'ur', ELECTRON_RUN_AS_NODE: '1' }, 'D:/packs');
  assert.deepEqual(env, { PATH: 'p', RUTBA_PACKS_DIR: 'D:/packs', RUTBA_PACK_PUBLIC_KEY: 'key', RUTBA_OFFICE_TRAY: '0', RUTBA_WINDOW_DISPLAY: 'offscreen' });
  assert.equal(renderEnv({ RUTBA_PACKS_DIR: 'named' }, null).RUTBA_PACKS_DIR, 'named', 'the folder the person named is kept when the core names none');
  assert.equal(RENDER_FLAG, CORE_FLAG, 'the service asks for a run by the word the core reads');

  const { dir, temp, tools, seen, started, ITEMS } = await setup();
  const r = await tools.call('make_video', { items: ITEMS, to: 'week.mp4' });
  assert.equal(r.isError, undefined, textOf(r));
  await closed(started[0]);
  const was = seen();
  assert.equal(was.env.RUTBA_PACKS_DIR, path.join(dir, 'packs'), 'the packs folder is handed on');
  assert.equal(was.env.RUTBA_PACK_PUBLIC_KEY, 'key-file');
  assert.equal(was.env.RUTBA_WINDOW_DISPLAY, 'offscreen', 'its window is on no screen');
  assert.equal(was.env.RUTBA_OFFICE_TRAY, '0');
  assert.deepEqual(Object.keys(was.env).sort(), ['RUTBA_OFFICE_TRAY', 'RUTBA_PACKS_DIR', 'RUTBA_PACK_PUBLIC_KEY', 'RUTBA_WINDOW_DISPLAY']);
  assert.ok(was.profile.startsWith(temp + path.sep), 'the profile is one made for this run');
  assert.ok(!was.profile.startsWith(path.join(dir, 'work')) && path.dirname(was.profile) !== dir, 'and not the person\'s');
  assert.equal(was.job.owner, process.pid, 'the run is told whose it is, so that it ends when this program has gone');
  assert.ok(was.job.export.to.startsWith(temp + path.sep), 'the video is written away from the folder it is to go in');
  assert.equal(was.job.quality, 'high');
  assert.equal(started.length, 1);
  assert.equal(started[0].spawnargs.filter((a) => a.startsWith('--user-data-dir=')).length, 1);
});

test('make_video starts the export and answers at once; the video is in the folder when it is whole, and the project is what was asked', async () => {
  const { dir, work, read, temp, tools, svc, started, lock, ITEMS } = await setup({ mode: 'wait' });
  const before = below(work);
  const r = await tools.call('make_video', { items: ITEMS, to: 'films/week.mp4', quality: 'medium' });
  assert.equal(r.isError, undefined, textOf(r));
  assert.match(textOf(r), /^Started the export of .*week\.mp4: 2 clips and 1 title, 11 s long\./);
  assert.match(textOf(r), /Nothing is in the folder until the video is whole/);
  assert.match(textOf(r), /video_export_state/);
  assert.doesNotMatch(textOf(r), /as long as the video lasts/, 'this computer writes it fast');
  // While it runs: nothing in the folder, the project as asked, the state in words.
  assert.deepEqual(below(work), before, 'nothing is in the folder yet');
  const folder = path.join(temp, fs.readdirSync(temp)[0]);
  const { doc } = await readRvid(fs.readFileSync(path.join(folder, 'video.rvid')), { projectPath: path.join(folder, 'video.rvid') });
  const shown = doc.patches.filter((p) => p.type !== 'sound').map((p) => [p.type, p.timing.start, p.timing.end, p.offset || 0]);
  assert.deepEqual(shown, [['text', 0, 3, 0], ['video', 3, 5, 1], ['video', 5, 11, 0]]);
  assert.equal(fs.existsSync(lock), true, 'the one export is marked in the profile');
  assert.ok(await until(() => svc.state().done === 0.4), 'how far it is comes from the run');
  const state = await tools.call('video_export_state', {});
  assert.match(textOf(state), /^Exporting .*week\.mp4: 40% done, drawing the pictures/);
  // A second one is refused while the first runs.
  const second = await tools.call('make_video', { items: ITEMS, to: 'second.mp4' });
  assert.equal(second.isError, true);
  assert.match(textOf(second), /Another video is being exported \(week\.mp4, 40% done\)\. One is made at a time/);
  assert.equal(started.length, 1);
  // It finishes.
  fs.writeFileSync(path.join(dir, 'bin', 'go'), '');
  await svc.settled();
  await closed(started[0]);
  assert.deepEqual(below(work), [...before, path.join('films', 'week.mp4')].sort());
  assert.deepEqual(fs.readFileSync(path.join(work, 'films', 'week.mp4')), Buffer.alloc(5000, 7), 'the whole video, as the run wrote it');
  assert.match(textOf(await tools.call('video_export_state', {})), /^Made .*week\.mp4: 2 clips and 1 title, 11 s long, 5 KB, in /);
  assert.ok(await until(() => fs.readdirSync(temp).length === 0), 'nothing of the run is left');
  assert.equal(fs.existsSync(lock), false);
  assert.deepEqual(below(read), ['two.mp4'], 'the clips are not changed');
  // The log names the files and none of the words.
  const log = JSON.stringify(readLog(dir));
  assert.match(log, /make_video/);
  assert.match(log, /one\.mp4/);
  assert.doesNotMatch(log, /Our week/);
  // And the next one may start.
  fs.rmSync(path.join(dir, 'bin', 'go'));
  const next = await tools.call('make_video', { items: [{ path: 'one.mp4' }], to: 'next.mp4' });
  assert.equal(next.isError, undefined, textOf(next));
  assert.match(textOf(await tools.call('video_export_cancel', {})), /was stopped/);
});

test('a video is never written over a file: a name that is taken is refused, and one taken while the export ran gets a name of its own', async () => {
  const { dir, work, tools, svc, put, started, ITEMS } = await setup({ mode: 'wait' });
  put('taken.mp4', 'the person\'s own');
  const r = await tools.call('make_video', { items: ITEMS, to: 'taken.mp4' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /taken\.mp4 already exists, and the AI tools never overwrite a file/);
  assert.equal(started.length, 0, 'nothing was started');
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  put('week.mp4', 'put there meanwhile');
  fs.writeFileSync(path.join(dir, 'bin', 'go'), '');
  await svc.settled();
  assert.equal(fs.readFileSync(path.join(work, 'week.mp4'), 'utf8'), 'put there meanwhile');
  assert.equal(fs.readFileSync(path.join(work, 'week (2).mp4')).length, 5000);
  const said = textOf(await tools.call('video_export_state', {}));
  assert.match(said, /^Made .*week \(2\)\.mp4/);
  assert.match(said, /a file of that name appeared meanwhile, and the AI tools never overwrite a file/);
});

test('a video for another disk is copied beside its place first, and no half copy is left', async () => {
  const { work, tools, svc, ITEMS } = await setup({ service: { same: () => false } });
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  await svc.settled();
  assert.equal(svc.state().state, 'done', svc.state().reason || '');
  assert.deepEqual(below(work), ['one.mp4', 'week.mp4']);
  assert.equal(fs.readFileSync(path.join(work, 'week.mp4')).length, 5000);
});

/** Set up with a film that is being copied to another disk now. */
async function copying(service = {}) {
  const s = await setup({ mode: 'big', service: { same: () => false, ...service } });
  const before = below(s.work);
  assert.equal((await s.tools.call('make_video', { items: s.ITEMS, to: 'week.mp4' })).isError, undefined);
  while (below(s.work).length === before.length && s.svc.state().state === 'running') await new Promise((r) => setTimeout(r, 2));
  assert.deepEqual(below(s.work).filter((n) => !before.includes(n)), [`.week.mp4.${process.pid}.part`], 'the copy is being made');
  assert.equal(s.svc.state().state, 'running');
  return { ...s, before };
}

test('cancelling while the video is copied to another disk leaves no copy, and the answer comes once it has gone', async () => {
  const stops = [];
  const { work, temp, tools, before } = await copying({ stop: (c) => stops.push(c.pid) });
  assert.match(textOf(await tools.call('video_export_cancel', {})), /was stopped\. Nothing was put in the folder/);
  assert.deepEqual(below(work), before);
  assert.deepEqual(stops, [], 'the run had ended: its number may be another program\'s by now');
  assert.ok(await until(() => fs.readdirSync(temp).length === 0));
  await new Promise((r) => setTimeout(r, 300));
  assert.deepEqual(below(work), before, 'and none comes back');
});

test('the program ending while the video is copied to another disk leaves no copy', async () => {
  const { work, temp, exits, before } = await copying();
  exits[0]();
  assert.deepEqual(below(work), before);
  assert.ok(await until(() => fs.readdirSync(temp).length === 0));
  assert.deepEqual(below(work), before);
});

test('a copy left by a program that ended goes at the next export, and nothing else that its folder may name', async () => {
  const { work, temp, tools, svc, put, ITEMS } = await setup();
  const gonePid = 999999999;
  const half = put(`.film.mp4.${gonePid}.part`, 'half');
  const other = put('.film.mp4.12.part', 'of another');
  for (const [name, part] of [['a', half], ['b', path.join(work, 'one.mp4')], ['c', other]]) {
    fs.mkdirSync(path.join(temp, `rutba-video-${name}`));
    fs.writeFileSync(path.join(temp, `rutba-video-${name}`, 'owner'), String(gonePid));
    fs.writeFileSync(path.join(temp, `rutba-video-${name}`, 'part'), part);
  }
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  await svc.settled();
  assert.deepEqual(below(work), ['.film.mp4.12.part', 'one.mp4', 'week.mp4']);
  assert.ok(await until(() => fs.readdirSync(temp).length === 0));
});

for (const other of [false, true]) {
  test(`where a link is refused the video still gets its name, and never over a file: ${other ? 'another disk' : 'the same disk'}`, async (t) => {
    t.mock.method(fs, 'linkSync', () => { throw Object.assign(new Error('operation not permitted, link'), { code: 'EPERM' }); });
    const { dir, work, temp, tools, svc, put, ITEMS } = await setup({ mode: 'wait', service: { same: () => !other } });
    assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
    put('week.mp4', 'came meanwhile');
    fs.writeFileSync(path.join(dir, 'bin', 'go'), '');
    await svc.settled();
    assert.equal(svc.state().state, 'done', svc.state().reason || '');
    assert.deepEqual(below(work), ['one.mp4', 'week (2).mp4', 'week.mp4']);
    assert.equal(fs.readFileSync(path.join(work, 'week.mp4'), 'utf8'), 'came meanwhile');
    assert.deepEqual(fs.readFileSync(path.join(work, 'week (2).mp4')), Buffer.alloc(5000, 7));
    assert.ok(await until(() => fs.readdirSync(temp).length === 0));
  });
}

test('where neither a link nor a rename can be made the export fails and nothing is left in the folder', async (t) => {
  const no = () => { throw Object.assign(new Error('operation not permitted'), { code: 'EPERM' }); };
  t.mock.method(fs, 'linkSync', no);
  t.mock.method(fs, 'renameSync', no);
  const { work, tools, svc, ITEMS } = await setup();
  await tools.call('make_video', { items: ITEMS, to: 'week.mp4' });
  await svc.settled();
  assert.match(svc.state().reason, /could not be put in/);
  assert.deepEqual(below(work), ['one.mp4']);
});

test('a clip used many times is read once in a call, and a run that has ended is not stopped', async () => {
  const reads = [];
  const stops = [];
  const { tools, svc, started } = await setup({ service: { read: (f) => { reads.push(path.basename(f)); return readClip(f); }, stop: (c) => stops.push(c.pid) } });
  const items = Array.from({ length: 20 }, (_, i) => ({ path: 'one.mp4', from: i / 10, to: i / 10 + 1 }));
  assert.equal((await tools.call('make_video', { items, to: 'week.mp4' })).isError, undefined);
  assert.deepEqual(reads, ['one.mp4']);
  await svc.settled();
  assert.equal(svc.state().state, 'done');
  assert.equal(gone(started[0]), true);
  assert.deepEqual(stops, []);
  // The next call reads it anew: the file may have changed.
  assert.equal((await tools.call('make_video', { items, to: 'again.mp4' })).isError, undefined);
  assert.equal(reads.length, 2);
  await svc.settled();
});

test('cancelling leaves no half file, no folder of the run and nothing running', async () => {
  const { work, temp, tools, started, lock, ITEMS } = await setup({ mode: 'hang' });
  const before = below(work);
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  assert.equal(fs.readdirSync(temp).length, 1);
  assert.equal(gone(started[0]), false, 'the run is going');
  const r = await tools.call('video_export_cancel', {});
  assert.equal(r.isError, undefined);
  assert.match(textOf(r), /^The export of .*week\.mp4 was stopped\. Nothing was put in the folder, and nothing is left running\.$/);
  // The answer is given once the run has gone, since it says so.
  assert.equal(gone(started[0]), true, 'the run has gone');
  assert.deepEqual(below(work), before, 'no half file');
  assert.ok(await until(() => fs.readdirSync(temp).length === 0), 'no folder of the run');
  assert.equal(fs.existsSync(lock), false);
  assert.match(textOf(await tools.call('video_export_state', {})), /was stopped \(Cancelled\.\)/);
  assert.match(textOf(await tools.call('video_export_cancel', {})), /^No video is being exported now\. The last one: /);
});

test('a folder that cannot be cleared yet still says whose it is, and goes once the run lets go of it', async () => {
  // The run is slow to go (the stop does nothing here) and stands in its folder, so the folder cannot be cleared at first.
  const { temp, tools, started, exits, lock, ITEMS } = await setup({ mode: 'hold', service: { stop: () => {}, goneWait: 60 } });
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  const folder = path.join(temp, fs.readdirSync(temp)[0]);
  assert.equal((await tools.call('video_export_cancel', {})).isError, undefined);
  assert.equal(fs.existsSync(lock), false);
  if (fs.existsSync(folder)) {
    // Held, as on Windows: the mark is still in it, so that the next export, here or in another program, sweeps it.
    assert.equal(fs.readFileSync(path.join(folder, 'owner'), 'utf8'), String(process.pid));
    assert.equal(fs.existsSync(path.join(folder, 'job.json')), false, 'what could be cleared was');
  }
  started[0].kill('SIGKILL');
  await closed(started[0]);
  assert.ok(await until(() => !fs.existsSync(folder)), 'cleared once it was let go');
  // And as the program ends, whatever is still left is tried a last time: nothing is thrown when there is none.
  exits[0]();
  assert.equal(fs.readdirSync(temp).length, 0);
});

test('the program ending (Office closing, or the AI app gone) takes the run with it', async () => {
  const { work, temp, tools, started, exits, lock, ITEMS } = await setup({ mode: 'hang' });
  const before = below(work);
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  assert.equal(exits.length, 1, 'the ending of this program is watched once an export runs');
  exits[0]();
  // Nothing may be left to a later moment: the program is ending.
  assert.equal(fs.existsSync(lock), false);
  await closed(started[0]);
  assert.equal(gone(started[0]), true);
  assert.deepEqual(below(work), before);
  assert.ok(await until(() => fs.readdirSync(temp).length === 0));
});

test('a render run that dies leaves no half file, and the state says it failed', async () => {
  const { work, temp, tools, svc, started, lock, ITEMS } = await setup({ mode: 'die' });
  const before = below(work);
  const r = await tools.call('make_video', { items: ITEMS, to: 'week.mp4' });
  await svc.settled();
  await closed(started[0]);
  const state = await tools.call('video_export_state', {});
  assert.equal(state.isError, true);
  assert.match(textOf(state), /^The export of .*week\.mp4 failed: The export stopped before the video was whole\. Nothing was put in the folder\.$/);
  assert.ok(r.isError === undefined || /failed/.test(textOf(r)), 'the first answer is the start, or already the failure');
  assert.deepEqual(below(work), before);
  assert.ok(await until(() => fs.readdirSync(temp).length === 0));
  assert.equal(fs.existsSync(lock), false);
});

test('a folder left by a program that ended before it could clear it goes at the next export', async () => {
  const { temp, tools, svc, ITEMS } = await setup();
  const left = path.join(temp, 'rutba-video-left');
  fs.mkdirSync(path.join(left, 'out'), { recursive: true });
  fs.writeFileSync(path.join(left, 'owner'), '999999999');
  fs.writeFileSync(path.join(left, 'out', 'film.mp4'), 'half');
  const theirs = path.join(temp, 'rutba-video-theirs');
  fs.mkdirSync(theirs);
  fs.writeFileSync(path.join(theirs, 'owner'), String(process.ppid));
  const other = path.join(temp, 'something-else');
  fs.mkdirSync(other);
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  await svc.settled();
  assert.equal(fs.existsSync(left), false);
  assert.equal(fs.existsSync(theirs), true, 'one whose program is still there is left alone');
  assert.equal(fs.existsSync(other), true, 'and so is anything that is not a run\'s folder');
});

/* ── before it starts ────────────────────────────────────────────────── */

test('a disk without the room is said before anything starts', async () => {
  const { work, temp, tools, started, lock, ITEMS } = await setup({ service: { free: () => 3 * 1024 * 1024 } });
  const r = await tools.call('make_video', { items: ITEMS, to: 'week.mp4' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /^There is not enough room to make this video: about \d+ MB is needed free on the disk of .*, and 3 MB is free\. Nothing was made\.$/);
  assert.equal(started.length, 0);
  assert.deepEqual(below(work), ['one.mp4']);
  assert.deepEqual(fs.readdirSync(temp), []);
  assert.equal(fs.existsSync(lock), false);
  // The disk it is to go to, when that is another one.
  const two = await setup({ service: { same: () => false, free: (d) => (d.includes('temp') ? 1e12 : 1024 * 1024) } });
  const far = await two.tools.call('make_video', { items: two.ITEMS, to: 'week.mp4' });
  assert.match(textOf(far), /is needed free on the disk of .*work, and 1 MB is free/);
  assert.equal(two.started.length, 0);
  // Room that cannot be known does not stop it.
  const three = await setup({ service: { free: () => null } });
  assert.equal((await three.tools.call('make_video', { items: three.ITEMS, to: 'week.mp4' })).isError, undefined);
  await three.svc.settled();
});

test('one export at a time for a profile, whichever program started it; a mark left by a program that has gone is cleared', async () => {
  const { temp, tools, started, lock, ITEMS } = await setup();
  // Another program that is running holds it.
  fs.writeFileSync(lock, JSON.stringify({ pid: process.ppid, started: Date.now(), folder: path.join(temp, 'rutba-video-theirs'), name: 'theirs.mp4' }));
  const r = await tools.call('make_video', { items: ITEMS, to: 'week.mp4' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /^Another video is being exported \(theirs\.mp4\), started from another connection\. One is made at a time\.$/);
  assert.equal(started.length, 0);
  assert.match(textOf(await tools.call('video_export_state', {})), /^A video is being exported \(theirs\.mp4\), started from another connection/);
  const stop = await tools.call('video_export_cancel', {});
  assert.equal(stop.isError, true, 'another program\'s export is not stopped from here');
  assert.equal(fs.existsSync(lock), true);
  // The program has gone: its mark and its folder go, and the export starts.
  const left = path.join(temp, 'rutba-video-gone');
  fs.mkdirSync(left);
  fs.writeFileSync(lock, JSON.stringify({ pid: 999999999, started: 1, folder: left, name: 'old.mp4' }));
  assert.match(textOf(await tools.call('video_export_state', {})), /^No video is being exported/);
  assert.equal(fs.existsSync(lock), false);
  assert.equal(fs.existsSync(left), false);
  // A mark that names a folder elsewhere takes nothing away there.
  const elsewhere = path.join(path.dirname(temp), 'work');
  fs.writeFileSync(lock, JSON.stringify({ pid: 999999999, started: 1, folder: elsewhere, name: 'old.mp4' }));
  assert.equal((await tools.call('make_video', { items: ITEMS, to: 'week.mp4' })).isError, undefined);
  assert.equal(fs.existsSync(path.join(elsewhere, 'one.mp4')), true);
});

test('a computer with no fast encoder is told of before the wait, and one with no encoder at all plainly', async () => {
  const slow = await setup({ mode: 'slow' });
  const hung = await setup({ mode: 'hang' });
  const fast = textOf(await hung.tools.call('make_video', { items: hung.ITEMS, to: 'week.mp4' }));
  assert.doesNotMatch(fast, /fast encoder/);
  await hung.tools.call('video_export_cancel', {});
  // The words, for a run that is going.
  const going = { state: 'running', to: 'C:/v/week.mp4', asked: 'C:/v/week.mp4', seconds: 125, clips: 2, titles: 0, step: 'frames', done: 0.1, took: 4, format: { ext: 'mp4', fast: false } };
  assert.match(exportWords(going, 'start'), /This computer has no fast encoder, so the video is recorded as it plays: the export takes about as long as the video lasts \(about 2 min 5 s\)\./);
  assert.match(exportWords(going), /takes about as long as the video lasts/);
  assert.match(exportWords({ ...going, format: null }, 'start'), /Whether this computer has a fast encoder is not known yet/);
  assert.match(exportWords({ ...going, to: 'C:/v/week.webm', format: { ext: 'webm', fast: false } }, 'start'), /It will be written as week\.webm/);
  assert.equal((await slow.tools.call('make_video', { items: slow.ITEMS, to: 'week.mp4' })).isError, undefined);
  await slow.svc.settled();

  const webm = await setup({ mode: 'webm' });
  await webm.tools.call('make_video', { items: webm.ITEMS, to: 'week.mp4' });
  await webm.svc.settled();
  assert.deepEqual(below(webm.work), ['one.mp4', 'week.webm'], 'a video that is not an MP4 is not named one');
  assert.match(textOf(await webm.tools.call('video_export_state', {})), /asked for as week\.mp4; it has this name because this computer writes that format here/);

  const none = await setup({ mode: 'none' });
  const r = await none.tools.call('make_video', { items: none.ITEMS, to: 'week.mp4' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /failed: This computer has no encoder to write a video with\. Nothing was put in the folder\./);
  assert.deepEqual(below(none.work), ['one.mp4']);
});

/* ── what may be used ────────────────────────────────────────────────── */

test('a clip or a place in a Locker folder is refused, by its name or by where a link leads, and nothing starts', async () => {
  const { dir, work, read, temp, tools, put, started, ITEMS } = await setup();
  const clip = fs.readFileSync(path.join(work, 'one.mp4'));
  put('private/.rutbalocker-keys', '{}');
  put('private/.rutbalocker', '{}');
  put('private/secret.mp4', clip);
  put('vault/.rutbalocker', '{}', read);
  put('vault/linked.mp4', clip, read);
  put('film.mp4.rlock', 'sealed');
  fs.symlinkSync(path.join(read, 'vault'), path.join(work, 'way-in'), 'junction');
  fs.symlinkSync(path.join(work, 'private'), path.join(work, 'door'), 'junction');
  // A link that leads out of the folders the tools were given.
  const outside = path.join(dir, 'outside');
  fs.mkdirSync(outside);
  fs.writeFileSync(path.join(outside, 'far.mp4'), clip);
  fs.symlinkSync(outside, path.join(work, 'way-out'), 'junction');
  const held = () => [work, read, outside].flatMap((d) => below(d));
  const before = held();
  const refused = async (args, says) => {
    const r = await tools.call('make_video', { to: 'new.mp4', ...args });
    assert.equal(r.isError, true, JSON.stringify(args));
    assert.match(textOf(r), says, JSON.stringify(args));
  };
  for (const p of ['private/secret.mp4', 'way-in/linked.mp4', path.join(read, 'vault', 'linked.mp4'), 'film.mp4.rlock', 'private/none.mp4']) await refused({ items: [{ path: 'one.mp4' }, { path: p }] }, /Locker folder/);
  for (const to of ['private/new.mp4', 'door/new.mp4', path.join(work, 'private', 'deeper', 'new.mp4')]) await refused({ items: ITEMS, to }, /Locker folder/);
  await refused({ items: [{ path: 'way-out/far.mp4' }] }, /not in a folder|outside|folders/i);
  await refused({ items: [{ path: path.join(outside, 'far.mp4') }] }, /not in a folder|outside|folders/i);
  await refused({ items: ITEMS, to: 'way-out/new.mp4' }, /not in a folder|outside|folders/i);
  await refused({ items: ITEMS, to: path.join(read, 'new.mp4') }, /Read only|read only/);
  await refused({ items: ITEMS, to: 'new.mov' }, /must end in \.mp4/);
  assert.equal(started.length, 0, 'no run was started');
  assert.deepEqual(held(), before, 'nothing was made');
  assert.deepEqual(fs.readdirSync(temp), []);
});

test('a profile with a password refuses as the other tools do, and nothing starts', async () => {
  const words = 'This profile has a password, so the AI tools reach nothing of it.';
  const { work, tools, started, ITEMS } = await setup({ tools: { locked: async () => words } });
  for (const [name, args] of [['make_video', { items: ITEMS, to: 'week.mp4' }], ['video_export_state', {}], ['video_export_cancel', {}]]) {
    const r = await tools.call(name, args);
    assert.equal(r.isError, true, name);
    assert.equal(textOf(r), words);
  }
  assert.equal(started.length, 0);
  assert.deepEqual(below(work), ['one.mp4']);
});

test('what is refused writes nothing and says why: words that do not show, a clip that is no video, a start past the end', async () => {
  const { work, temp, tools, put, started } = await setup();
  put('words.mp4', 'not a video');
  const cases = [
    [{ items: [{ title: 'Our\u200b week' }], to: 'a.mp4' }, /characters that do not show/],
    [{ items: [{ title: 'Read \u202ethis' }], to: 'a.mp4' }, /characters that do not show/],
    [{ items: [{ path: 'words.mp4' }], to: 'a.mp4' }, /words\.mp4 is not a video with a picture/],
    [{ items: [{ path: 'none.mp4' }], to: 'a.mp4' }, /none\.mp4 was not found/],
    [{ items: [{ path: 'one.mp4', from: 5 }], to: 'a.mp4' }, /^Item 1 \(one\.mp4\).*4 s long/],
    [{ items: [{ path: 'one.mp4', title: 'both' }], to: 'a.mp4' }, /both a clip and a title/],
    [{ items: [], to: 'a.mp4' }, /at least one clip or title/],
    [{ items: [{ path: 'one.mp4' }] }, /./],
    [{ items: [{ path: 'one.mp4' }], to: 'a.mp4', shape: 'round' }, /shape/],
  ];
  for (const [args, says] of cases) {
    const r = await tools.call('make_video', args);
    assert.equal(r.isError, true, JSON.stringify(args));
    assert.match(textOf(r), says, JSON.stringify(args));
  }
  assert.equal(started.length, 0);
  assert.deepEqual(below(work), ['one.mp4', 'words.mp4']);
  assert.deepEqual(fs.readdirSync(temp), []);
  assert.match(textOf(await tools.call('video_export_state', {})), /^No video is being exported/);
  assert.match(textOf(await tools.call('video_export_cancel', {})), /nothing to stop/);
});

test('without Video the tools say so, each is listed under Video, and a copy that cannot start a run says that', async () => {
  const bare = await setup({ installed: false });
  for (const [name, args] of [['make_video', { items: bare.ITEMS, to: 'week.mp4' }], ['video_export_state', {}], ['video_export_cancel', {}]]) {
    const r = await bare.tools.call(name, args);
    assert.equal(r.isError, true, name);
    assert.equal(textOf(r), 'Video is not installed on this computer. Add it in Rutba Office with Add or remove apps.');
    assert.equal(TOOL_PACK[name], 'video');
    assert.ok(TOOL_LIST.find((t) => t.name === name), name);
  }
  // The pack hands over the service, started as the core says; with nothing said, it refuses plainly.
  assert.equal(typeof register({ renderLaunch: () => ({ exe: 'x' }) }).video.start, 'function');
  const none = await setup({ service: { launch: null } });
  const r = await none.tools.call('make_video', { items: none.ITEMS, to: 'week.mp4' });
  assert.equal(r.isError, true);
  assert.equal(textOf(r), 'This copy of Rutba Office cannot export a video for the AI tools.');
  assert.deepEqual(below(none.work), ['one.mp4']);
});
