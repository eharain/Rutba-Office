// Render from the command line with no window (S15): the command's words
// made into a job, every relative path taken from the folder it is run in
// (B97); the job checked by the main process and run in Video's hidden
// window, its lines passed on and its exit code the run's. The figures
// written beside a film (S27), and where stills and a cover go (S39).

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { parseArgs, readSpeakList, readPronunciations, foldersFor, eventOf, EXIT, USAGE } from '../tools/video-render-job.mjs';
import { pronunciationsToText } from '@rutba/office-shell/speech-text';
import { renderJobFrom, readRenderJob, renderLine, startRender, RENDER_MARK } from '../apps/desktop/main/render-run.js';
import { soundLevels, filmFigures, figuresPath, stillFiles, stillStamp, coverFile, pickVoice, EXIT_CODES } from '../apps/desktop/renderer/apps/video/export-steps.js';

const here = path.join(os.tmpdir(), 'films here');

test('every relative path is taken from the folder the command is run in (B97)', () => {
  const { job } = parseArgs(['intro.rvid', '--export', 'out/intro.mp4', '--frames', '0, 2.5,10', '--out-dir', 'stills', '--format', 'jpeg', '--cover', '4', '--preset', 'youtube', '--quality=medium', '--from', '1', '--to', '20'], here);
  assert.equal(job.project, path.resolve(here, 'intro.rvid'));
  assert.equal(job.export.to, path.resolve(here, 'out', 'intro.mp4'));
  assert.deepEqual(job.frames, { times: [0, 2.5, 10], dir: path.resolve(here, 'stills'), kind: 'jpg' });
  assert.deepEqual(job.cover, { at: 4 });
  assert.deepEqual(job.range, { from: 1, to: 20 });
  assert.equal(job.preset, 'youtube');
  assert.equal(job.quality, 'medium');
  // A whole path is kept as it is.
  const whole = path.resolve(os.tmpdir(), 'elsewhere', 'a.mp4');
  assert.equal(parseArgs(['a.rvid', '--export', whole], here).job.export.to, whole);
  assert.deepEqual(foldersFor(job), [path.resolve(here, 'out'), path.resolve(here, 'stills')]);
});

test('a command that cannot be done says why, as bad input', () => {
  const refused = (argv, words) => assert.throws(() => parseArgs(argv, here), (err) => err.code === 'BAD_INPUT' && words.test(err.message), words.source);
  refused(['a.rvid'], /Nothing to make/);
  refused(['--export', 'a.mp4'], /Name the project/);
  refused(['a.rvid', '--frames', '1,x', '--out-dir', 'o'], /number of seconds/);
  refused(['a.rvid', '--frames', '1'], /--out-dir/);
  refused(['a.rvid', '--cover', '3'], /beside the film/);
  refused(['a.rvid', '--export'], /needs a value/);
  refused(['a.rvid', '--export', '--frames'], /needs a value/);
  refused(['a.rvid', '--export', 'a.mp4', '--quality', 'best'], /high, medium or low/);
  refused(['a.rvid', '--export', 'a.mp4', '--from', '9', '--to', '3'], /after --from/);
  refused(['a.rvid', '--export', 'a.mp4', '--loud'], /not an option/);
  refused(['a.rvid', 'b.rvid', '--export', 'a.mp4'], /One project at a time/);
  assert.equal(parseArgs(['--help']).help, true);
  // Spoken lines need no project.
  assert.deepEqual(parseArgs(['--speak', 'lines.json', '--out-dir', 'voice'], here).job, { speak: { file: path.resolve(here, 'lines.json'), dir: path.resolve(here, 'voice') } });
});

test('the lines to speak: a voice each, or one for all, and a file name each', () => {
  const read = (o) => () => JSON.stringify(o);
  assert.deepEqual(readSpeakList('x', read([{ text: 'Hello.', voice: 'en-GB-a' }, 'Two.', { text: 'Three.', name: 'end.wav' }])), [
    { text: 'Hello.', voice: 'en-GB-a', name: 'line-001' },
    { text: 'Two.', voice: null, name: 'line-002' },
    { text: 'Three.', voice: null, name: 'end' },
  ]);
  assert.equal(readSpeakList('x', read({ voice: 'ur-a', lines: ['Salaam.'] }))[0].voice, 'ur-a');
  assert.throws(() => readSpeakList('x', read([])), (err) => err.code === 'BAD_INPUT');
  assert.throws(() => readSpeakList('x', read([{ text: ' ' }])), /no text/);
  assert.throws(() => readSpeakList('x', read([{ text: 'a', name: 'n' }, { text: 'b', name: 'N' }])), /Two lines/);
  assert.throws(() => readSpeakList('x', read([{ text: 'a', name: 'a/b' }])), /cannot be a file/);
  assert.throws(() => readSpeakList('x', () => '{not json'), /could not be read/);
});

test('only the run\'s own lines are passed on', () => {
  assert.deepEqual(eventOf('{"event":"step","step":"mix"}\r'), { event: 'step', step: 'mix' });
  assert.equal(eventOf('[packs] video loaded'), null);
  assert.equal(eventOf('{"no":"event"}'), null);
  assert.equal(eventOf('{broken'), null);
  // The launcher's exit codes are the window's.
  assert.deepEqual(EXIT, EXIT_CODES);
});

test('the main process takes the job from its flag and checks it before any window', () => {
  assert.equal(renderJobFrom(['electron', 'app', '--render="/tmp/job one.json"']), '/tmp/job one.json');
  assert.equal(renderJobFrom(['electron', 'app']), null);
  const project = path.resolve(here, 'a.rvid');
  const files = new Set([project]);
  const check = (job) => readRenderJob('job.json', { read: () => JSON.stringify(job), exists: (p) => files.has(p) });
  const film = path.resolve(here, 'a.mp4');
  assert.equal(check({ project, export: { to: film } }).export.to, film);
  const refused = (job, words) => assert.throws(() => check(job), (err) => err.code === 'BAD_INPUT' && words.test(err.message), words.source);
  refused({ project: 'a.rvid', export: { to: film } }, /whole path/);
  refused({ project: path.resolve(here, 'gone.rvid'), export: { to: film } }, /no project/);
  refused({ project, export: { to: 'a.mp4' } }, /film to write/);
  refused({ project, frames: { times: [-1], dir: here } }, /no times/);
  refused({ project }, /asks for nothing/);
  refused({ speak: { lines: [], dir: here } }, /no lines/);
  assert.throws(() => readRenderJob('job.json', { read: () => '{' }), /could not be read/);
  assert.deepEqual(renderLine(`${RENDER_MARK}{"event":"end","exit":0}`), { event: 'end', exit: 0 });
  assert.equal(renderLine('something else'), null);
});

function fakeRun(job, { gone = false } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'render-run-'));
  const jobFile = path.join(dir, 'job.json');
  fs.writeFileSync(jobFile, JSON.stringify(job));
  const contents = new EventEmitter();
  const opened = [];
  const windows = { open: (o) => { opened.push(o); return gone ? null : { webContents: contents }; } };
  const said = [];
  let exit = null;
  const done = new Promise((resolve) => {
    startRender({ windows, jobFile, write: (s) => said.push(JSON.parse(s)), exit: (code) => { exit = code; resolve(); } });
  });
  return { contents, opened, said, done, exitCode: () => exit, dir };
}

test('the run opens Video hidden with the job, passes on its lines and ends with its exit code', async () => {
  const project = path.join(os.tmpdir(), `render-run-${process.pid}.rvid`);
  fs.writeFileSync(project, 'x');
  try {
    const run = fakeRun({ project, export: { to: path.resolve(here, 'a.mp4') } });
    assert.equal(run.opened[0].app, 'video');
    assert.equal(JSON.parse(run.opened[0].query.render).project, project);
    // Either of Electron's ways of handing over the console's words.
    run.contents.emit('console-message', { message: `${RENDER_MARK}{"event":"step","step":"sources","at":1,"of":2}` });
    run.contents.emit('console-message', {}, 1, 'an ordinary message');
    run.contents.emit('console-message', {}, 1, `${RENDER_MARK}{"event":"end","code":"STALLED","exit":3,"step":"mix"}`);
    await run.done;
    assert.equal(run.exitCode(), 3);
    assert.deepEqual(run.said.map((l) => l.event), ['start', 'step', 'end']);
    fs.rmSync(run.dir, { recursive: true, force: true });

    const crashed = fakeRun({ project, export: { to: path.resolve(here, 'a.mp4') } });
    crashed.contents.emit('render-process-gone', {}, { reason: 'oom' });
    await crashed.done;
    assert.equal(crashed.exitCode(), 1);
    assert.match(crashed.said.at(-1).reason, /oom/);
    fs.rmSync(crashed.dir, { recursive: true, force: true });
  } finally {
    fs.rmSync(project, { force: true });
  }
  const badJob = fakeRun({ project: 'relative.rvid', export: { to: 'a.mp4' } });
  await badJob.done;
  assert.equal(badJob.exitCode(), 2);
  assert.equal(badJob.opened.length, 0, 'no window for a job that cannot be done');
  fs.rmSync(badJob.dir, { recursive: true, force: true });
});

test('a film\'s figures: length, size, frame, and its sound\'s length and level (S27)', () => {
  const full = new Float32Array([0, 1, -1, 0]);
  assert.deepEqual(soundLevels([full]), { peakDb: 0, rmsDb: -3 });
  assert.deepEqual(soundLevels([new Float32Array([0.5, -0.5]), new Float32Array([0.5, -0.5])]), { peakDb: -6, rmsDb: -6 });
  assert.deepEqual(soundLevels([new Float32Array(8)]), { peakDb: null, rmsDb: null });
  const out = { duration: 61.5, size: 1000, fast: true, hardware: true, codec: 'avc1.640028', audio: 'mp4a.40.2', frame: { width: 1920, height: 1080, fps: 30 }, heard: { seconds: 61.4999, peakDb: -1.2, rmsDb: -18.4 } };
  const film = path.join(here, 'intro.mp4');
  assert.deepEqual(filmFigures({ film, out, size: 1234 }), {
    film: 'intro.mp4', seconds: 61.5, bytes: 1234, width: 1920, height: 1080, fps: 30, video: 'avc1.640028', hardware: true,
    audio: { codec: 'mp4a.40.2', seconds: 61.5, peakDb: -1.2, rmsDb: -18.4 },
  });
  assert.equal(filmFigures({ film, out: { duration: 2, size: 9, fast: false } }).audio, null);
  assert.equal(figuresPath(film), path.join(here, 'intro.figures.json'));
});

test('stills are named after the project and their time; a cover goes beside the film (S39)', () => {
  assert.equal(stillStamp(12.5), '00012.500');
  const dir = path.join(here, 'stills');
  assert.deepEqual(stillFiles({ times: [0, 61.25], dir, name: 'intro', kind: 'jpg' }).map((s) => path.basename(s.file)), ['intro-00000.000.jpg', 'intro-00061.250.jpg']);
  assert.equal(path.dirname(stillFiles({ times: [1], dir: `${dir}${path.sep}`, name: 'a' })[0].file), dir);
  assert.equal(coverFile({ cover: { at: 3 }, film: path.join(here, 'intro.mp4') }), path.join(here, 'intro.cover.jpg'));
  assert.equal(coverFile({ cover: { at: 3, kind: 'png' }, project: path.join(here, 'intro.rvid') }), path.join(here, 'intro.cover.png'));
  assert.equal(coverFile({ cover: { at: 3, to: path.join(here, 'thumb.png') } }), path.join(here, 'thumb.png'));
});

test('the Video window runs a render job when it is opened with one, and nothing else', () => {
  const index = fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/index.js', import.meta.url), 'utf8');
  assert.match(index, /get\('render'\)[\s\S]{0,400}runRenderJob\(\{ shell, media, job \}\)[\s\S]{0,300}return;/);
  assert.match(index, /writeBesideFilm\(docRef\.current, shell, target, out, \{ range \}\)/);
  const main = fs.readFileSync(new URL('../apps/desktop/main/main.js', import.meta.url), 'utf8');
  // Kept off every screen and silent, with no box on the screen, no Home window and no updater.
  assert.match(main, /if \(RENDER_JOB\) \{\s*\/\/[^\n]*\n\s*process\.env\.RUTBA_WINDOW_DISPLAY = 'offscreen';/);
  assert.match(main, /appendSwitch\('mute-audio'\)/);
  assert.match(main, /dialog\.showErrorBox = told;/);
  assert.match(main, /startsQuiet: \(argv\) => Boolean\(RENDER_JOB\)/);
  assert.match(main, /startRender\(\{\s*windows,\s*jobFile: RENDER_JOB,[\s\S]{0,400}?\}\);\s*return undefined;/);
});

test('spoken lines: a voice each or one for all, a speed, and the pronunciation list handed in (S33, S32)', () => {
  const { job } = parseArgs(['--speak', 'lines.json', '--out-dir', 'voice', '--voice', 'en-GB-a', '--pronunciations', 'words.txt'], here);
  assert.equal(job.speak.voice, 'en-GB-a');
  assert.equal(job.speak.pronunciationsFile, path.resolve(here, 'words.txt'));
  assert.throws(() => parseArgs(['a.rvid', '--export', 'a.mp4', '--voice', 'x'], here), /for --speak/);
  const lines = readSpeakList('x', () => JSON.stringify([{ text: 'One.' }, { text: 'Two.', voice: 'ur-a', speed: 1.25 }]), { voice: 'en-GB-a' });
  assert.deepEqual(lines, [{ text: 'One.', voice: 'en-GB-a', name: 'line-001' }, { text: 'Two.', voice: 'ur-a', name: 'line-002', speed: 1.25 }]);
  assert.throws(() => readSpeakList('x', () => JSON.stringify([{ text: 'a', speed: 9 }])), /0\.75 to 2/);
  // The list as Voices and languages exports it, or as JSON.
  const text = pronunciationsToText([{ word: 'Rutba', say: 'Root ba', matchCase: true }, { word: 'GIF', say: 'jiff' }]);
  assert.deepEqual(readPronunciations('w.txt', () => `\uFEFF${text}`), [{ word: 'Rutba', say: 'Root ba', matchCase: true }, { word: 'GIF', say: 'jiff', matchCase: false }]);
  assert.deepEqual(readPronunciations('w.json', () => ' [{"word":"SQL","say":"sequel"}]'), [{ word: 'SQL', say: 'sequel', matchCase: false }]);
  assert.throws(() => readPronunciations('w.json', () => '[nope'), (err) => err.code === 'BAD_INPUT');
  assert.throws(() => readPronunciations('gone.txt', () => { throw new Error('no such file'); }), /could not be read/);
});

test('the main process gives the run\'s profile the pronunciation list before the window speaks', async () => {
  const lines = [{ text: 'Hello.', name: 'line-001', voice: null }];
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'render-speak-'));
  const jobFile = path.join(dir, 'job.json');
  const list = [{ word: 'Rutba', say: 'Root ba', matchCase: false }];
  fs.writeFileSync(jobFile, JSON.stringify({ speak: { lines, dir }, pronunciations: list }));
  const order = [];
  const contents = new EventEmitter();
  const windows = { open: () => { order.push('window'); return { webContents: contents }; } };
  let exit = null;
  const done = new Promise((resolve) => startRender({ windows, jobFile, write: () => {}, onJob: (job) => order.push(['job', job.pronunciations]), exit: (c) => { exit = c; resolve(); } }));
  contents.emit('console-message', { message: `${RENDER_MARK}{"event":"end","code":"DONE","exit":0}` });
  await done;
  assert.deepEqual(order, [['job', list], 'window']);
  assert.equal(exit, 0);
  fs.rmSync(dir, { recursive: true, force: true });
  assert.throws(() => readRenderJob('j', { read: () => JSON.stringify({ speak: { lines: [{ text: 'a', name: 'a/b' }], dir } }) }), /name that can be/);
  const main = fs.readFileSync(new URL('../apps/desktop/main/main.js', import.meta.url), 'utf8');
  assert.match(main, /onJob: \(job\) => \{ if \(Array\.isArray\(job\.pronunciations\)\) stores\.settings\.set\(PRONUNCIATIONS_KEY, job\.pronunciations\); \}/);
});

test('a line names a voice by its id or name; none named is the first; a name no voice has is bad input', () => {
  const voices = [{ id: 'en-GB-a', name: 'Amy (British)', language: 'en' }, { id: 'ur-PK-b', name: 'Bilal', language: 'ur' }];
  assert.equal(pickVoice(voices, null).id, 'en-GB-a');
  assert.equal(pickVoice(voices, 'ur-PK-b').id, 'ur-PK-b');
  assert.equal(pickVoice(voices, 'bilal').id, 'ur-PK-b');
  assert.equal(pickVoice(voices, 'EN-gb-A').id, 'en-GB-a');
  assert.throws(() => pickVoice(voices, 'Zed'), (err) => err.code === 'BAD_INPUT' && /en-GB-a, ur-PK-b/.test(err.message));
  assert.throws(() => pickVoice([], null), /No voice is added/);
  const job = fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/render-job.js', import.meta.url), 'utf8');
  // Each line a wav of its own, made as Video's Spoken lines make one, under the speech step's deadline.
  assert.match(job, /runStep\('speak'[\s\S]{0,200}makeLine\(shell, \{ text: line\.text, voice: voice\.id/);
  assert.match(job, /wavBytes\(sound\.samples, sound\.rate\)/);
});

test('the tall version from the command line: --preset vertical, and --focus where a picture is cropped round (S5)', () => {
  const { job } = parseArgs(['wide.rvid', '--export', 'tall.mp4', '--preset', 'vertical', '--focus', '80%,30%'], here);
  assert.equal(job.preset, 'vertical');
  assert.deepEqual(job.focus, { x: 0.8, y: 0.3 });
  assert.deepEqual(parseArgs(['wide.rvid', '--frames', '1', '--out-dir', 'o', '--focus=0.25'], here).job.focus, { x: 0.25, y: 0.5 });
  for (const words of [['wide.rvid', '--export', 'a.mp4', '--focus', 'left'], ['wide.rvid', '--export', 'a.mp4', '--focus', '150,20']]) {
    assert.throws(() => parseArgs(words, here), (err) => err.code === 'BAD_INPUT' && /--focus is a point/.test(err.message));
  }
  assert.throws(() => parseArgs(['--speak', 'l.json', '--out-dir', 'o', '--focus', '0.5'], here), /--focus is for a project/);
  // The main process checks it as well; the window gives it to every picture with none of its own.
  const project = path.resolve(here, 'a.rvid');
  const check = (focus) => readRenderJob('job.json', { read: () => JSON.stringify({ project, export: { to: path.resolve(here, 'a.mp4') }, focus }), exists: () => true });
  assert.deepEqual(check({ x: 0.8, y: 0.3 }).focus, { x: 0.8, y: 0.3 });
  assert.throws(() => check({ x: 2, y: 0 }), /focus is not a point/);
  const runner = fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/render-job.js', import.meta.url), 'utf8');
  assert.match(runner, /const doc = job\.focus \? focusAll\(read\.doc, job\.focus\) : read\.doc;/);
});

test('several cuts in one Export from the command line: --cuts project, usual or some by name (S40)', () => {
  const at = (argv) => parseArgs(argv, here).job;
  assert.deepEqual(at(['launch.rvid', '--export', 'out/launch.mp4', '--cuts', 'project']).cuts, { from: 'project' });
  assert.deepEqual(at(['launch.rvid', '--export', 'out/launch.mp4', '--cuts=Usual', '--cover', '4']).cuts, { from: 'usual' });
  assert.deepEqual(at(['launch.rvid', '--export', 'launch.mp4', '--cuts', 'Silent, Tall ,']).cuts, { from: 'project', names: ['Silent', 'Tall'] });
  const refused = (argv, words) => assert.throws(() => parseArgs(argv, here), (err) => err.code === 'BAD_INPUT' && words.test(err.message), words.source);
  refused(['launch.rvid', '--frames', '1', '--out-dir', 'o', '--cuts', 'project'], /give --export too/);
  refused(['launch.rvid', '--export', 'a.mp4', '--cuts', 'usual', '--preset', 'vertical'], /its own size and length/);
  refused(['launch.rvid', '--export', 'a.mp4', '--cuts', 'usual', '--from', '2'], /its own size and length/);
  refused(['launch.rvid', '--export', 'a.mp4', '--cuts', 'usual', '--cover', '2', '--cover-to', 'c.jpg'], /beside its own cut/);
  refused(['launch.rvid', '--export', 'a.mp4', '--cuts', ' , '], /project, usual, or the names/);
  refused(['launch.rvid', '--export', 'a.mp4', '--cuts'], /needs a value/);
  // The help says how to ask for it.
  assert.match(USAGE, /--cuts <which>[\s\S]*project[\s\S]*usual[\s\S]*"Silent,Tall"/);
  // The main process checks the job's cuts as well.
  const project = path.resolve(here, 'a.rvid');
  const check = (job) => readRenderJob('job.json', { read: () => JSON.stringify({ project, ...job }), exists: () => true });
  const film = { to: path.resolve(here, 'a.mp4') };
  assert.deepEqual(check({ export: film, cuts: { from: 'project', names: ['Tall'] } }).cuts, { from: 'project', names: ['Tall'] });
  assert.throws(() => check({ frames: { times: [1], dir: here }, cuts: { from: 'usual' } }), /beside a film/);
  assert.throws(() => check({ export: film, cuts: { from: 'all' } }), /not project, usual, or a list of names/);
  assert.throws(() => check({ export: film, cuts: { from: 'project', names: [] } }), /not project, usual, or a list of names/);
  // The window's job runs each cut as Export's Several cuts does, from the same list, a cover each.
  const runner = fs.readFileSync(new URL('../apps/desktop/renderer/apps/video/render-job.js', import.meta.url), 'utf8');
  assert.match(runner, /const cuts = job\.export && job\.cuts \? cutsForJob\(doc, job\.cuts\) : null;/);
  assert.match(runner, /exportCuts\(doc, cuts, job\.export\.to, format\.ext,/);
  assert.match(runner, /if \(job\.cover && !cuts\)/);
  assert.match(runner, /if \(cutsFailed\) \{/);
});
