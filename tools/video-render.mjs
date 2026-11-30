#!/usr/bin/env node
// Render from the command line, with no window (S15, S27, S33, S39):
//
//   node tools/video-render.mjs <project.rvid> --export film.mp4
//   node tools/video-render.mjs <project.rvid> --frames 0,12.5,60 --out-dir stills
//   node tools/video-render.mjs <project.rvid> --export film.mp4 --cover 4
//   node tools/video-render.mjs --speak lines.json --out-dir voice
//
// Every path may be relative: it is taken from the folder the command is run
// in (B97). Office is started in a profile folder of its own, made for the
// run and removed after it, with its window kept off every screen and off
// the taskbar and its sound muted; it makes what was asked, as Export makes
// it, and says how it goes, one JSON line at a time on standard output:
//
//   {"event":"step","step":"sources","at":1,"of":3}
//   {"event":"progress","step":"frames","done":0.42}
//   {"event":"wrote","kind":"film","file":"D:\\films\\a.mp4","bytes":1234}
//   {"event":"end","code":"DONE","exit":0,"step":"keep","reason":null}
//
// The command ends with the exit code of the last line (docs/VIDEO-COMMAND-LINE.md):
// 0 done, 1 failed, 2 bad input, 3 stalled, 4 no encoder, 5 no picture, 6 cancelled.
// Two can run at once: each has its own profile, and Office takes no other lock.

import { spawn, execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { EXIT, USAGE, parseArgs, readSpeakList, readPronunciations, foldersFor, eventOf, bad } from './video-render-job.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const APP = path.resolve(HERE, '..', 'apps', 'desktop');

function stopLeftovers(profile) {
  if (process.platform !== 'win32') return;
  try {
    execFileSync('powershell.exe', [
      '-NoProfile', '-Command',
      `Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*${profile.replace(/'/g, "''")}*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }`,
    ], { encoding: 'utf8', timeout: 30000, windowsHide: true });
  } catch { /* nothing left */ }
}

async function main() {
  const say = (o) => process.stdout.write(`${JSON.stringify(o)}\n`);
  const endEarly = (err) => {
    const code = err?.code === 'BAD_INPUT' ? 'BAD_INPUT' : 'FAILED';
    say({ event: 'end', code, exit: EXIT[code], step: null, reason: err?.message || String(err) });
    process.exitCode = EXIT[code];
  };
  let parsed;
  try {
    parsed = parseArgs(process.argv.slice(2));
  } catch (err) {
    endEarly(err);
    return;
  }
  if (parsed.help) {
    process.stdout.write(USAGE);
    return;
  }
  const { job, run } = parsed;
  let exe;
  let args;
  try {
    if (job.project && !fs.existsSync(job.project)) throw bad(`There is no project at ${job.project}.`);
    if (job.speak) {
      if (!fs.existsSync(job.speak.file)) throw bad(`There is no list of lines at ${job.speak.file}.`);
      job.speak.lines = readSpeakList(job.speak.file, undefined, { voice: job.speak.voice, speakers: job.speak.speakers });
      // The person's pronunciation list, as exported from Voices and languages: this run's profile is new and has none (S32).
      if (job.speak.pronunciationsFile) {
        if (!fs.existsSync(job.speak.pronunciationsFile)) throw bad(`There is no pronunciation list at ${job.speak.pronunciationsFile}.`);
        job.pronunciations = readPronunciations(job.speak.pronunciationsFile);
      }
    }
    if (run.office) {
      if (!fs.existsSync(run.office)) throw bad(`There is no Rutba Office at ${run.office}.`);
      exe = run.office;
      args = [];
    } else {
      if (!fs.existsSync(path.join(APP, 'build', 'out', 'preload.cjs'))) throw bad('This source tree has not been built: run node build/bundle.js in apps/desktop first.');
      const { default: electron } = await import('electron');
      if (typeof electron !== 'string' || !fs.existsSync(electron)) throw bad('Electron is not installed in this source tree.');
      exe = electron;
      args = [APP];
    }
    for (const d of foldersFor(job)) fs.mkdirSync(d, { recursive: true });
  } catch (err) {
    endEarly(err);
    return;
  }

  const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-render-'));
  const jobFile = path.join(profile, 'job.json');
  fs.writeFileSync(jobFile, JSON.stringify(job));
  const env = { ...process.env, RUTBA_OFFICE_TRAY: '0', RUTBA_WINDOW_DISPLAY: 'offscreen' };
  // Set, it would start Electron as Node, not as Office.
  delete env.ELECTRON_RUN_AS_NODE;
  const child = spawn(exe, [...args, `--user-data-dir=${profile}`, `--render=${jobFile}`], { env, stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true });

  let ended = null;
  let last = Date.now();
  let lastStep = null;
  const take = (stream, isErr) => {
    let rest = '';
    stream.on('data', (chunk) => {
      rest += chunk.toString('utf8');
      const lines = rest.split(/\r?\n/);
      rest = lines.pop();
      for (const line of lines) {
        const ev = eventOf(line);
        if (ev) {
          last = Date.now();
          if (ev.step) lastStep = ev.step;
          if (ev.event === 'end') {
            if (ended) continue;
            ended = ev;
          }
          say(ev);
        } else if (run.verbose && line.trim()) process.stderr.write(`${isErr ? '[office:err]' : '[office]'} ${line}\n`);
      }
    });
  };
  take(child.stdout, false);
  take(child.stderr, true);

  // Office that has said nothing for this long has stopped: the run ends as a stall, saying where.
  const quiet = setInterval(() => {
    if (ended || Date.now() - last < run.quietMs) return;
    ended = { event: 'end', code: 'STALLED', exit: EXIT.STALLED, step: lastStep, reason: `Office said nothing for ${Math.round(run.quietMs / 1000)} seconds${lastStep ? ` at the step "${lastStep}"` : ''}.` };
    say(ended);
    try { child.kill(); } catch { /* already gone */ }
  }, 1000);
  const stop = () => {
    if (!ended) {
      ended = { event: 'end', code: 'CANCELLED', exit: EXIT.CANCELLED, step: lastStep, reason: 'The run was stopped.' };
      say(ended);
    }
    try { child.kill(); } catch { /* already gone */ }
  };
  process.once('SIGINT', stop);
  process.once('SIGTERM', stop);

  const code = await new Promise((resolve) => {
    child.once('error', (err) => resolve({ error: err }));
    child.once('exit', (c) => resolve({ code: c }));
  });
  clearInterval(quiet);
  if (!ended) {
    ended = { event: 'end', code: 'FAILED', exit: EXIT.FAILED, step: lastStep, reason: code.error ? `Office could not be started: ${code.error.message}` : `Office ended with code ${code.code} before it said how the run ended.` };
    say(ended);
  }
  stopLeftovers(profile);
  for (let i = 0; i < 5; i++) {
    try {
      fs.rmSync(profile, { recursive: true, force: true });
      break;
    } catch {
      await new Promise((r) => setTimeout(r, 400));
    }
  }
  process.exitCode = Number.isInteger(ended.exit) ? ended.exit : EXIT.FAILED;
}

if (process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href) main();
