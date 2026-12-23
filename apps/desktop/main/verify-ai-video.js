// The AI tools' video tools, with the real render run behind them (video.js,
// mcp/video-tools.js). An AI app is played as in verify-ai-tools.js: Rutba
// Office's own program started as Node with the tools' entry, spoken to on
// standard input and output. It asks for a long video and stops it: nothing
// is in the folder, nothing of the run is left in the temporary folder, and
// no process of the run is left. Then a short one, a title and two seconds of
// a clip, is made to its end: the file is a video of that length, the clip is
// as it was, and its name is not taken twice. The render run is a second copy
// of Office with a profile of its own and its window on no screen. Run alone
// with RUTBA_VERIFY_ONLY=ai-video.

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn, execFile } from 'node:child_process';
import { probeMedia } from '@rutba/media/probe';
import { makeHdClip } from './verify-video-mp4.js';

/** How many processes were started with these words in their command line (null when it cannot be known). */
function startedWith(words) {
  return new Promise((resolve) => {
    if (process.platform === 'win32') {
      const ask = `@(Get-CimInstance Win32_Process | Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -like '*${words}*' }).Count`;
      execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', ask], { windowsHide: true, timeout: 40000 }, (err, out) => resolve(err ? null : Number(String(out).trim())));
    } else {
      execFile('ps', ['-A', '-o', 'args='], { timeout: 20000, maxBuffer: 16 * 1024 * 1024 }, (err, out) => resolve(err ? null : String(out).split('\n').filter((l) => l.includes(words)).length));
    }
  });
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args the run's scratch folder
 */
export async function verifyAiVideo(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const win = await open('home');
  const js = (code) => win.webContents.executeJavaScript(code);
  const folder = path.join(dir, 'ai-video');
  fs.mkdirSync(folder, { recursive: true });
  let child = null;
  let stop = async () => null;
  try {
    const clip = await makeHdClip(win.webContents, folder, { seconds: 6, name: 'clip.mp4' });
    if (!clip.file) {
      check('ai video: a clip to make a video from', false, clip.error || 'none was made');
      return;
    }
    const clipBytes = fs.readFileSync(clip.file);
    await js(`window.rutbaOffice.ai.addFolder({ path: ${JSON.stringify(folder)} }).then(() => window.rutbaOffice.ai.setMode({ mode: 'always' })).then(() => 1)`);
    const state = await js(`window.rutbaOffice.ai.state()`);
    const { command, args, env } = state.connect;
    child = spawn(command, args, { stdio: ['pipe', 'pipe', 'pipe'], env: { ...process.env, ...env } });
    let out = '';
    const waiting = new Map();
    child.stdout.on('data', (d) => {
      out += d;
      let at;
      while ((at = out.indexOf('\n')) >= 0) {
        const line = out.slice(0, at);
        out = out.slice(at + 1);
        try { const m = JSON.parse(line); waiting.get(m.id)?.(m); } catch { /* not ours */ }
      }
    });
    let id = 0;
    const ask = (method, params) => new Promise((resolve) => {
      const my = ++id;
      const timer = setTimeout(() => resolve(null), 60000);
      waiting.set(my, (m) => { clearTimeout(timer); resolve(m); });
      child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id: my, method, params })}\n`);
    });
    const call = (name, given = {}) => ask('tools/call', { name, arguments: given });
    stop = () => call('video_export_cancel');
    const said = (r) => r?.result?.content?.[0]?.text || JSON.stringify(r);
    const failed = (r) => !r?.result || r.result.isError === true;
    await ask('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'Check client', version: '1.0' } });
    // The folders of this program's runs: each names its owner, the tools' process.
    const runFolders = () => fs.readdirSync(os.tmpdir()).filter((n) => n.startsWith('rutba-video-')).map((n) => path.join(os.tmpdir(), n))
      .filter((d) => { try { return fs.readFileSync(path.join(d, 'owner'), 'utf8').trim() === String(child.pid); } catch { return false; } });

    // Three minutes of video: long enough to be stopped on the way.
    const long = await call('make_video', { items: [{ title: 'A long one' }, ...Array.from({ length: 30 }, () => ({ path: 'clip.mp4' }))], to: 'long.mp4' });
    let going = 'not asked';
    await until(async () => { going = said(await call('video_export_state')); return /^Exporting .*long\.mp4: [1-9]\d*% done/.test(going) || !/^Exporting/.test(going); }, 'the export to be on its way', 150000).catch(() => {});
    const second = await call('make_video', { items: [{ path: 'clip.mp4' }], to: 'second.mp4' });
    const during = runFolders();
    const running = during.length === 1 ? await startedWith(path.basename(during[0])) : null;
    check('ai video: make_video starts the export and answers at once, video_export_state says how far it is, nothing is in the folder meanwhile, and a second export is refused while the first runs',
      !failed(long) && /^Started the export of .*long\.mp4: 30 clips and 1 title, 3 min/.test(said(long)) && /^Exporting .*long\.mp4: [1-9]\d*% done/.test(going)
        && failed(second) && /One is made at a time/.test(said(second)) && during.length === 1 && running > 0
        && fs.readdirSync(folder).join() === 'clip.mp4',
      `${said(long).slice(0, 320)} | ${going.slice(0, 160)} | ${said(second).slice(0, 120)} | folders ${during.length}; processes ${running}; ${fs.readdirSync(folder).join()}`);

    const stopped = await call('video_export_cancel');
    const cleared = await until(() => runFolders().length === 0 || null, 'the run\u2019s folder to go', 30000).then(() => true, () => false);
    const left = during.length === 1 ? await until(async () => (await startedWith(path.basename(during[0]))) === 0 || null, 'the run\u2019s processes to go', 60000).then(() => 0, () => 'some') : 'unknown';
    const after = await call('video_export_state');
    check('ai video: video_export_cancel stops it: no half file in the folder, nothing of the run in the temporary folder, and no process of the run left',
      !failed(stopped) && /was stopped\. Nothing was put in the folder, and nothing is left running\./.test(said(stopped)) && cleared && left === 0
        && fs.readdirSync(folder).join() === 'clip.mp4' && /was stopped/.test(said(after)),
      `${said(stopped).slice(0, 200)} | folder gone ${cleared}; processes left ${left}; ${fs.readdirSync(folder).join()} | ${said(after).slice(0, 120)}`);

    // A short one, to its end: a title for a second, then the clip from its first second to its third.
    const short = await call('make_video', { items: [{ title: 'Made by an AI app', seconds: 1 }, { path: 'clip.mp4', from: 1, to: 3 }], to: 'films/short.mp4' });
    let ended = 'not asked';
    await until(async () => { ended = said(await call('video_export_state')); return !/^Exporting/.test(ended); }, 'the short video', 240000).catch(() => {});
    const file = path.join(folder, 'films', 'short.mp4');
    let info = null;
    try { info = probeMedia(new Uint8Array(fs.readFileSync(file)), { complete: true }); } catch { /* said below */ }
    const again = await call('make_video', { items: [{ path: 'clip.mp4' }], to: 'films/short.mp4' });
    const tidy = await until(() => runFolders().length === 0 || null, 'the run\u2019s folder to go', 30000).then(() => true, () => false);
    check('ai video: a short video is made to its end: a file of the length asked, a video with a picture, the clip as it was, nothing left in the temporary folder, and its name not taken a second time',
      !failed(short) && /^Made .*short\.mp4: 1 clip and 1 title, 3 s long/.test(ended) && info?.hasVideo === true && Math.abs(info.duration - 3) < 0.35
        && fs.readFileSync(clip.file).equals(clipBytes) && tidy && failed(again) && /already exists/.test(said(again))
        && fs.readdirSync(folder).sort().join() === 'clip.mp4,films' && fs.readdirSync(path.join(folder, 'films')).join() === 'short.mp4',
      `${said(short).slice(0, 260)} | ${ended.slice(0, 200)} | ${info ? `${info.duration} s, ${info.width} by ${info.height}` : 'not a video'} | tidy ${tidy} | ${said(again).slice(0, 120)}`);

    await wait(200);
    const complaints = await errorsIn(win);
    check('ai video: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('ai video: the pass ran', false, err.stack || err.message);
  } finally {
    // An export still going is stopped as an AI app would stop it, so that its run is not left to end by itself.
    if (child) await Promise.race([stop(), wait(8000)]).catch(() => {});
    if (child) child.kill();
    await js(`window.rutbaOffice.ai.setMode({ mode: 'off' }).then(() => 1, () => 1)`).catch(() => {});
    // And the folder is taken off the list, whatever happened: the next checks in this program begin with none.
    await js(`window.rutbaOffice.ai.removeFolder({ path: ${JSON.stringify(folder)} }).then(() => 1, () => 1)`).catch(() => {});
  }
}
