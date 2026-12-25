// A hidden Chrome or Edge for the online version's tests, driven over its own
// debugging protocol so that no package is needed. Nothing appears on screen:
// it always runs headless, with a profile of its own that goes with it.

import { spawn } from 'node:child_process';
import { removeTreeAsync } from '@rutba/office-shell/electron/remove-tree';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

/** The browser on this computer, or null. */
export function findBrowser() {
  const own = process.env.RUTBA_TEST_BROWSER;
  const places = process.platform === 'win32'
    ? [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA].filter(Boolean).flatMap((d) => [path.join(d, 'Google/Chrome/Application/chrome.exe'), path.join(d, 'Microsoft/Edge/Application/msedge.exe')])
    : process.platform === 'darwin'
      ? ['/Applications/Google Chrome.app/Contents/MacOS/Google Chrome', '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge']
      : ['/usr/bin/google-chrome', '/usr/bin/google-chrome-stable', '/usr/bin/chromium', '/usr/bin/chromium-browser', '/usr/bin/microsoft-edge'];
  return [own, ...places].find((p) => p && fs.existsSync(p)) || null;
}

/** How long a page is given for one thing: a computer that is busy with other work takes ten times what a quiet one does. */
const LONGEST = 45_000;
const pause = (ms) => new Promise((r) => { setTimeout(r, ms); });
const KEYS = { F5: ['F5', 116], ArrowDown: ['ArrowDown', 40], ArrowRight: ['ArrowRight', 39], Enter: ['Enter', 13, '\r'], Escape: ['Escape', 27], Backspace: ['Backspace', 8], Delete: ['Delete', 46], End: ['End', 35], Home: ['Home', 36], Tab: ['Tab', 9] };

export async function hiddenBrowser(exe) {
  const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-online-browser-'));
  // A model it fetches for itself would be held open after it has ended, and its profile could not go.
  const child = spawn(exe, ['--headless=new', '--remote-debugging-port=0', `--user-data-dir=${profile}`, '--no-first-run', '--no-default-browser-check', '--disable-extensions', '--disable-background-networking', '--disable-component-update', '--disable-features=OptimizationGuideModelDownloading,OptimizationHints', '--disable-default-apps', '--disable-component-extensions-with-background-pages', '--disable-sync', '--disable-renderer-backgrounding', '--window-size=1400,900', 'about:blank'], { stdio: 'ignore', windowsHide: true });
  const gone = new Promise((r) => { child.once('exit', r); });
  const portFile = path.join(profile, 'DevToolsActivePort');
  let where = [];
  for (let i = 0; i < 200 && where.length < 2; i += 1) {
    await pause(50);
    try { where = fs.readFileSync(portFile, 'utf8').trim().split('\n'); } catch { /* not yet */ }
  }
  const socket = new WebSocket(`ws://127.0.0.1:${where[0]}${where[1]}`);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = () => reject(new Error('the browser did not answer')); });

  let last = 0;
  const waiting = new Map();
  const sessions = new Map();
  socket.onmessage = ({ data }) => {
    const said = JSON.parse(data);
    if (said.id) {
      const w = waiting.get(said.id);
      waiting.delete(said.id);
      if (!w) return;
      clearTimeout(w.late);
      if (said.error) w.reject(new Error(`${w.method}: ${said.error.message}`)); else w.resolve(said.result);
      return;
    }
    sessions.get(said.sessionId)?.(said.method, said.params);
  };
  const send = (method, params = {}, sessionId) => new Promise((resolve, reject) => {
    const id = ++last;
    // A tab whose process never came up answers nothing at all, and a check must not wait for it for ever.
    const late = setTimeout(() => { waiting.delete(id); reject(new Error(`${method}: the browser gave no answer in a minute`)); }, 60_000);
    waiting.set(id, { resolve, reject, method, late });
    socket.send(JSON.stringify({ id, method, params, sessionId }));
  });

  async function attach(targetId) {
    const { sessionId } = await send('Target.attachToTarget', { targetId, flatten: true });
    const go = (method, params) => send(method, params, sessionId);
    const errors = [];
    const dialogs = [];
    let chosen = null;
    let slow = 0;
    sessions.set(sessionId, (method, p) => {
      if (method === 'Runtime.exceptionThrown') errors.push(p.exceptionDetails.exception?.description || p.exceptionDetails.text);
      if (method === 'Runtime.consoleAPICalled' && p.type === 'error') errors.push(p.args.map((a) => a.value ?? a.description).join(' '));
      if (method === 'Log.entryAdded' && p.entry.level === 'error') errors.push(`${p.entry.text} ${p.entry.url || ''}`);
      if (method === 'Fetch.requestPaused') setTimeout(() => { go('Fetch.continueRequest', { requestId: p.requestId }).catch(() => {}); }, slow);
      if (method === 'Page.fileChooserOpened') chosen?.(p.backendNodeId);
      if (method === 'Page.javascriptDialogOpening') { dialogs.push(p.type); go('Page.handleJavaScriptDialog', { accept: true }).catch(() => {}); }
    });
    await Promise.all(['Page.enable', 'Runtime.enable', 'Log.enable'].map((m) => go(m)));
    // Several pages are open at once, and each is to behave as the one in front does.
    await go('Emulation.setFocusEmulationEnabled', { enabled: true });

    const page = {
      errors,
      dialogs,
      send: go,
      async eval(code) {
        const { result, exceptionDetails } = await go('Runtime.evaluate', { expression: code, awaitPromise: true, returnByValue: true, userGesture: true });
        if (exceptionDetails) throw new Error(exceptionDetails.exception?.description || exceptionDetails.text);
        return result.value;
      },
      async open(url) {
        await go('Page.navigate', { url });
        await page.until("document.readyState === 'complete'");
      },
      /** The value of the code once it is true of the page. */
      async until(code, ms = LONGEST) {
        const end = Date.now() + ms;
        let why = '';
        while (Date.now() < end) {
          try {
            const value = await page.eval(code);
            if (value) return value;
            why = '';
          } catch (err) { why = err.message; }
          await pause(60);
        }
        // RUTBA_ONLINE_PICTURES names a folder for a picture of the page as it was when the wait ran out.
        if (process.env.RUTBA_ONLINE_PICTURES) await page.picture(path.join(process.env.RUTBA_ONLINE_PICTURES, `${targetId}.png`)).catch(() => {});
        throw new Error(`waited ${ms} ms for: ${code}${why ? ` (${why})` : ''}\nthe page said: ${errors.join('\n') || 'nothing'}`);
      },
      async click(selector, { at = null, count = 1 } = {}) {
        const spot = await page.until(`(() => { const e = ${selector.startsWith('(') ? selector : `document.querySelector(${JSON.stringify(selector)})`}; if (!e) return null; e.scrollIntoView({ block: 'nearest' }); const r = e.getBoundingClientRect(); return r.width ? { x: r.x, y: r.y, w: r.width, h: r.height } : null; })()`);
        const x = spot.x + (at ? at[0] : spot.w / 2);
        const y = spot.y + (at ? at[1] : spot.h / 2);
        for (let n = 1; n <= count; n += 1) for (const type of ['mousePressed', 'mouseReleased']) await go('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: n });
      },
      /** The button or link of these words. */
      press: (words, within = 'document') => page.click(`([...${within}.querySelectorAll('button, a, [role="menuitem"]')].find((e) => e.textContent.trim() === ${JSON.stringify(words)} || e.getAttribute('aria-label') === ${JSON.stringify(words)} || e.title === ${JSON.stringify(words)}))`),
      type: (text) => go('Input.insertText', { text }),
      /** The same, key by key as fast as they can come, for a grid that starts an entry on the key. */
      async keys(text) {
        for (const key of text) await go('Input.dispatchKeyEvent', { type: 'keyDown', key, text: key });
      },
      async key(name, { ctrl = false, shift = false } = {}) {
        const [key, code, text] = KEYS[name] || [name, name.toUpperCase().charCodeAt(0)];
        const params = { key, code: KEYS[name] ? key : `Key${name.toUpperCase()}`, windowsVirtualKeyCode: code, modifiers: (ctrl ? 2 : 0) + (shift ? 8 : 0) };
        await go('Input.dispatchKeyEvent', { ...params, type: text && !ctrl ? 'keyDown' : 'rawKeyDown', text: ctrl ? undefined : text });
        await go('Input.dispatchKeyEvent', { ...params, type: 'keyUp' });
      },
      /** Does what opens the browser's file window, and gives it these files; the window itself never shows. */
      async choose(files, run) {
        await go('Page.setInterceptFileChooserDialog', { enabled: true });
        const opened = new Promise((resolve) => { chosen = resolve; });
        await run();
        const backendNodeId = await Promise.race([opened, pause(10_000)]);
        if (!backendNodeId) throw new Error('no file window was opened');
        await go('DOM.setFileInputFiles', { files, backendNodeId });
      },
      /** Holds back every request whose address matches, so long. */
      late: (urlPattern, ms) => { slow = ms; return go('Fetch.enable', { patterns: [{ urlPattern }] }); },
      /** The page as one behind another tab, or in front again. */
      inFront: (enabled) => go('Emulation.setFocusEmulationEnabled', { enabled }),
      offline: (offline) => go('Network.enable').then(() => go('Network.emulateNetworkConditions', { offline, latency: 0, downloadThroughput: -1, uploadThroughput: -1 })),
      async picture(file) {
        const { data } = await go('Page.captureScreenshot', { format: 'png' });
        fs.writeFileSync(file, Buffer.from(data, 'base64'));
      },
      /** Closes the tab, and answers when it has gone: until then its page has not said that it leaves. */
      async close() {
        await send('Target.closeTarget', { targetId });
        for (let i = 0; i < 600; i += 1) {
          const { targetInfos } = await send('Target.getTargets');
          if (!targetInfos.some((t) => t.targetId === targetId)) return;
          await pause(50);
        }
        throw new Error('the tab did not close');
      },
    };
    return page;
  }

  return {
    /** A new tab. `before` is code that runs in every page of it, ahead of the page's own. */
    async page(url, { before = null, browserContextId } = {}) {
      const { targetId } = await send('Target.createTarget', { url: 'about:blank', browserContextId });
      const page = await attach(targetId);
      if (before) await page.send('Page.addScriptToEvaluateOnNewDocument', { source: before });
      if (url) await page.open(url);
      return page;
    },
    /** Somebody else at a browser of their own: tabs that share cookies with each other and with nobody else here. */
    async person() {
      const { browserContextId } = await send('Target.createBrowserContext');
      return { page: (url, more) => this.page(url, { ...more, browserContextId }) };
    },
    async close() {
      send('Browser.close').catch(() => {});
      await Promise.race([gone, pause(15_000)]);
      if (child.exitCode === null) child.kill();
      await gone;
      socket.close();
      // Its helpers end a moment after it, with files of the profile still open: some seconds on a busy computer.
      await removeTreeAsync(profile, { retries: 100, delayMs: 100 });
    },
  };
}
