// Windows.
//
// One BrowserWindow per open document, which is what people expect from an
// office suite: two spreadsheets side by side, a message open next to the
// message list. The window is frameless everywhere and draws its own caption,
// because a ribbon that starts below a native title bar wastes the one strip of
// vertical space a document editor cannot spare. On macOS the traffic lights
// stay native and inset, since replacing those is a fight nobody wins.
//
// Window position and size are remembered per app, not per document: reopening
// a spreadsheet should land where your spreadsheets live. A window opened
// beside another (Mail's message and draft windows) takes its place from that
// one, and leaves what is remembered alone (beside.js).

import { app, BrowserWindow, screen, nativeTheme } from 'electron';
import path from 'node:path';
import { SCHEME, encodePath, releaseBlobsOf } from './protocol.js';
import { grantPlace } from './grants.js';
import { taskbarTile } from './taskbar-tile.js';
import { besidePlace } from './beside.js';

const isMac = process.platform === 'darwin';

/** Whether two paths name one file; on Windows the case of the letters does not count. */
const sameFile = (a, b) => {
  const [x, y] = [path.resolve(a), path.resolve(b)];
  return process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y;
};

/** Default geometry per app — a mail client and a picture viewer want different rooms. */
const GEOMETRY = {
  home: { width: 1280, height: 840, minWidth: 900, minHeight: 560 },
  mail: { width: 1440, height: 900, minWidth: 1000, minHeight: 600 },
  word: { width: 1280, height: 900, minWidth: 820, minHeight: 560 },
  sheets: { width: 1440, height: 900, minWidth: 900, minHeight: 560 },
  slides: { width: 1400, height: 880, minWidth: 900, minHeight: 600 },
  pictures: { width: 1280, height: 860, minWidth: 720, minHeight: 520 },
  image: { width: 1360, height: 900, minWidth: 900, minHeight: 620 },
  video: { width: 1400, height: 880, minWidth: 900, minHeight: 600 },
  recorder: { width: 1360, height: 860, minWidth: 980, minHeight: 600 },
  broadcast: { width: 1440, height: 900, minWidth: 1040, minHeight: 640 },
  talk: { width: 1100, height: 760, minWidth: 760, minHeight: 520 },
  base: { width: 1280, height: 820, minWidth: 820, minHeight: 540 },
  pdf: { width: 1280, height: 880, minWidth: 760, minHeight: 520 },
  calendar: { width: 1360, height: 860, minWidth: 900, minHeight: 560 },
  contacts: { width: 1180, height: 760, minWidth: 820, minHeight: 520 },
};

export function createWindowManager({ stores, preloadPath, iconPath, appIcons = {}, appNames = {}, appUserModelId = null, relaunchArgs = () => [], resolveApp = null, onWindowEvent, confirmClose, onOpenApps = null }) {
  /** @type {Map<number, { app: string, file: string|null, dirty: boolean, name: string, closing: boolean }>} */
  const meta = new Map();
  // The apps with a window open, told as they change (the other profiles' menus say which are open).
  const tellOpenApps = () => onOpenApps?.([...new Set([...meta.values()].filter((m) => !m.presenter).map((m) => m.app))]);
  let focusTick = 0;
  const tiles = new Map();

  function savedBounds(appKey) {
    const saved = stores.settings.get(`window.${appKey}`, null);
    if (!saved) return null;
    // A monitor that has gone away must not strand a window off-screen.
    const areas = screen.getAllDisplays().map((d) => d.workArea);
    const visible = areas.some(
      (a) =>
        saved.x + saved.width > a.x + 40 &&
        saved.x < a.x + a.width - 40 &&
        saved.y + saved.height > a.y &&
        saved.y < a.y + a.height - 40
    );
    return visible ? saved : null;
  }

  function rememberBounds(win, appKey) {
    if (!win || win.isDestroyed() || win.isMinimized() || meta.get(win.id)?.beside) return;
    const b = win.getBounds();
    stores.settings.set(`window.${appKey}`, { ...b, maximized: win.isMaximized() });
  }

  function urlFor({ app: appKey, file, query }) {
    const params = new URLSearchParams({ app: appKey || 'home' });
    if (file) params.set('file', file);
    // The language chosen in the app menu, which the window settles before
    // it loads anything (renderer/language.js); none, and it takes the system's.
    const lang = stores.settings.get('language', null);
    if (lang) params.set('lang', String(lang));
    // And the digits its numbers are written in, where the setting names them.
    const digits = stores.settings.get('digits', null);
    if (digits) params.set('digits', String(digits));
    for (const [k, v] of Object.entries(query || {})) if (v != null) params.set(k, String(v));
    return `${SCHEME}://app/index.html?${params.toString()}`;
  }

  /** The largest display that is not the primary one, or null when there is only the one. */
  function secondaryDisplay() {
    const primary = screen.getPrimaryDisplay();
    const others = screen.getAllDisplays().filter((d) => d.id !== primary.id);
    if (!others.length) return null;
    return others.sort((a, b) => b.workArea.width * b.workArea.height - a.workArea.width * a.workArea.height)[0];
  }

  /**
   * A spot to the right of every display: on no screen, in nobody's way, and
   * still rendered and typed into — Chromium's occlusion tracker is told not
   * to count it as hidden (office-shell main.js). A check run puts its
   * windows here so that nobody at the machine closes the stack by hand,
   * which took two runs with it, and so that the windows never take the
   * keyboard from whoever is working.
   */
  function offscreenOrigin() {
    const right = Math.max(...screen.getAllDisplays().map((d) => d.bounds.x + d.bounds.width));
    return { x: right + 100, y: 100 };
  }

  // Above the primary display rather than beyond the row: a window is sized
  // against the display nearest it, and the one at the end of a row can be
  // the small one — at a forced device scale of two it is 960x540 logical,
  // and a 1440x900 capture window came back clamped to it. The primary is
  // the largest display there is, so a window above it keeps its size.
  function aboveOrigin(height) {
    const p = screen.getPrimaryDisplay().bounds;
    return { x: p.x + 100, y: p.y - height - 100 };
  }

  /** The place for a window opened from `opener`: a step off it, at its own size, or the size it goes back to when it fills the screen. */
  function placeBeside(opener, geo) {
    const filled = opener.isMaximized() || opener.isFullScreen();
    const at = opener.getBounds();
    return besidePlace({
      from: at,
      size: filled ? opener.getNormalBounds() : at,
      least: { width: geo.minWidth, height: geo.minHeight },
      area: workAreaFor(opener),
      taken: BrowserWindow.getAllWindows().filter((w) => isOwnWindow(w) && w !== opener).map((w) => w.getNormalBounds()),
    });
  }

  function create({ app: asked = 'home', file = null, query: askedQuery = null, parentId = null, besideId = null } = {}) {
    // A window is never made for an app that is not installed (docs/APP-PACKS.md):
    // the host says which installed app opens the file instead, or the launcher, told which app to add.
    const resolved = resolveApp ? resolveApp({ app: asked, file, query: askedQuery }) : null;
    const appKey = resolved?.app || asked;
    const query = resolved?.query ? { ...(askedQuery || {}), ...resolved.query } : askedQuery;

    const geo = GEOMETRY[appKey] || GEOMETRY.home;
    const saved = savedBounds(appKey);
    const dark = nativeTheme.shouldUseDarkColors;
    // A capture harness can ask for a room of its own size — a page-tall
    // window for a rendering comparison — without touching the saved bounds.
    const forced = /^(\d+)x(\d+)$/.exec(process.env.RUTBA_WINDOW_SIZE || '');
    // A check harness opens twenty windows in five minutes. On the display
    // somebody is working at, that is a stack to close by hand — and closing
    // it takes the checks with it. When there is a second display the
    // harness asks for it, and the windows keep out of the way. The window is
    // created there rather than moved there: a move between displays of
    // different scale factors rescales the window once on the way.
    const away = process.env.RUTBA_WINDOW_DISPLAY === 'secondary' ? secondaryDisplay() : null;
    const wanted = {
      width: forced ? Number(forced[1]) : saved?.width ?? geo.width,
      height: forced ? Number(forced[2]) : saved?.height ?? geo.height,
    };
    const hidden = process.env.RUTBA_WINDOW_DISPLAY === 'offscreen' ? offscreenOrigin()
      : process.env.RUTBA_WINDOW_DISPLAY === 'above' ? aboveOrigin(wanted.height)
      : null;
    const size = away
      ? { width: Math.min(wanted.width, away.workArea.width), height: Math.min(wanted.height, away.workArea.height) }
      : wanted;

    // A step off the window it is opened from. A capture's window keeps the size and the spot asked for it.
    const opener = besideId ? BrowserWindow.fromId(besideId) : null;
    const beside = Boolean(opener && !opener.isDestroyed());
    const place = beside && !forced && process.env.RUTBA_WINDOW_DISPLAY !== 'above' ? placeBeside(opener, geo) : null;

    const win = new BrowserWindow({
      width: place ? place.width : size.width,
      height: place ? place.height : size.height,
      x: place ? place.x : hidden ? hidden.x : away ? away.workArea.x + Math.floor((away.workArea.width - size.width) / 2) : saved?.x,
      y: place ? place.y : hidden ? hidden.y : away ? away.workArea.y + Math.floor((away.workArea.height - size.height) / 2) : saved?.y,

      minWidth: place ? Math.min(geo.minWidth, place.width) : geo.minWidth,
      minHeight: place ? Math.min(geo.minHeight, place.height) : geo.minHeight,
      show: false,
      skipTaskbar: Boolean(hidden),
      backgroundColor: dark ? '#161719' : '#f3f3f5',
      icon: appIcons[appKey] || iconPath,
      title: 'Rutba Office',
      autoHideMenuBar: true,
      frame: false,
      titleBarStyle: isMac ? 'hiddenInset' : 'hidden',
      trafficLightPosition: isMac ? { x: 14, y: 16 } : undefined,
      parent: parentId ? BrowserWindow.fromId(parentId) ?? undefined : undefined,
      webPreferences: {
        preload: preloadPath,
        contextIsolation: true,
        sandbox: true,
        nodeIntegration: false,
        webviewTag: false,
        spellcheck: true,
        plugins: true, // Chromium's PDF viewer, for previewing what we export
        backgroundThrottling: false,
      },
    });

    // A presenter window is marked, so a show going full screen can keep off its screen.
    meta.set(win.id, { app: appKey, file, dirty: false, name: '', closing: false, presenter: query?.presenter != null, beside, usedAt: 0 });
    tellOpenApps();
    // When it was last in front, so Side by Side can pair a window with the one used before it.
    win.on('focus', () => { const m = meta.get(win.id); if (m) m.usedAt = ++focusTick; });
    // A window a check run keeps off the desktop is never maximised: Windows
    // maximises a window onto the nearest display, which pulled the run's
    // windows onto the screen of whoever was working at it. Nor is one opened
    // beside another: filling the screen, it would look like that one.
    if (!away && !hidden && !beside && saved?.maximized) win.maximize();



    // On Windows each app is its own taskbar identity: a Word window and a
    // Worksheets window group under different icons, and each can be pinned
    // and relaunched on its own, as Office's apps can. The launcher keeps
    // the suite's identity. The icon path has to be a file on disk — the
    // taskbar reads it, not Electron.
    if (process.platform === 'win32' && appUserModelId && appKey !== 'home' && appIcons[appKey]) {
      const exe = process.execPath;
      // And in the profile the window belongs to, when there is more than one (profiles.js).
      const extra = relaunchArgs().map((a) => ` "${a}"`).join('');
      const relaunch = app.isPackaged ? `"${exe}" --app=${appKey}${extra}` : `"${exe}" "${app.getAppPath()}" --app=${appKey}${extra}`;
      try {
        win.setAppDetails({
          appId: `${appUserModelId}.${appKey}`,
          appIconPath: tiles.get(appKey) || tiles.set(appKey, taskbarTile(appKey, appIcons[appKey], path.join(app.getPath('userData'), 'tiles'))).get(appKey),
          appIconIndex: 0,
          relaunchCommand: relaunch,
          relaunchDisplayName: appNames[appKey] || 'Rutba Office',
        });
      } catch {
        // An identity is a nicety; a window without one still opens.
      }
    }
    // Shown on its first painted frame, so nobody sees an empty white box —
    // but never left waiting for that frame. On the first start after an
    // update installed new binaries, 'ready-to-show' was seen not to come at
    // all: the window was built, its page loaded and titled, and nothing
    // appeared until the suite was started a second time. A window that has
    // not painted in four seconds is shown anyway.
    let revealed = false;
    const reveal = () => {
      if (revealed || win.isDestroyed()) return;
      revealed = true;
      if (hidden) win.showInactive();
      else win.show();
    };
    win.once('ready-to-show', reveal);
    setTimeout(reveal, 4000);

    const pushState = () => {
      if (win.isDestroyed()) return;
      onWindowEvent?.(win, 'win:state', {
        maximized: win.isMaximized(),
        fullscreen: win.isFullScreen(),
        focused: win.isFocused(),
      });
    };
    for (const ev of ['maximize', 'unmaximize', 'enter-full-screen', 'leave-full-screen', 'focus', 'blur']) {
      win.on(ev, pushState);
    }
    let saveTimer = null;
    for (const ev of ['resize', 'move']) {
      win.on(ev, () => {
        clearTimeout(saveTimer);
        saveTimer = setTimeout(() => rememberBounds(win, appKey), 400);
      });
    }
    /**
     * A window with unsaved work does not just close.
     *
     * This is the one defect a document application must not have. The close is
     * cancelled, the question is asked with the platform's own dialog, and the
     * window closes only once the answer is in — after saving, if that is what
     * was asked for. `close({ force: true })` is how the renderer says the
     * question has been answered.
     */
    win.on('close', (event) => {
      const info = meta.get(win.id);
      if (info?.dirty && !info.asksItself && !info.closing && typeof confirmClose === 'function') {
        event.preventDefault();
        info.closing = true;
        Promise.resolve(confirmClose(win, info))
          .then((decision) => {
            // 'cancel' leaves the window exactly as it was, including the flag,
            // so a second attempt asks again rather than closing silently.
            // So does 'save': the window saves and then closes itself with
            // force, which needs no flag, and a save that was cancelled at
            // its dialog or failed leaves the work still unsaved. The flag
            // left standing there let the next close through without a word.
            if (decision === 'cancel' || decision === 'save') info.closing = false;
          })
          .catch(() => {
            info.closing = false;
          });
        return;
      }
      clearTimeout(saveTimer);
      rememberBounds(win, appKey);
    });
    // What the window was handed goes with it.
    const winId = win.id;
    win.on('closed', () => {
      meta.delete(winId);
      tellOpenApps();
      releaseBlobsOf(winId);
    });

    // Nothing in this app navigates. A link goes to the browser, a popup is
    // refused, and a dropped file is handled by the renderer, not by Chromium
    // replacing the document with it.
    // A link a message's body asks to open in a window of its own (Mail's
    // reading frame sends every link that way, and has no scripts, so only a
    // person's click can ask) is refused as a window and handed to Mail, which
    // opens it in the browser or warns first. Nothing loads and nothing is
    // sent. Every other popup is refused, as before.
    win.webContents.setWindowOpenHandler(({ url }) => {
      if (meta.get(winId)?.app === 'mail' && /^(https?|mailto):/i.test(url || '')) onWindowEvent?.(win, 'win:link', { url });
      return { action: 'deny' };
    });
    // Mail's message frame has no scripts and so no menu of its own: a
    // right-click in it is handed to the window as what was under the pointer
    // (a link, a picture, words chosen), for Mail's own menu, which its Safety
    // switch governs.
    win.webContents.on('context-menu', (_e, params) => {
      if (meta.get(winId)?.app !== 'mail') return;
      if (!params.frame || params.frame === win.webContents.mainFrame) return;
      onWindowEvent?.(win, 'win:frameMenu', {
        x: params.x, y: params.y,
        link: params.linkURL || '', linkText: params.linkText || '',
        src: params.srcURL || '', media: params.mediaType || 'none',
        selection: params.selectionText || '',
      });
    });
    win.webContents.on('will-navigate', (e, target) => {
      if (!target.startsWith(`${SCHEME}://app/`)) e.preventDefault();
    });

    win.loadURL(urlFor({ app: appKey, file, query }));
    return win;
  }

  /**
   * The window showing this file already in this app, if there is one:
   * focus beats duplicate. Another app's window on the same file is not it;
   * Pictures' Edit opens the picture it shows in Image.
   */
  function findByFile(file, appKey = null, { not = null } = {}) {
    for (const [id, m] of meta) {
      if (id !== not && m.file && (!appKey || m.app === appKey) && sameFile(m.file, file)) {
        const w = BrowserWindow.fromId(id);
        if (w && !w.isDestroyed()) return w;
      }
    }
    return null;
  }

  /** A window of this app already open (the most recently used), for a link meant for it. */
  function findByApp(appKey) {
    let best = null;
    for (const [id, m] of meta) {
      const w = BrowserWindow.fromId(id);
      if (m.app === appKey && !m.presenter && w && !w.isDestroyed() && (!best || m.usedAt > best.usedAt)) best = { w, usedAt: m.usedAt };
    }
    return best?.w || null;
  }

  function open({ app: appKey, file, query, besideId = null }) {
    if (file) {
      // One spelling of a path, whatever the separators it came with.
      file = path.normalize(file);
      // A file opened is drawn from where it is, a share included (grants.js).
      grantPlace(file);
      const existing = findByFile(file, appKey);
      if (existing) {
        if (existing.isMinimized()) existing.restore();
        existing.focus();
        return existing;
      }
    }
    return create({ app: appKey, file, query, besideId });
  }

  /**
   * The file a window holds now, told by the window: after a Save As, the first
   * save of a new file, or another file opened in the same window. Known by the
   * file it was opened on alone, the window came forward for the old file, which
   * then could not be opened, and the new one opened a second time (B275).
   */
  function setFile(win, file) {
    const m = meta.get(win.id);
    if (m) m.file = file ? path.normalize(file) : null;
  }

  /** Whether another window of the same app holds this file: saving over it there would lose one window's work to the other's. */
  function heldByAnother(win, file) {
    const m = meta.get(win.id);
    return Boolean(m && file && findByFile(file, m.app, { not: win.id }));
  }

  /** The renderer tells us whether this window is holding unsaved work. */
  function setDirty(win, { dirty, name, asksItself = false }) {
    const m = meta.get(win.id);
    if (!m) return;
    m.dirty = Boolean(dirty);
    // A window with a question of its own for closing (Recorder: Stop and close). Restart and update still count its work.
    m.asksItself = Boolean(asksItself);
    if (name) m.name = name;
  }

  /** Close past the guard, once the question has been answered. */
  function forceClose(win) {
    const m = meta.get(win.id);
    if (m) {
      m.dirty = false;
      m.closing = true;
    }
    win.close();
  }

  function infoFor(win) {
    return meta.get(win.id) || { app: 'home', file: null };
  }

  function all() {
    return BrowserWindow.getAllWindows();
  }

  /* ── Arranging, switching, hiding ─────────────────────────────────────
   *
   * View → Window in each app: Arrange All, Side by Side, Cascade, Switch
   * Windows, Hide and Unhide work on that app's own windows, as Office's do.
   */

  /** A window of the suite's, not a presenter or a dialog hung on another. */
  const isAppWindow = (w) => !w.isDestroyed() && meta.has(w.id) && !w.getParentWindow();
  /** A window this manager opened for an app, a modal one included: never a helper window kept hidden (a print, a picture of an equation, a notice). */
  const isOwnWindow = (w) => !w.isDestroyed() && meta.has(w.id);

  /** The windows of `win`'s app, `win` first, then the rest as they were opened. */
  function windowsOf(win, { visible = true } = {}) {
    const appKey = meta.get(win.id)?.app;
    const list = BrowserWindow.getAllWindows().filter((w) => isAppWindow(w) && meta.get(w.id)?.app === appKey && (!visible || w.isVisible()));
    list.sort((a, b) => (a === win ? -1 : b === win ? 1 : a.id - b.id));
    return list;
  }

  /**
   * Where windows are laid out: where this run puts its windows — off the
   * desktop in a check run, so arranging never brings a check's windows onto
   * somebody's screen — and otherwise the display the window is on.
   */
  function workAreaFor(win) {
    if (process.env.RUTBA_WINDOW_DISPLAY === 'offscreen') {
      // Room for a few windows above their least size (900 by 600), so a
      // check reads a layout rather than windows held at their minimum.
      const o = offscreenOrigin();
      return { x: o.x, y: o.y, width: 2400, height: 1500 };
    }
    if (process.env.RUTBA_WINDOW_DISPLAY === 'secondary') {
      const away = secondaryDisplay();
      if (away) return away.workArea;
    }
    return screen.getDisplayMatching(win.getBounds()).workArea;
  }

  /**
   * Lay out `win`'s app's windows over the work area.
   * 'stack' — one above another, full width (Documents' Arrange All);
   * 'columns' — side by side, full height (Presentations');
   * 'tile' — a grid (Worksheets');
   * 'cascade' — each a step down and across from the last;
   * 'sideBySide' — this window and the one used before it, half each.
   * @returns {{ count: number }}
   */
  function arrange(win, mode = 'tile') {
    let list = windowsOf(win);
    // Side by Side: this window and the one used before it — the last other
    // one in front, or, if none has been, the last one opened.
    if (mode === 'sideBySide') {
      const before = list.slice(1).sort((a, b) => (meta.get(b.id)?.usedAt || 0) - (meta.get(a.id)?.usedAt || 0) || b.id - a.id)[0];
      list = before ? [win, before] : [win];
    }
    const area = workAreaFor(win);
    const n = list.length;
    const boxes = [];
    if (mode === 'cascade') {
      const step = 32;
      const width = Math.round(area.width * 0.72);
      const height = Math.round(area.height * 0.72);
      list.forEach((_, i) => boxes.push({ x: area.x + (i * step) % Math.max(step, area.width - width), y: area.y + (i * step) % Math.max(step, area.height - height), width, height }));
    } else {
      const cols = mode === 'stack' ? 1 : mode === 'columns' || mode === 'sideBySide' ? n : Math.ceil(Math.sqrt(n));
      const rows = Math.ceil(n / cols);
      const w = Math.floor(area.width / cols);
      const h = Math.floor(area.height / rows);
      list.forEach((_, i) => boxes.push({ x: area.x + (i % cols) * w, y: area.y + Math.floor(i / cols) * h, width: w, height: h }));
    }
    list.forEach((w, i) => {
      if (w.isFullScreen()) w.setFullScreen(false);
      if (w.isMaximized()) w.unmaximize();
      if (w.isMinimized()) w.restore();
      w.setBounds(boxes[i]);
    });
    // The window the command came from is the one in front.
    if (mode === 'cascade') list.slice().reverse().forEach((w) => w.moveTop());
    else win.focus();
    return { count: n };
  }

  /** The app's windows for Switch Windows: the name each one shows, and which is this one. */
  function listFor(win) {
    return windowsOf(win, { visible: false }).sort((a, b) => a.id - b.id).map((w) => ({
      id: w.id,
      name: meta.get(w.id)?.name || w.getTitle(),
      current: w === win,
      hidden: !w.isVisible(),
    }));
  }

  function focusById(id) {
    const w = BrowserWindow.fromId(Number(id));
    if (!w || !isAppWindow(w)) return false;
    if (!w.isVisible()) w.show();
    if (w.isMinimized()) w.restore();
    w.focus();
    return true;
  }

  /**
   * Hide a window — not closed, its work kept — as Worksheets' View → Hide
   * does. The suite's last window on screen is not hidden: with nothing to
   * Unhide from, it would be running with no way back.
   */
  function hideWindow(win) {
    const others = BrowserWindow.getAllWindows().filter((w) => w !== win && isAppWindow(w) && w.isVisible());
    if (!others.length) return { hidden: false, reason: 'This is the only window on screen, and hiding it would leave nothing to unhide it from.' };
    win.hide();
    others[0].focus();
    return { hidden: true };
  }

  function unhide(id) {
    const w = BrowserWindow.fromId(Number(id));
    if (!w || !isAppWindow(w) || w.isVisible()) return false;
    w.show();
    w.focus();
    return true;
  }

  /* ── Slide Show → Monitor: which screen a show plays on ────────────────── */

  /** The displays, named for the Monitor list: the primary first, then the rest from left to right. */
  function displaysFor(win) {
    const primary = screen.getPrimaryDisplay();
    const here = win ? screen.getDisplayMatching(win.getBounds()) : primary;
    const list = screen.getAllDisplays().sort((a, b) => (a.id === primary.id ? -1 : b.id === primary.id ? 1 : a.bounds.x - b.bounds.x || a.bounds.y - b.bounds.y));
    return list.map((d, i) => ({
      id: String(d.id),
      name: d.label || `Display ${i + 1}`,
      primary: d.id === primary.id,
      current: d.id === here.id,
      width: d.size.width,
      height: d.size.height,
    }));
  }

  /**
   * The display a show goes to: 'primary', a display's id, or 'automatic' —
   * with Presenter View open, the largest screen other than the one the
   * presenter's window is on, as PowerPoint picks; otherwise this window's own.
   * A display that has gone since it was chosen falls back to automatic.
   */
  function showDisplayFor(win, choice, presenter) {
    const all = screen.getAllDisplays();
    const here = screen.getDisplayMatching(win.getBounds());
    if (choice === 'primary') return screen.getPrimaryDisplay();
    const named = all.find((d) => String(d.id) === String(choice));
    if (named) return named;
    if (presenter) {
      const speaker = BrowserWindow.getAllWindows().filter((w) => w !== win && !w.isDestroyed() && meta.get(w.id)?.presenter).pop();
      const theirs = speaker ? screen.getDisplayMatching(speaker.getBounds()) : here;
      const others = all.filter((d) => d.id !== theirs.id);
      if (others.length) return others.sort((a, b) => b.bounds.width * b.bounds.height - a.bounds.width * a.bounds.height)[0];
    }
    return here;
  }

  /**
   * Full screen on, on the display the Monitor choice names — the window is
   * moved there first, and put back where it was when the show ends — or
   * off. A check run keeps its windows off every screen, so there the choice
   * is worked out and kept on the window but the window is not moved.
   */
  function fullscreen(win, { on, display, presenter = false } = {}) {
    const going = on ?? !(win.isFullScreen() || win.rutbaCheckFull);
    // A check run keeps its windows off every screen, and Windows puts a
    // window going full screen on the display nearest it — somebody's own.
    // There the show's full screen is noted on the window, not done.
    if (process.env.RUTBA_WINDOW_DISPLAY === 'offscreen') {
      if (going && display != null) win.rutbaShowDisplay = String(showDisplayFor(win, display, presenter).id);
      // Counted, so a check can tell a show that stays full screen from one
      // that leaves it and comes back between two slides.
      if (going !== Boolean(win.rutbaCheckFull)) win.rutbaFullChanges = (win.rutbaFullChanges || 0) + 1;
      win.rutbaCheckFull = going;
      return { fullscreen: going, display: win.rutbaShowDisplay ?? null };
    }
    // Asked again while the show is already up, the screen it is on stands.
    if (going && display != null && !win.isFullScreen()) {
      const target = showDisplayFor(win, display, presenter);
      win.rutbaShowDisplay = String(target.id);
      const here = screen.getDisplayMatching(win.getBounds());
      if (target.id !== here.id && process.env.RUTBA_WINDOW_DISPLAY !== 'offscreen') {
        win.rutbaShowReturn = { bounds: win.getNormalBounds(), maximized: win.isMaximized() };
        if (win.isMaximized()) win.unmaximize();
        const a = target.workArea;
        win.setBounds({ x: a.x + 40, y: a.y + 40, width: Math.min(win.getBounds().width, a.width - 80), height: Math.min(win.getBounds().height, a.height - 80) });
      }
    }
    if (!going && win.rutbaShowReturn) {
      const back = win.rutbaShowReturn;
      win.rutbaShowReturn = null;
      const restore = () => {
        win.setBounds(back.bounds);
        if (back.maximized) win.maximize();
      };
      if (win.isFullScreen()) win.once('leave-full-screen', restore);
      else setImmediate(restore);
    }
    win.setFullScreen(going);
    return { fullscreen: win.isFullScreen(), display: win.rutbaShowDisplay ?? null };
  }

  // The last window on screen closing must not leave hidden ones running
  // with nothing to bring them back from: they come back instead.
  app.on('browser-window-created', (_e, created) => {
    created.once('closed', () => {
      const left = BrowserWindow.getAllWindows().filter((w) => isAppWindow(w));
      if (left.length && !left.some((w) => w.isVisible())) left.forEach((w) => w.show());
    });
  });

  return { create, open, findByFile, findByApp, setFile, heldByAnother, setDirty, forceClose, infoFor, all, encodePath, GEOMETRY, arrange, listFor, focusById, hideWindow, unhide, displaysFor, fullscreen, isOwnWindow };
}
