// The Electron backend.
//
// `createShell()` is everything the desktop app needs from the operating
// system: one instance, the rutba:// scheme, windows, the menu and its
// accelerators, and the file-association plumbing that makes double-clicking a
// .docx open Word rather than a second copy of the launcher.
//
// The app supplies its own namespaces (mail) and its command handler. Nothing
// about documents, formats or IMAP is known here — that is the point of the
// seam.

import { app, BrowserWindow, Menu, dialog, nativeTheme, shell as electronShell } from 'electron';
import path from 'node:path';
import fs from 'node:fs';
import { createStores } from './store.js';
import { isInstalledCopy } from './installed-copy.js';
import { appIdentity } from './app-identity.js';
import { createVault, profileArg, needsPassword, finishRekey, writeOpenApps } from '../profiles.js';
import { askProfilePassword } from './profile-lock.js';
import { createProfilesService } from './profiles-service.js';
import { LINK_SCHEME, parseLink } from '../links.js';
import { registerSchemePrivileges, installProtocol, fileUrl, thumbUrl, holdBlob, releaseBlob, blobUrl, SCHEME } from './protocol.js';
import { createThumbnailer, clearThumbnailsOnce } from './thumbs.js';
import { mayServe } from './grants.js';
import { createWindowManager } from './windows.js';
import { windowToRaise } from './raise-window.js';
import { buildImplementations, installIpc, installContract, sendEvent, broadcast } from './ipc.js';
import { METHODS, EVENTS } from '../contract.js';
import { speakAs, t } from './words.js';
import { sweepTemps } from './temp-sweep.js';
import { menuAppSets } from '../menu-sets.js';

const isMac = process.platform === 'darwin';

// Registered before app ready, or the scheme is not privileged when the first
// window loads. Callers get this by importing the module, so it must be safe to
// run at import time.
registerSchemePrivileges();

function buildMenu({ send, appName, appShortNames = {}, appGroups = null, installed = null }) {
  const cmd = (command, args) => () => send(command, args);
  const template = [
    ...(isMac
      ? [
          {
            label: appName,
            submenu: [
              { role: 'about' },
              { type: 'separator' },
              { label: t('shell.main.settings'), accelerator: 'Cmd+,', click: cmd('app.settings') },
              { type: 'separator' },
              { role: 'services' },
              { type: 'separator' },
              { role: 'hide' },
              { role: 'hideOthers' },
              { role: 'unhide' },
              { type: 'separator' },
              { role: 'quit' },
            ],
          },
        ]
      : []),
    {
      label: t('shell.main.and-file'),
      submenu: [
        { label: t('common.new'), accelerator: 'CmdOrCtrl+N', click: cmd('file.new') },
        { label: t('common.open-2'), accelerator: 'CmdOrCtrl+O', click: cmd('file.open') },
        { label: t('shell.open-recent'), role: 'recentDocuments', submenu: [{ label: t('common.clear'), role: 'clearRecentDocuments' }] },
        { type: 'separator' },
        { label: t('common.save'), accelerator: 'CmdOrCtrl+S', click: cmd('file.save') },
        { label: t('common.save-as-3'), accelerator: 'CmdOrCtrl+Shift+S', click: cmd('file.saveAs') },
        { label: t('common.export-as-pdf'), accelerator: 'CmdOrCtrl+Shift+E', click: cmd('file.exportPdf') },
        { type: 'separator' },
        { label: t('common.print-2'), accelerator: 'CmdOrCtrl+P', click: cmd('file.print') },
        { type: 'separator' },
        { label: t('shell.close-window'), accelerator: 'CmdOrCtrl+W', role: 'close' },
        ...(isMac ? [] : [{ label: t('common.exit'), role: 'quit' }]),
      ],
    },
    {
      label: t('shell.main.and-edit'),
      submenu: [
        { label: t('common.undo'), accelerator: 'CmdOrCtrl+Z', click: cmd('edit.undo') },
        { label: t('common.redo'), accelerator: isMac ? 'Cmd+Shift+Z' : 'Ctrl+Y', click: cmd('edit.redo') },
        { type: 'separator' },
        { role: 'cut' },
        { role: 'copy' },
        { role: 'paste' },
        { label: t('shell.main.paste-plain-text'), accelerator: 'CmdOrCtrl+Shift+V', role: 'pasteAndMatchStyle' },
        { role: 'selectAll' },
        { type: 'separator' },
        { label: t('common.find-2'), accelerator: 'CmdOrCtrl+F', click: cmd('edit.find') },
        { label: t('common.replace-2'), accelerator: 'CmdOrCtrl+H', click: cmd('edit.replace') },
      ],
    },
    {
      label: t('shell.main.and-view'),
      submenu: [
        { label: t('common.zoom-in'), accelerator: 'CmdOrCtrl+Plus', click: cmd('view.zoomIn') },
        { label: t('common.zoom-out'), accelerator: 'CmdOrCtrl+-', click: cmd('view.zoomOut') },
        { label: t('common.actual-size'), accelerator: 'CmdOrCtrl+0', click: cmd('view.zoomReset') },
        { type: 'separator' },
        { label: t('shell.main.toggle-theme'), accelerator: 'CmdOrCtrl+Shift+D', click: cmd('view.toggleTheme') },
        { label: t('common.full-screen'), accelerator: isMac ? 'Ctrl+Cmd+F' : 'F11', click: cmd('view.fullscreen') },
        // For working on the suite, not in it. Reload sat on Ctrl+R, which a
        // Word user presses for Align Right: the window reloaded the file
        // from disk and said nothing about the edits left behind. An
        // installed copy has neither; a copy run from source keeps both,
        // with Reload where nothing else wants it.
        ...(app.isPackaged ? [] : [
          { type: 'separator' },
          { label: t('shell.main.reload'), accelerator: 'CmdOrCtrl+Shift+R', role: 'reload' },
          { label: t('shell.main.developer-tools'), accelerator: isMac ? 'Alt+Cmd+I' : 'Ctrl+Shift+I', role: 'toggleDevTools' },
        ]),
      ],
    },
    {
      label: t('shell.main.and-apps'),
      submenu: [
        { label: t('common.home'), accelerator: 'CmdOrCtrl+Shift+H', click: cmd('open.app', { app: 'home' }) },
        { type: 'separator' },
        // Named by the app's own registry entry, as the windows and the
        // taskbar are, so a rename reaches the menu too: written out here,
        // the menu still said Rutba Word after the app had a new name.
        // Only the apps installed: an app not on this computer is not offered.
        // The two sets, in the registry's order, with a line between them.
        ...menuAppSets(appGroups || [{ apps: Object.keys(appShortNames) }], installed).flatMap((set, i) => [
          ...(i ? [{ type: 'separator' }] : []),
          ...set.map((key) => ({ label: t(appShortNames[key] || key), click: cmd('open.app', { app: key }) })),
        ]),
      ],
    },
    {
      label: t('shell.main.and-help'),
      submenu: [
        { label: t('shell.main.rutba-office-help'), accelerator: 'F1', click: cmd('help.show') },
        { label: t('common.keyboard'), click: cmd('help.shortcuts') },
        { type: 'separator' },
        { label: t('shell.main.rutba-office-website'), click: () => electronShell.openExternal('https://rutba.tech') },
        { label: t('shell.contact-us'), click: () => electronShell.openExternal('https://rutba.tech/contact') },
        { label: t('shell.main.source-code-agpl'), click: () => electronShell.openExternal('https://github.com/eharain/Rutba-Office') },
        { type: 'separator' },
        { label: t('shell.main.check-for-updates'), click: cmd('help.updates') },
        { type: 'separator' },
        { label: t('common.about-rutba-office'), click: cmd('help.about') },
      ],
    },
  ];
  return Menu.buildFromTemplate(template);
}

/**
 * @param {object} o
 * @param {string} o.rendererDir  directory holding index.html + bundle
 * @param {string} o.preloadPath  bundled CommonJS preload
 * @param {string} [o.iconPath]
 * @param {Record<string,string>} [o.appIcons]  per-app .ico paths on disk, for the taskbar
 * @param {Record<string,string>} [o.appNames]  per-app display names, for a pinned taskbar entry
 * @param {Record<string,string>} [o.appShortNames]  per-app short names, for the Apps menu
 * @param {{ apps: string[] }[]} [o.appGroups]  the sets of apps, in the order the Apps menu lists them
 * @param {string} [o.appName]
 * @param {(ctx) => object} [o.namespaces] extra IPC namespaces, given the shell context
 * @param {(path: string) => string} [o.appForFile] which app opens this file
 * @param {object} [o.profile] the profile this run is (profile-choice.js): its folder is already userData
 * @param {() => { methods, events, packs, refused }} [o.offers] what this run offers, read once the host's
 *   namespaces are built: the methods and events of the core and the loaded packs, and the packs
 *   (docs/APP-PACKS.md). Only those channels are registered, and a window's preload is told the same.
 *   Without it, the whole contract.
 * @param {(o: { app: string, file: string|null, query: object|null }) => { app: string, query?: object }} [o.resolveApp]
 *   the app a window is made for, when the one asked for is not installed
 * @param {() => Record<string, string>} [o.packRoots] each loaded pack's archive, by its id, for the
 *   window code a pack carries (rutba://app/packs/<id>/...)
 * @param {() => Record<string, string>} [o.addonRoots] each font add-on's folder, by its id, for the
 *   fonts its windows load (rutba://app/addons/<id>/...); never a pack root
 * @param {(o: { app: string, stores: object }) => boolean} [o.appIsOff] whether this profile has turned this app off
 */
export function createShell({
  rendererDir,
  preloadPath,
  iconPath,
  appIcons = {},
  appNames = {},
  appShortNames = {},
  appGroups = null,
  appName = 'Rutba Office',
  namespaces,
  appForFile = () => 'home',
  onReady,
  profile = null,
  offers = null,
  resolveApp = null,
  packRoots = () => ({}),
  addonRoots = () => ({}),
  appIsOff = null,
  // Locked files opened in memory (the desktop app's memory-files.js): a getter, null when there is none.
  memoryFiles = () => null,
  // Asked as the last window closes: true keeps the application running with no window (by its icon beside the clock).
  keepsRunning = null,
  // Asked at the start, given the command line: true opens no window (started with the computer, to its icon beside the clock).
  startsQuiet = null,
}) {
  app.setName(appName);
  // Who this copy is to Windows (app-identity.js): said before anything asks Electron about a notification.
  const identity = appIdentity({
    packaged: app.isPackaged,
    installed: isInstalledCopy({ isPackaged: app.isPackaged, platform: process.platform, exe: process.execPath, argv: process.argv, env: process.env, exists: fs.existsSync }),
    platform: process.platform,
    env: process.env,
  });
  const appUserModelId = identity.appUserModelId;
  if (process.platform === 'win32') {
    app.setAppUserModelId(appUserModelId);
    if (identity.toastActivatorClsid) {
      try { app.setToastActivatorCLSID?.(identity.toastActivatorClsid); } catch { /* Electron keeps the one it draws */ }
    }
  }

  const quitting = { value: false };

  // An uncaught error in the main process must never become a dialog. With
  // no listener Electron shows "A JavaScript error occurred in the main
  // process" — a stack trace in a box, in front of a person's document, for
  // an error they can do nothing about (a fetch whose stream Node closed
  // twice, say). It is written to errors.log in the profile instead, with
  // the time, and the application carries on. The log is the bug report.
  const errorLog = () => {
    try {
      return path.join(app.getPath('userData'), 'errors.log');
    } catch {
      return null;
    }
  };
  const record = (kind, err) => {
    const line = `${new Date().toISOString()} ${kind}: ${err?.stack || err?.message || String(err)}\n`;
    console.error(line.trim());
    const file = errorLog();
    if (!file) return;
    try {
      // Capped: a fault that repeats every second must not fill the disk.
      if (fs.existsSync(file) && fs.statSync(file).size > 512 * 1024) fs.truncateSync(file, 0);
      fs.appendFileSync(file, line);
    } catch {
      /* the log is best effort */
    }
  };
  process.on('uncaughtException', (err) => record('uncaught exception', err));
  process.on('unhandledRejection', (reason) => record('unhandled rejection', reason));

  /** Files handed to us before the app was ready (double-click at cold start). */
  const pending = [];
  /** Links handed to us before the app was ready (macOS). */
  const pendingLinks = [];
  /** Apps asked for by a second launch while this one was still asking for its password. */
  const pendingApps = [];

  const gotLock = app.requestSingleInstanceLock();
  if (!gotLock) {
    app.quit();
    return { app };
  }

  let stores = null;
  let windows = null;
  // A protected profile's password window, while it asks (profile-lock.js).
  let lockWindow = null;
  // Taskbar entries pinned from a window start the profile it belongs to, once there are profiles to tell apart.
  const relaunchArgs = () => (profile && profile.count > 1 ? [`--profile=${profile.id}`] : []);

  function send(command, args) {
    const win = BrowserWindow.getFocusedWindow() || BrowserWindow.getAllWindows()[0];
    if (win) sendEvent(win, 'app:command', { command, args: args || null });
  }

  function openPath(p) {
    if (!p || !fs.existsSync(p)) return;
    // D:/Photos/x.jpg on the command line is D:\Photos\x.jpg to the window,
    // so it finds itself among the folder's pictures and their marks.
    p = path.normalize(p);
    const which = appForFile(p);
    windows.open({ app: which, file: p });
    // One of the Locker's plain copies is not listed in recent files, nor in the system's own list.
    if (!memoryFiles()?.isLocked?.(p)) stores.recent.add({ path: p, app: which });
  }

  /** `--app=word` — how a pinned per-app taskbar entry relaunches into its app. */
  function argvApp(argv) {
    const flag = argv.find((a) => a.startsWith('--app='));
    return flag ? flag.slice('--app='.length) : null;
  }

  /**
   * An app asked for on the command line. `forward` is another profile's
   * menu asking: a window of the app already open will do. Without it (a
   * pinned taskbar entry) a new window opens, as that list expects.
   */
  function argvAsked(argv) {
    const key = argvApp(argv);
    return key ? { app: key, forward: argv.includes('--bring-forward') } : null;
  }

  function bringToFront(win) {
    if (win.isMinimized()) win.restore();
    if (!win.isVisible()) win.show();
    win.focus();
  }

  /** Another profile's menu sent the person here: to a window of the app, or a new one; or, the app being off in this profile, to its Home, which says so. */
  function goToApp(key) {
    if (key !== 'home' && appIsOff?.({ app: key, stores })) {
      const home = windows.findByApp('home');
      if (home) {
        bringToFront(home);
        sendEvent(home, 'app:command', { command: 'home.appOff', args: { app: key } });
      } else windows.open({ app: 'home', query: { off: key } });
      return;
    }
    const open = windows.findByApp(key);
    if (open) bringToFront(open);
    else windows.open(key === 'home' ? { app: 'home' } : { app: key, query: { start: '1' } });
  }

  function openAsked(asked) {
    if (asked.forward) goToApp(asked.app);
    else windows.open({ app: asked.app, query: { start: '1' } });
  }

  /**
   * A rutba-office:// link Office was opened with: from a web page, an email
   * or a chat. Only the shapes Office acts on are taken, so a page cannot
   * use the link to reach anything else: today, a Talk invitation.
   */
  function argvLink(argv) {
    for (const a of argv.slice(1)) {
      const link = parseLink(a);
      if (link) return link;
    }
    return null;
  }

  /** Talk opened on the invitation, or the Talk window already open told of it. */
  function openLink(link) {
    const open = windows.findByApp(link.app);
    if (open) {
      if (open.isMinimized()) open.restore();
      open.focus();
      sendEvent(open, 'app:link', link.query);
      return;
    }
    windows.open({ app: link.app, query: link.query });
  }

  /** Whether this start opens no window: the host's word, and a window all the same if it cannot say. */
  function quietStart(argv = process.argv) {
    try {
      return Boolean(startsQuiet?.(argv));
    } catch (err) {
      record('startsQuiet', err);
      return false;
    }
  }

  function argvFiles(argv) {
    // The word after a bare `--profile` names the profile, not a file.
    const named = profileArg(argv).at;
    return argv
      .slice(1)
      .filter((a, i) => i + 1 !== named)
      .filter((a) => !a.startsWith('-') && !a.startsWith(`${SCHEME}:`))
      .filter((a) => {
        try {
          return fs.statSync(a).isFile();
        } catch {
          return false;
        }
      });
  }

  // macOS delivers links through this event, before and after ready.
  app.on('open-url', (event, url) => {
    event.preventDefault();
    const link = parseLink(url);
    if (!link) return;
    if (windows) openLink(link);
    else pendingLinks.push(link);
  });

  // macOS delivers documents through this event, before and after ready.
  app.on('open-file', (event, p) => {
    event.preventDefault();
    if (windows) openPath(p);
    else pending.push(p);
  });

  app.on('second-instance', (_e, argv) => {
    // Still asking for the profile's password: the window comes to the front, and the files and the app wait for it.
    if (!windows) {
      pending.push(...argvFiles(argv));
      if (argvAsked(argv)) pendingApps.push(argvAsked(argv));
      if (lockWindow && !lockWindow.isDestroyed()) {
        if (lockWindow.isMinimized()) lockWindow.restore();
        lockWindow.show();
        lockWindow.focus();
      }
      return;
    }
    const files = argvFiles(argv);
    const link = argvLink(argv);
    if (files.length) files.forEach(openPath);
    else if (link) openLink(link);
    else if (argvAsked(argv)) openAsked(argvAsked(argv));
    // Started again to its icon beside the clock (with the computer): it is there already, and no window is asked for.
    else if (quietStart(argv)) return;
    else {
      // A window that is never shown (the ring for a call, raise-window.js) is not one to bring forward.
      const win = windowToRaise(BrowserWindow.getAllWindows());
      if (win) {
        if (win.isMinimized()) win.restore();
        win.focus();
      } else windows.open({ app: 'home' });
    }
  });

  app.on('window-all-closed', () => {
    // The password window closing on the right password is not the last window: the launcher follows it.
    if (!windows) return;
    // Kept running by its icon beside the clock (the host says): the icon opens it again, and quits it.
    let stays = false;
    try {
      stays = Boolean(keepsRunning?.());
    } catch (err) {
      record('keepsRunning', err);
    }
    if (!isMac && !stays) app.quit();
  });

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) windows.open({ app: 'home' });
  });

  app.on('before-quit', () => {
    quitting.value = true;
  });

  // From Electron 45 a window nobody sees gives its page the lowest process
  // priority, and on a busy computer such a page can stall. Printing, PDF
  // export and the formula pictures are drawn in hidden windows, so every
  // page keeps its ordinary priority (S79).
  app.commandLine.appendSwitch('disable-renderer-backgrounding');

  // A check run keeps its windows off the desktop (windows.js). Chromium's
  // native occlusion tracker would count a window on no screen as hidden and
  // stop painting it; told not to, the page renders and takes input as if
  // it were in front.
  if (process.env.RUTBA_WINDOW_DISPLAY === 'offscreen') app.commandLine.appendSwitch('disable-features', 'CalculateNativeWinOcclusion');

  app.whenReady().then(async () => {
    // A day-old temp folder of ours, left by a crash or held open at quit, goes, once the windows are up.
    setTimeout(() => { try { sweepTemps(app.getPath('temp')); } catch { /* the next start tries again */ } }, 30000).unref?.();
    // A profile with a password asks for it before anything of it is read:
    // the key it makes opens the files sealed with it. Cancelled, this Rutba
    // Office goes and the profile is left as it was.
    // A password change a crash stopped midway (profiles.js, rekeyProfile)
    // is finished once every service has its files: until then the vault
    // reads them with the old key and the new.
    let key = null;
    let rekey = null;
    if (needsPassword(profile)) {
      const opened = await askProfilePassword({ profile, iconPath, onWindow: (w) => { lockWindow = w; } });
      lockWindow = null;
      if (!opened) {
        app.quit();
        return;
      }
      ({ key, rekey } = opened);
    }
    // The profile's saved passwords, in its own keystore linked to its long id (profile-keystore.js).
    stores = createStores({ vault: createVault({ key, also: rekey ? [rekey.from] : [] }), profile });
    key = null;

    // Thumbnails live in the profile, keyed by the file they are of, so a
    // folder visited before draws from a directory read.
    let thumbnailer = null;
    try {
      const thumbsDir = path.join(app.getPath('userData'), 'thumbnails');
      // Emptied once, on the first start of 2.26.0; Pictures makes its previews again as they are needed.
      clearThumbnailsOnce(thumbsDir);
      thumbnailer = createThumbnailer({ dir: thumbsDir });
    } catch (err) {
      record('thumbnails', err);
    }
    // A local file is served as asked; a share only once the person reached it (grants.js).
    installProtocol({ rendererDir, allowFile: mayServe, thumbnailer, packRoots, addonRoots, memoryFiles });

    windows = createWindowManager({
      stores,
      onOpenApps: profile ? (apps) => writeOpenApps(app.getPath('userData'), apps) : null,
      preloadPath,
      iconPath,
      appIcons,
      appNames,
      appUserModelId,
      relaunchArgs,
      resolveApp,
      onWindowEvent: (win, event, payload) => sendEvent(win, event, payload),

      /**
       * Asked before a window holding unsaved work is allowed to close.
       *
       * The dialog is the platform's own, because this is the one moment where
       * looking like every other application matters more than looking like
       * ours: people answer this question by muscle memory. "Save" hands back
       * to the window, which knows how to save itself and closes when it has.
       */
      confirmClose: async (win, info) => {
        speakAs(stores);
        const { response } = await dialog.showMessageBox(win, {
          type: 'warning',
          message: info.name ? t('shell.save-changes-name', { name: info.name }) : t('shell.main.save-changes-document'),
          detail: t('shell.main.dont-save-changes'),
          buttons: [t('common.save'), t('shell.dont-save'), t('common.cancel')],
          defaultId: 0,
          cancelId: 2,
          noLink: true,
        });
        if (response === 0) {
          sendEvent(win, 'app:command', { command: 'file.saveAndClose', args: null });
          return 'save';
        }
        if (response === 1) {
          windows.forceClose(win);
          return 'discard';
        }
        return 'cancel';
      },
    });

    const context = {
      stores,
      windows,
      openPath,
      fileUrl,
      thumbUrl,
      thumbnailer,
      holdBlob,
      releaseBlob,
      broadcast,
      sendEvent,
      send,
    };

    const base = buildImplementations({ stores, windows, quitting, thumbnailer, iconPath, memoryFiles });
    // Which profile the windows belong to, and the others (profiles-service.js).
    if (profile) {
      try {
        base.profiles = createProfilesService({ profile, stores, broadcast, knownApps: ['home', ...Object.keys(appShortNames)] });
      } catch (err) {
        record('profiles', err);
      }
    }
    // A host namespace that fails to build must not take the whole
    // application with it: the shell's own methods still work, and the window
    // that opens says what it cannot do rather than never appearing.
    let extra = {};
    try {
      extra = namespaces ? await namespaces(context) : {};
    } catch (err) {
      record('namespaces', err);
    }
    if (rekey) {
      try {
        profile.lock = await finishRekey({ base: profile.base, id: profile.id, vault: stores.vault, keys: rekey, folder: stores.dir });
        profile.rekey = null;
      } catch (err) {
        // Left noted: the next open tries again, and the old key still reads what was not sealed again.
        record('profiles', err);
      }
      rekey = null;
    }
    // Merged per namespace, not over it. A host that adds one method to a
    // namespace the shell already has — printing a document beside printing
    // a window — must not take the shell's own methods away with it.
    const merged = { ...base };
    for (const [ns, methods] of Object.entries(extra)) merged[ns] = { ...(merged[ns] || {}), ...methods };
    // What this run offers: the core's channels and the loaded packs', and
    // nothing of a pack that is absent. Read after the namespaces, so a pack
    // that failed to register is told as refused; if the host cannot say,
    // the whole contract, as before packs.
    let offered = null;
    try {
      offered = offers ? offers() : null;
    } catch (err) {
      record('packs', err);
    }
    const methods = offered?.methods || METHODS;
    installIpc(merged, methods);
    installContract({ methods, events: offered?.events || EVENTS, packs: offered?.packs || [], refused: offered?.refused || [] });

    speakAs(stores);
    Menu.setApplicationMenu(buildMenu({ send, appName, appShortNames, appGroups, installed: offered ? offered.packs.map((p) => p.id) : null }));
    // Ctrl and the wheel that the page left alone (over a mail message's
    // sandboxed frame, which the page cannot hear) is Chromium's own request
    // to zoom: it goes to the window as Zoom In or Zoom Out, for the app to
    // zoom its own page. The window's zoom is never used: it scales the
    // ribbon too (owner, 2026-09-24).
    app.on('browser-window-created', (_e, win) => {
      win.webContents.on('zoom-changed', (_ev, direction) => {
        sendEvent(win, 'app:command', { command: direction === 'in' ? 'view.zoomIn' : 'view.zoomOut', args: { wheel: true } });
      });
    });

    nativeTheme.on('updated', () => broadcast('theme:changed', { dark: nativeTheme.shouldUseDarkColors }));

    // Whatever the host wanted done before the first window — and if it
    // throws, a window all the same. Nothing caught this: an exception here
    // left the application running with no window at all, which on Windows
    // never quits either, so it looked like a launch that did nothing. The
    // error handler above turned it from a dialog into a line in errors.log,
    // which made a loud failure a silent one. The log still gets the fault;
    // the person still gets their launcher.
    try {
      await onReady?.(context);
    } catch (err) {
      record('startup', err);
    }

    // Links opened from now on come to this copy (the installer names it on macOS and Linux; Windows is told here).
    // Only the person's installed copy: never a built copy run as a test, which would take a sign-in's return.
    if (isInstalledCopy({ isPackaged: app.isPackaged, platform: process.platform, exe: process.execPath, argv: process.argv, env: process.env, exists: fs.existsSync })) {
      try { app.setAsDefaultProtocolClient(LINK_SCHEME); } catch { /* links still open the copy the installer named */ }
    }
    const startFiles = [...pending, ...argvFiles(process.argv)];
    const startLinks = [...pendingLinks, ...[argvLink(process.argv)].filter(Boolean)];
    if (startFiles.length) startFiles.forEach(openPath);
    else if (startLinks.length) startLinks.forEach(openLink);
    else if (argvAsked(process.argv)) openAsked(argvAsked(process.argv));
    else if (!pendingApps.length && !quietStart()) windows.open({ app: 'home' });
    pendingApps.forEach(openAsked);
  });

  return { app, get windows() { return windows; }, get stores() { return stores; }, openPath, fileUrl, holdBlob };
}

export { fileUrl, holdBlob, releaseBlob, blobUrl, sendEvent, broadcast, path };
// The drawer for EMF and WMF pictures served to the windows, lent by the application.
export { lendPictureDrawer } from './protocol.js';
// The bytes behind a held blob, for the main process's own readers (the AI tools read an attachment so).
export { heldBlob } from './blobs.js';
