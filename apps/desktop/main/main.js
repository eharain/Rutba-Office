// Rutba Office — the main process.
//
// Small on purpose. The shell package owns windows, the protocol, the menu and
// every platform capability; this file only says which app opens which file and
// hands the shell the two namespaces that know about documents and mail.

// First: which profile this run is and which template set it uses, before anything below reads either (template-set-choice.js).
import { SETS_DIR, bundledManifest, PROFILE_NAME, PROFILE } from './template-set-choice.js';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { app as electron, BrowserWindow, dialog, shell } from 'electron';
import { createShell, holdBlob, releaseBlob, blobUrl, broadcast, lendPictureDrawer, sendEvent } from '@rutba/office-shell/electron/main';
import { drawablePicture, setPictureDecoder } from '@rutba/office-formats/picture';
import { decodePicture } from '@rutba/imaging/decode';
import { useClipboard, memoryClipboard, uncollectedClipboard } from '@rutba/office-shell/electron/clipboard';
import { useShortcuts } from '@rutba/office-shell/electron/shortcuts';
import { awake } from '@rutba/office-shell/electron/awake';
import { addonFileUrl } from '@rutba/office-shell/electron/addon-files';
import { fakePower, fakeShortcuts } from '@rutba/office-shell/electron/machine-fakes';

// A check run keeps to a clipboard and global shortcuts of its own, so the
// gate's check processes can run side by side and none touches the person's;
// the gate's machine lane alone uses the computer's, to check them.
// A second profile the profile checks start beside them is a check run too (verify-profiles.js).
const PROFILE_PEER = process.env.RUTBA_PROFILE_PEER || null;
import { createWebSources } from './web-source.js';
import { createNetCameras } from './net-cameras.js';
import { createRemoteMedia } from './remote-media.js';
import { renderJobFrom, renderProfileProblem, refuseRender, quietDialogs, startRender } from './render-run.js';

// Started to render a film, stills or spoken lines from a job file, with no window shown (render-run.js, S15).
const RENDER_JOB = renderJobFrom();
// Only in a profile folder of its own (--user-data-dir), never the person's: refused before the shell starts, so nothing is written or locked.
const RENDER_REFUSED = RENDER_JOB ? renderProfileProblem({ argv: process.argv, personal: path.join(electron.getPath('appData'), PROFILE_NAME) }) : null;
if (RENDER_REFUSED) refuseRender(RENDER_REFUSED, { exit: (code) => electron.exit(code) });
if (RENDER_JOB) {
  // Its window is kept off every screen and off the taskbar, as a check run's are (windows.js), whatever it was asked.
  process.env.RUTBA_WINDOW_DISPLAY = 'offscreen';
  // Nothing it does is heard: a film is mixed offline, and a recording made where there is no encoder plays into nothing.
  electron.commandLine.appendSwitch('mute-audio');
  // And no box reaches the screen: what one would have said goes to the error stream, a question is answered
  // with its cancelId, and one with none ends the run, failed, naming the box.
  quietDialogs(dialog, { exit: (code) => electron.exit(code) });
}

const CHECK_RUN = Boolean(process.env.RUTBA_OFFICE_VERIFY_EDIT || process.env.RUTBA_OFFICE_VERIFY_APPS || process.env.RUTBA_OFFICE_VERIFY_CORPUS || process.env.RUTBA_OFFICE_SMOKE || process.env.RUTBA_SCREENS_FEATURES || PROFILE_PEER);
if (CHECK_RUN && process.env.RUTBA_VERIFY_LANE !== 'machine') {
  useClipboard(memoryClipboard());
  useShortcuts(fakeShortcuts());
  awake.use({ power: globalThis.__rutbaPower = fakePower() });
} else if (CHECK_RUN) {
  // The machine lane uses the computer's clipboard: what its checks write stays out of the person's clipboard history.
  useClipboard(uncollectedClipboard);
}

// Pictures served to the windows (rutba://file): an EMF or a WMF is drawn as
// an SVG, and a picture inside a document that no window draws (a TIFF, a
// Targa) is decoded by the one reader Pictures and Image use.
lendPictureDrawer(drawablePicture);
setPictureDecoder((bytes, name) => ({ type: 'image/png', bytes: decodePicture(bytes, name, { png: true }).png }));
import { appFor, kindFromExtension } from '@rutba/office-formats/sniff';
import { buildExtras, listedExtras } from './build-extras.js';
import { fileAssociations, APPS, APPS_CHOICE_KEY, OFF_UNTIL_CHOSEN, APP_ORDER, APP_GROUPS, APP_EXTENSIONS, OLD_EXTENSIONS, chosenApps } from '@rutba/office-formats/registry';
import { createDocumentHost } from './doc-host.js';
import { createPrintService } from './print.js';
import { createMathMeasurer } from './math-raster.js';
import { createUpdateService } from './updates.js';
import { createTemplateSets } from './template-sets.js';
import { createOAuthService } from './oauth.js';
import { createAnnouncementService } from './announce.js';
import { createDefaultsService } from './defaults.js';
import { createDavService } from './dav-sync.js';
import { createPacksService } from './packs-service.js';
import { planPacks, registerPacks, packView, readPackKeys, readPackSizes, PACK_ORDER } from './app-packs.js';
import { unicodeFont } from './system-fonts.js';
import { LOADED_KEY } from './pack-tools.js';
import { recordPacks, installerLanguages } from './file-types.js';
import { repairPinsHere, PINS_REPAIRED_KEY, pinsDue, pinStamp, installerFolders } from './pin-repair.js';
import { isInstalledCopy } from '@rutba/office-shell/electron/installed-copy';
import { appIdentity } from '@rutba/office-shell/electron/app-identity';
import { readToastBlock, WINDOWS_PAGE } from './windows-toasts.js';
import { installPackResolution, closeAddonsFolder } from '@rutba/office-shell/electron/pack-resolve';
import { addonsForRun } from './addons-wiring.js';
import { loadEngine } from './engine-host.js';
import { windowsLooksIn } from './native-needs.js';
import { PRONUNCIATIONS_KEY } from '@rutba/office-shell/speech-text';
import { createLanguageWords, builtInInUse, codeLabels } from '@rutba/office-shell/electron/language-packs';
import { createFontFinder, fontFiles, systemFontDirs, readFacesOfFile, fontsNeeded, needsOf, fontPackFaces, windowFonts, windowFaces, fontSlots } from '@rutba/office-shell/electron/language-fonts';
import { facesOf } from '@rutba/pdf/truetype';
import { createFirstLanguages } from './first-languages.js';
import { useLanguageWords, languagePacksInUse, speakAs } from '@rutba/office-shell/electron/words';
import { notifyParts } from '@rutba/office-shell/electron/notify-electron';
import { createWatch } from './watch.js';
import { createRequire } from 'node:module';
import { memoryFiles } from './memory-files.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const app = path.resolve(here, '..');

// Kept so the smoke run can drive the same services the windows do.
let services = null;

/**
 * The apps on this computer (app-packs.js, docs/APP-PACKS.md). An installed
 * copy keeps its packs beside the archive, as the installer and Add or remove
 * apps wrote them; a check run may name a folder of its own. With none, a copy
 * run from the source or the portable build, every app is built in.
 */
function packsDir() {
  if (process.env.RUTBA_PACKS_DIR) return path.resolve(process.env.RUTBA_PACKS_DIR);
  if (!electron.isPackaged) return null;
  const dir = path.join(process.resourcesPath, 'packs');
  return fs.existsSync(dir) ? dir : null;
}

/**
 * A copy that carries every pack and has no installer to choose in: the
 * portable build (run from wherever it was unpacked) and the macOS and Linux
 * builds (build/dist.js). It loads its packs like an installed copy, but has
 * nothing to add or remove and writes nothing for an installer to read.
 */
const everyPack = () => electron.isPackaged && !process.env.RUTBA_PACKS_DIR && (process.platform !== 'win32' || Boolean(process.env.PORTABLE_EXECUTABLE_DIR));

/** The keys a pack must be signed with: the build's, in the core; a copy run from the source may be handed a development key's public half. */
const PACK_KEYS_FILE = path.join(app, 'build', 'out', 'pack-keys.json');
function packKeys() {
  const keys = readPackKeys(PACK_KEYS_FILE);
  if (!electron.isPackaged && process.env.RUTBA_PACK_PUBLIC_KEY) keys.push(fs.readFileSync(process.env.RUTBA_PACK_PUBLIC_KEY, 'utf8'));
  return keys;
}

// The taskbar reads an app's tile itself, so in a packaged copy the tiles live unpacked beside the archive.
const builtInTiles = path.join(app, 'resources', 'apps').replace(`${path.sep}app.asar${path.sep}`, () => `${path.sep}app.asar.unpacked${path.sep}`);
let packs = null;
let extras = [];
/** The packs this run loads, found once, before the first window. */
const packsNow = () => (packs ||= planPacks({ dir: packsDir(), keys: packKeys(), version: electron.getVersion(), tilesDir: builtInTiles }));
// Each app's taskbar tile, from its pack: filled in once the packs are found.
const appIcons = {};

/**
 * The app a window is made for when the one asked for is not installed:
 * another installed app that opens the file, in the registry's order, or
 * the launcher, which says which app to add.
 */
function resolveApp({ app: key, file }) {
  const p = packsNow();
  if (!key || key === 'home' || !APPS[key] || p.has(key)) return null;
  const ext = file ? path.extname(String(file)).slice(1).toLowerCase() : '';
  const other = ext ? APP_ORDER.find((k) => p.has(k) && [...(APP_EXTENSIONS[k] || []), ...(OLD_EXTENSIONS[k] || [])].includes(ext)) : null;
  return other ? { app: other } : { app: 'home', query: { missing: key } };
}

/**
 * Newer template sets, fetched and checked with Office's own updates
 * (D-2026-10-21-24): signed by Rutba's key, used from the next start when
 * this Office is new enough for them, kept beside the profile.
 */
function templateSets() {
  const fetchFrom = (url) => fetch(url, { headers: { 'user-agent': 'Rutba-Office', accept: 'application/vnd.github+json' } }).then((r) => {
    if (!r.ok) throw new Error(`The template sets could not be fetched (${r.status}).`);
    return r;
  });
  return createTemplateSets({
    root: SETS_DIR(),
    bundled: bundledManifest(),
    office: process.env.RUTBA_OFFICE_VERSION || electron.getVersion(),
    fetchJson: (url) => fetchFrom(url).then((r) => r.json()),
    fetchText: (url) => fetchFrom(url).then((r) => r.text()),
  });
}
let updates = null;
let shellWindows = null;
// The icon by the clock and the Windows notifications (watch.js), once the profile is open.
let watch = null;
// A run that shows no icon and no notification, and is never kept running by them: every check run, the upgrade
// test's run (tools/upgrade-test.js), and any run started with RUTBA_OFFICE_TRAY=0 (a script that closes the
// last window and waits for Office to end).
const WATCH_QUIET = CHECK_RUN || Boolean(RENDER_JOB) || Boolean(process.env.RUTBA_OFFICE_UPGRADE_REPORT) || process.env.RUTBA_OFFICE_TRAY === '0';

// The document service runs on a thread of its own (doc-host.js, doc-worker.js).
// Voices and languages: found once, before the first window (addons-start.js).
let addonsRun = null;
// The speech engine add-on this run, once loaded (engine-host.js): its namespace is offered to the windows with the packs'.
let engineRun = null;
// The installed font packs' folders (L8), served to the windows as a pack's files are.
let fontRoots = {};
const addonsNow = (stores) => (addonsRun ||= addonsForRun({ isPackaged: electron.isPackaged, office: electron.getVersion(), releaseKeys: packKeys(), userData: electron.getPath('userData'), stores, checkRun: CHECK_RUN }));

/**
 * The English copy Office carries (C15, tools/take-lang-en.mjs): beside the
 * archive in an installed copy, in resources/ when run from the source.
 */
function englishCopyDir() {
  const dir = electron.isPackaged ? path.join(process.resourcesPath, 'languages') : path.join(app, 'resources', 'languages');
  return fs.existsSync(dir) ? dir : null;
}

/**
 * The labels the code uses, by their keys (catalogues/labels.json): what a
 * language pack's words are matched to (L1). The shared labels and each
 * part's own (the Locker, Talk, the colour palette, Sheets' Find), the
 * Locker's only when this build carries it (build-extras.js).
 */
function codeKeys() {
  try {
    const defs = createRequire(import.meta.url)('@rutba/office-ui/catalogues/labels.json');
    return codeLabels(defs, { leaveOut: listedExtras().includes('locker') ? [] : ['locker'] });
  } catch (err) {
    console.error(`[languages] the list of labels could not be read: ${err.message}`);
    return [];
  }
}

// Started here, its engines load while the shell gets the first window ready.
const docHost = createDocumentHost({ holdBlob, releaseBlob, blobUrl }).start();

/** What a pack wants told when a recent file is renamed (Data Files: what a database may read goes with it). */
const renameHooks = [];

/**
 * Renaming a recent file from the launcher: the file on disk moves, and the
 * recent list is told where it went. Refused — with a plain sentence, never
 * a stack trace — when the file is missing, when a file of that name
 * already exists, when the name is empty or has a path separator in it, or
 * when the document is open in a window; an open session has its own idea
 * of the path and would go on saving to a file that no longer answers to
 * that name, so that one has to close first.
 */
async function renameRecent({ stores, doc, path: from, name }) {
  const trimmed = String(name || '').trim();
  if (!from) throw new Error('No file was given to rename.');
  if (!trimmed) throw new Error('Enter a name.');
  if (/[\\/]/.test(trimmed)) throw new Error('The name cannot contain a path separator.');
  if (!fs.existsSync(from)) throw new Error('That file no longer exists.');

  const dir = path.dirname(from);
  const finalName = path.extname(trimmed) ? trimmed : `${trimmed}${path.extname(from)}`;
  const to = path.join(dir, finalName);

  if (to !== from && fs.existsSync(to)) throw new Error('A file with that name already exists.');
  if ((await doc.sessions()).some((s) => s.path === from)) throw new Error('That file is open in a window. Close it first.');

  if (to !== from) fs.renameSync(from, to);
  // The packs that keep something by a file's path are told: a database renamed here reads what it read before (A2.18).
  if (to !== from) {
    for (const hook of renameHooks) {
      try {
        hook(from, to);
      } catch (err) {
        console.error('rename hook:', err?.message || err);
      }
    }
    // The windows that go by its path are told: a Video window with it on the timeline (B218).
    broadcast('recent:renamed', { from, to });
  }
  return stores.recent.rename({ path: from, to });
}

// This Office's version, for every thread to read: a template says the oldest Office it
// needs (Rutba-Office-Templates' manifest), and the document worker lists the gallery.
// A check may stand in another (RUTBA_OFFICE_VERSION) to see what an older Office shows.
process.env.RUTBA_APP_VERSION = process.env.RUTBA_OFFICE_VERSION || electron.getVersion();

// A screenshot build asks for a device scale of its own (`RUTBA_SCREEN_SCALE=2`),
// so a capture is crisp at twice the window's size whatever display it ran on.
if (process.env.RUTBA_SCREEN_SCALE) electron.commandLine.appendSwitch('force-device-scale-factor', process.env.RUTBA_SCREEN_SCALE);
// A check run's microphone is Chromium's own stand-in: a tone, so Record has something to record.
if (process.env.RUTBA_FAKE_MEDIA) electron.commandLine.appendSwitch('use-fake-device-for-media-stream');

// The profile checks' second profile reports what it sees, and answers its own password window (verify-profiles-peer.js).
const peer = PROFILE_PEER ? import('./verify-profiles-peer.js').then((m) => m.startPeer({ report: PROFILE_PEER, profile: PROFILE })) : null;

// A refused render run starts no shell: it has already ended (RENDER_REFUSED above).
if (!RENDER_REFUSED) createShell({
  // The profile's folder is named by it too (template-set-choice.js works that folder out before this runs).
  appName: PROFILE_NAME,
  // Which profile this is: its folder is already Electron's (profile-choice.js), its windows show it.
  profile: PROFILE,
  rendererDir: path.join(app, 'build', 'out'),
  preloadPath: path.join(app, 'build', 'out', 'preload.cjs'),
  iconPath: path.join(app, 'resources', process.platform === 'win32' ? 'icon.ico' : 'icon.png'),
  // One tile per app for the taskbar (build/make-file-icons.js), from the
  // installed packs once they are found: the taskbar reads the file itself,
  // so it lives unpacked beside an archive.
  appIcons,
  appNames: Object.fromEntries(Object.entries(APPS).map(([key, a]) => [key, a.name])),
  appShortNames: Object.fromEntries(Object.entries(APPS).map(([key, a]) => [key, a.short])),
  appGroups: APP_GROUPS,
  // The choice is kept per profile: an app another profile's menu asks for can be off in this one.
  appIsOff: ({ app: key, stores }) => Boolean(APPS[key]) && !chosenApps(stores.settings.get(APPS_CHOICE_KEY, null)).includes(key),
  // Locked files opened in memory, which the Locker fills (extras/locker/memory.js): the shell's file calls and rutba://file ask it first.
  memoryFiles,
  // Kept running by its icon beside the clock after the last window closes, and started there with Windows (watch.js).
  keepsRunning: () => Boolean(watch?.lastWindowClosed()),
  // A render run opens only its own hidden window, never Home.
  startsQuiet: (argv) => Boolean(RENDER_JOB) || Boolean(watch?.startsQuiet(argv)),

  /**
   * Which window a double-clicked file opens. The extension decides, because
   * this runs before the file is read — the deeper sniff happens once the
   * document service actually opens it, and can still redirect. An app that
   * is not installed is never opened (resolveApp).
   */
  appForFile: (file) => appFor(kindFromExtension(file)) || 'home',
  resolveApp,
  // What this run offers its windows: the core's channels and the loaded packs' (app-packs.js).
  offers: () => {
    const offer = packsNow().offer();
    if (engineRun?.methods) Object.assign(offer.methods, engineRun.methods);
    for (const x of extras) {
      const d = x.describe();
      Object.assign(offer.methods, d.methods);
      offer.events.push(...d.events);
      offer.packs.push(d.pack);
    }
    return offer;
  },
  // A pack that carries its own window code is served from its archive.
  packRoots: () => Object.fromEntries(packsNow().packs.filter((p) => p.archive).map((p) => [p.id, p.archive])),
  // A font add-on's fonts, from its own folder and only its fonts; never served as a pack (addon-files.js).
  addonRoots: () => fontRoots,

  namespaces: async ({ stores, holdBlob: hold, windows, sendEvent }) => {
    // The apps on this computer, before anything is built for them; what was
    // loaded is written down for the AI tools (pack-tools.js).
    const plan = packsNow();
    // Keeping watch (watch.js): made before the apps, which report to it through what they tell their windows.
    try {
      // Who this copy is to Windows, as the shell said it at the start (app-identity.js): only the installed copy hands Windows a notification.
      const installedCopy = isInstalledCopy({ isPackaged: electron.isPackaged, platform: process.platform, exe: process.execPath, argv: process.argv, env: process.env, exists: fs.existsSync });
      const identity = appIdentity({ packaged: electron.isPackaged, installed: installedCopy, platform: process.platform, env: process.env });
      watch = createWatch({
        stores,
        windows,
        sendEvent,
        broadcast,
        name: PROFILE_NAME,
        check: WATCH_QUIET,
        // Windows' own switches for notifications, read and never written, and its page for them.
        system: process.platform === 'win32' ? {
          block: () => readToastBlock({ appId: identity.appUserModelId }),
          openSettings: () => {
            // Under the window checks the page is noted, never opened on the screen, as a link is (ipc.js).
            if (WATCH_QUIET) {
              (globalThis.__rutbaCheckOpened ||= []).push(WINDOWS_PAGE);
              return;
            }
            shell.openExternal(WINDOWS_PAGE).catch(() => {});
          },
        } : null,
        parts: notifyParts({
          iconPath: path.join(app, 'resources', process.platform === 'win32' ? 'icon.ico' : 'icon.png'),
          windows,
          check: WATCH_QUIET,
          installed: installedCopy,
          toasts: identity.toasts,
          // It starts as this profile, whichever is marked to open first; one that is not the first is under a name of its own in Windows' list.
          startArgs: PROFILE?.id ? [`--profile=${PROFILE.id}`] : [],
          startName: PROFILE?.isDefault === false ? `co.techstyle.rutba.office.${PROFILE.id}` : null,
        }),
        // The apps installed and turned on in this profile.
        apps: () => chosenApps(stores.settings.get(APPS_CHOICE_KEY, null)).filter((k) => packsNow().ids().includes(k)),
        quit: () => electron.quit(),
        // An update that has come down and waits for Office to quit.
        update: () => {
          const u = updates?.state?.();
          if (u?.state !== 'ready') return null;
          // Installed unasked only where quitting Office would install it: automatic updates on, and not the portable copy (updates.js).
          const unasked = u.automatic !== false && !(process.env.PORTABLE_EXECUTABLE_DIR || process.env.PORTABLE_EXECUTABLE_FILE);
          return { version: u.available || u.version || '', unasked, run: () => updates.install().catch(() => null) };
        },
        speak: () => speakAs(stores),
      });
    } catch (err) {
      console.error(`watch: ${err?.stack || err}`);
      watch = null;
    }
    // What a pack tells its windows is heard by the watch too.
    const told = watch ? watch.hear : broadcast;
    for (const p of plan.packs) {
      const tile = p.tiles?.find((t) => t.app === p.id)?.icon;
      if (tile) appIcons[p.id] = tile;
    }
    for (const r of plan.refused) console.error(`[packs] ${r.reason}`);
    // Built before the mail service, which needs it to fetch an access token
    // for an account that was added by signing in rather than by typing a
    // password.
    const oauth = createOAuthService({ stores, broadcast });
    // Equations printed as Chromium lays their MathML out — see math-raster.js.
    const math = createMathMeasurer();
    // What the document service's thread asks of the main process: an
    // equation laid out by Chromium, a word taught to a window's spelling
    // underline, a proofing setting written to the store.
    docHost.provide({
      measureMath: (list) => math.measure(list),
      teach: (winId, word, add) => {
        const ses = winId == null ? null : BrowserWindow.fromId(winId)?.webContents?.session;
        if (!ses) return;
        if (add) ses.addWordToSpellCheckerDictionary?.(word);
        else ses.removeWordFromSpellCheckerDictionary?.(word);
      },
      setting: (key, value) => stores.settings.set(key, value),
    });
    // Unsaved work is written to a copy in the profile every half minute,
    // and the copy is deleted the moment the document is saved or closed. What
    // is left in that folder at start-up is what a crash took.
    docHost.init({ recoveryDir: path.join(stores.dir, 'recovery'), locale: electron.getLocale?.() || 'en-GB', settings: stores.settings.all() });
    const { doc } = await docHost.ready();
    stores.settings.set(LOADED_KEY, plan.ids());

    // The apps chosen on the installer's page, taken over before any window
    // reads the choice. The kinds of file Windows is told about are those of
    // the apps installed, and of those, the apps chosen.
    const installed = (apps) => (apps || APP_ORDER).filter((k) => plan.has(k));
    const defaults = createDefaultsService({ associations: fileAssociations({ apps: installed() }), associationsFor: (apps) => fileAssociations({ apps: installed(apps) }), stores });
    await defaults.adoptInstallerChoice().catch(() => {});

    // Voices and languages (C4, C13): this start's, and the service that adds, removes and updates them.
    const addonsHere = addonsNow(stores);
    // The windows' words from the language packs added, and English from its copy (L1, C15).
    const languageWords = createLanguageWords({ keys: codeKeys(), copyDir: englishCopyDir(), addons: () => addonsHere.start.registry.list(), log: (line) => console.error(`[languages] ${line}`) });
    // Fonts for the languages (L8): the font packs here, served to the windows,
    // and this computer's own fonts, read only when a language is added or a
    // version starts for the first time.
    const faces = readFacesOfFile(facesOf);
    let packFaces = null;
    const packFacesNow = () => {
      if (packFaces) return packFaces;
      const fontPacks = addonsHere.start.registry.list().filter((a) => a.kind === 'font' && a.dir);
      fontRoots = Object.fromEntries(fontPacks.map((a) => [a.id, a.dir]));
      return (packFaces = fontPackFaces(fontPacks, faces));
    };
    const FIRST_FACES_KEY = 'fonts.systemFirst';
    let hasFont = null;
    const fontsFor = async ({ tags, installed, offered }) => {
      hasFont ||= createFontFinder({ files: () => fontFiles(systemFontDirs()), faces });
      const { add } = await fontsNeeded({ tags, has: hasFont, installed, offered });
      // The computer's own face for a language that wants its style first, for its windows.
      const first = { ...(stores.settings.get(FIRST_FACES_KEY, {}) || {}) };
      for (const tag of tags) {
        for (const row of needsOf(String(tag).replace(/^lang-/, '')).filter((r) => r.first)) {
          const family = await hasFont(row);
          if (family) first[row.pack] = family; else delete first[row.pack];
        }
      }
      stores.settings.set(FIRST_FACES_KEY, first);
      return add;
    };
    const fontsForWindow = (tag) => {
      const urlOf = (f) => addonFileUrl(f.pack, f.rel);
      const list = windowFonts(tag, { packFaces: packFacesNow(), urlOf, systemFirst: stores.settings.get(FIRST_FACES_KEY, {}) || {} });
      // Every installed pack's faces are loaded, so a face named by a title or a caption draws in any window (S37).
      const faces = windowFaces(list, packFacesNow(), urlOf);
      return list.length || faces.length ? { faces, ...fontSlots(list) } : null;
    };
    useLanguageWords({ ...languageWords, fontsFor: fontsForWindow });
    // The language the windows will ask for, made while the first one is got ready (about a tenth of a second each).
    setImmediate(() => {
      try {
        languageWords.wordsFor(stores.settings.get('language', null) || electron.getLocale() || 'en');
      } catch {
        // Made when the first window asks instead.
      }
    });
    const addons = addonsHere.service({
      stores,
      broadcast,
      app: electron,
      bundledDir: path.join(app, 'resources', 'addons-feed'),
      updatesOn: () => stores.settings.get('updates.automatic', true) !== false,
      engineState: () => (engineRun ? { engine: engineRun.engine, problem: engineRun.problem, runtime: engineRun.runtime } : null),
      // Restart asks as an update's does: not over unsaved work.
      openWindows: () => (shellWindows ? shellWindows.all().map((w) => shellWindows.infoFor(w)) : []),
      // The languages, for Voices and languages (L4, L6): the list, coverage counted here, and those in use.
      languages: { known: (packs) => languageWords.known(packs), coverageOf: (id) => languageWords.coverageOf(id), inUse: () => languagePacksInUse(), fontsFor, builtInInUse: () => builtInInUse(stores.settings.get('language', null) || electron.getLocale()) },
    });
    packFacesNow();
    // The languages chosen on the installer's page, or the computer's own offered on Home (L5).
    const firstLanguages = createFirstLanguages({
      stores, addons, office: electron.getVersion(),
      chosen: () => (process.platform === 'win32' && electron.isPackaged && !process.env.PORTABLE_EXECUTABLE_DIR ? installerLanguages() : Promise.resolve(null)),
      preferred: () => electron.getPreferredSystemLanguages?.() || [electron.getLocale()],
      windowLanguage: () => stores.settings.get('language', null) || electron.getLocale(),
      chosenLanguage: () => stores.settings.get('language', null) || '',
      // Read before the update service below moves it on to this version: a copy installed fresh has none.
      ranBefore: stores.settings.get('updates.lastRun', null),
      log: (line) => console.error(`[languages] ${line}`),
    });
    // A while after the first window: what was chosen added, then, once per
    // version, the fonts the languages here need (L8).
    setTimeout(() => {
      // Then what the add-ons here still lack: an addition Office closed on, or a voice left without its model (2.26.1).
      firstLanguages.atStart().catch(() => {}).then(() => addons.fontsCheck()).catch(() => {}).then(() => addons.needsCheck()).catch(() => {});
    }, 20_000).unref?.();
    // The speech engine, if one may be used: its main run like an app pack's, with a time budget (C6, C13).
    // What it imports is only what it carries (pack-resolve.js).
    if (addonsHere.folder) closeAddonsFolder(addonsHere.folder.dir);
    // The pronunciation list (Voices and languages) is read at each call, so a change counts from the next line said (S32).
    engineRun = await loadEngine({ registry: addonsHere.start.registry, contract: addonsHere.contract, electron: await import('electron'), words: () => stores.settings.get(PRONUNCIATIONS_KEY, []),
      // A check run may say that Windows' libraries are in a folder of its own (verify-real-voice.js, verify-read-aloud.js): a computer without the runtime.
      libraries: () => (CHECK_RUN && process.env.RUTBA_CHECK_LIBRARIES ? [process.env.RUTBA_CHECK_LIBRARIES] : windowsLooksIn()) });
    if (engineRun.problem) console.error(`[addons] ${engineRun.problem}`);
    electron.once('will-quit', () => engineRun?.stop());

    services = {
      // Home's first-start offer of languages beside the service's own calls (L5).
      addons: { ...addons, offer: firstLanguages.offer, takeOffer: firstLanguages.takeOffer, dismissOffer: firstLanguages.dismissOffer },
      ...engineRun.namespaces,
      // Every call answered from the service's thread. A window's Open waits
      // on the file and its unzipping (documents.js, `openAsync`), and its
      // Save compresses the parts on the thread pool (`saveAsync`), so
      // neither holds the thread's other documents either. The checks,
      // which read a file the moment they save it, are handed the service
      // as a function call (`directDoc` below). A recovered copy's password
      // is tried on the password threads (`recoverAsync`), as Open's is.
      doc: { ...doc, open: doc.openAsync, save: doc.saveAsync, saveNow: doc.save, recover: doc.recoverAsync },
      // Paper and PDFs, for every kind of document. It asks the document
      // service where the pages fall and hands the result to a hidden window.
      print: createPrintService({ docs: doc, holdBlob: hold, checkRun: CHECK_RUN }),
      update: updates = createUpdateService({
        stores,
        // An update waits for the voices and languages on this computer to be ready for it (C11).
        addons,
        // Whether each window holds work not saved: Restart and update asks first.
        openWindows: () => (shellWindows ? shellWindows.all().map((w) => shellWindows.infoFor(w)) : []),
        // Heard by the watch too: an update that comes down while Office sits by the clock is installed then (watch.js).
        broadcast: told,
        // Its notice waits while a window is on air or recording, and shows afterwards (S51).
        occupied: awake,
        // A newer signed template set is looked for with Office's own update (template-sets.js).
        templates: templateSets(),
        // A download shows on every window's taskbar button while it runs.
        taskbar: (fraction) => {
          for (const w of BrowserWindow.getAllWindows()) {
            try {
              w.setProgressBar(fraction);
            } catch {
              // A window on its way out.
            }
          }
        },
      }),
      announce: createAnnouncementService({ stores, broadcast }),
      defaults,
      oauth,
      // Renaming touches the file system and the document service both,
      // which the shell's own `app` namespace knows about neither — so this
      // adds just the one method, on top of recent(), addRecent() and
      // removeRecent() the shell already provides.
      app: {
        renameRecent: (p) => renameRecent({ stores, doc, ...p }),
      },
      // A web page as a picture source; the shell's own capture namespace knows nothing of them.
      // A network camera as one too (net-cameras.js): read only while a studio window shows it.
      // And sound or video at a web address fetched into a file, for Video's audio library (remote-media.js).
      capture: { ...createWebSources({ allowLoopback: CHECK_RUN, ...(CHECK_RUN && process.env.RUTBA_WEB_PIXELS ? { share: () => false } : {}) }), ...createNetCameras({ stores, send: sendEvent, checkRun: CHECK_RUN }), ...createRemoteMedia({ allowLoopback: CHECK_RUN }) },
    };

    // Each installed app registers itself (app-packs.js, <id>-pack.js), handed
    // the core's stores and services, and `packs`, through which it reaches
    // another app's service only when that app is there. Mail before Contacts
    // or after makes no difference: each reaches the other when asked.
    const view = packView({ plan, services });
    // A pack that carries its code finds the core's packages as the core does (pack-resolve.js).
    if (plan.source === 'files') installPackResolution({ packsDir: plan.dir, coreFile: fileURLToPath(import.meta.url) });
    await registerPacks(plan, {
      stores,
      broadcast: told,
      // To one window alone (Talk: a meeting's signalling goes to the window that holds it).
      sendEvent,
      holdBlob: hold,
      doc,
      oauth,
      packs: view,
      onRecentRenamed: (fn) => renameHooks.push(fn),
      // A system font that draws Arabic and Hebrew, for a PDF a pack writes (Mail's archive).
      unicodeFont,
      // The in-memory table, for a locked file a pack opens (PDF): its getter, as the table is set at each unlock.
      memoryFiles,
      // How this copy is started for a render run of its own (Video's export for the AI tools): the same program, with the same packs.
      renderLaunch: () => ({ exe: process.execPath, args: electron.isPackaged ? [] : [app], packsDir: packsDir() }),
    }, { services, record: (kind, err) => console.error(`${kind}: ${err?.stack || err}`) });

    // The watch's own calls, and what Talk, Mail and Calendar know reported to it.
    if (watch) {
      services.notify = watch.service;
      for (const follow of [() => watch.watchTalk(view.service('talk')), () => watch.watchMail(view.service('mail')), () => watch.watchCalendar(view.service('calendar'))]) {
        try {
          follow();
        } catch (err) {
          console.error(`watch: ${err?.stack || err}`);
        }
      }
    }
    // Calendar and contacts accounts: CalDAV and CardDAV servers, kept in step
    // with whichever of the two apps are installed (dav-sync.js keeps to those).
    services.dav = createDavService({ stores, calendar: view.service('calendar'), contacts: view.service('contacts'), broadcast });
    // Add or remove apps (packs-service.js).
    services.packs = createPacksService({ plan, stores, broadcast, version: electron.getVersion(), keys: packKeys(), dir: plan.source === 'files' && !everyPack() ? plan.dir : null, sizes: readPackSizes(PACK_KEYS_FILE), app: electron });
    // Code this build carries only when it was made with its switch (build-extras.js).
    extras = await buildExtras();
    for (const x of extras) Object.assign(services, await x.register({ stores, broadcast, doc, electron, windows: () => BrowserWindow.getAllWindows() }));
    return services;
  },

  /**
   * After the first window is up.
   *
   * Normally that means starting the update rhythm — quietly, and not for
   * twenty-five seconds, because the first moments after launch belong to
   * whatever the person opened the application to do.
   *
   * The two verification runs take this over instead: `npm run smoke`
   * photographs every window, `npm run verify:edit` types into two of them.
   * Neither should ever contact GitHub, so neither starts the updater.
   */
  onReady: async ({ windows, stores }) => {
    shellWindows = windows;
    // The icon goes by the clock; a window looked at has seen what it shows; quitting takes the icon away.
    if (watch) {
      try {
        watch.start();
        electron.on('browser-window-focus', (_e, win) => {
          try { watch.focused(windows.infoFor(win).app); } catch { /* a window on its way out */ }
        });
        electron.once('will-quit', () => watch.stop());
      } catch (err) {
        console.error(`watch: ${err?.stack || err}`);
      }
    }
    // The first window is up: this set of add-ons starts (C13).
    addonsRun?.start.reached();
    // A check run contacts nothing: not GitHub for updates (never started
    // here) and not office.rutba.io for the notice board. Its launcher used
    // to make that request, and an aborted one threw a dialog onto the
    // owner's screen in the middle of a run.
    if (process.env.RUTBA_OFFICE_VERIFY_EDIT || process.env.RUTBA_OFFICE_VERIFY_APPS || process.env.RUTBA_OFFICE_VERIFY_CORPUS || process.env.RUTBA_OFFICE_SMOKE || PROFILE_PEER) {
      stores.settings.set('announcements.enabled', false);
      stores.settings.set('updates.automatic', false);
      // Nor does it take its look from the machine. Left on 'system', a
      // computer in dark mode drew every window dark, and a check that reads
      // an unfilled cell as white or clear failed there and passed everywhere
      // else — a verdict on the operating system's setting, not the code.
      // `RUTBA_SMOKE_THEME` still asks for the dark captures on purpose.
      stores.settings.set('theme', 'light');
      // And its words in English, which is what the checks read, whatever the
      // machine speaks; `RUTBA_LANGUAGE=ur` asks for another on purpose (the
      // Urdu captures, the Urdu checks).
      stores.settings.set('language', process.env.RUTBA_LANGUAGE || 'en');
      // And every app and add-on, as a person who chose them all: the checks
      // and the captures reach every app from the launcher. Choose apps' own
      // check takes this away to see a first start.
      // A profile started by the checks can be told to keep some off.
      const keptOff = PROFILE_PEER ? JSON.parse(process.env.RUTBA_PROFILE_PEER_PLAN || '{}').appsOff || [] : [];
      stores.settings.set(APPS_CHOICE_KEY, { off: [], on: OFF_UNTIL_CHOSEN.filter((k) => !keptOff.includes(k)), addons: ['ai'] });
    }

    // A render run (render-run.js): its own profile, made for it, with Video
    // on; it contacts nothing, starts no updater, touches no pin, shortcut or
    // file type, and ends with its job's exit code.
    if (RENDER_JOB) {
      stores.settings.set('announcements.enabled', false);
      stores.settings.set('updates.automatic', false);
      const choice = stores.settings.get(APPS_CHOICE_KEY, null) || {};
      if (!chosenApps(choice).includes('video')) stores.settings.set(APPS_CHOICE_KEY, { ...choice, off: (choice.off || []).filter((k) => k !== 'video'), on: [...new Set([...(choice.on || []), 'video'])] });
      startRender({
        windows,
        jobFile: RENDER_JOB,
        exit: (code) => electron.exit(code),
        // The person's pronunciation list, handed in by the command: the voices say the words as Office does (S32, S33).
        onJob: (job) => { if (Array.isArray(job.pronunciations)) stores.settings.set(PRONUNCIATIONS_KEY, job.pronunciations); },
      });
      return undefined;
    }

    // The packs installed, written where the next installer reads them, so it
    // opens on what is here (docs/APP-PACKS.md 5.3), a pack that would not
    // load among them, so the next installer writes it again. An installed copy only.
    const plan = packsNow();
    if (plan.source === 'files' && process.platform === 'win32' && electron.isPackaged && !everyPack() && !CHECK_RUN) {
      recordPacks([...new Set([...plan.ids(), ...plan.refused.map((r) => r.id)])].filter((id) => PACK_ORDER.includes(id))).catch(() => {});
    }

    // `--import-accounts=<file>` sets up the accounts in a file before the
    // first window: how an administrator's file, or another client's,
    // becomes a working Mail without a dialog per address. `--accounts=a,b`
    // picks addresses from it, `--sync` fetches each new inbox, and with
    // `--quit` the application leaves rather than opening a window. What
    // happened is printed — addresses and outcomes, never a password.
    const importFlag = process.argv.find((a) => a.startsWith('--import-accounts='));
    if (importFlag) {
      const file = importFlag.slice('--import-accounts='.length).replace(/^"|"$/g, '');
      const onlyFlag = process.argv.find((a) => a.startsWith('--accounts='));
      const only = onlyFlag ? onlyFlag.slice('--accounts='.length).split(',').map((e) => e.trim()).filter(Boolean) : null;
      const report = { file };
      try {
        if (!services?.mail) throw new Error('Mail is not installed on this computer: add it with Add or remove apps.');
        report.result = await services.mail.importAccounts({ path: file, only, test: true });
        if (process.argv.includes('--sync')) {
          report.synced = [];
          for (const added of report.result.added) {
            try {
              const r = await services.mail.sync({ accountId: added.id, limit: 100 });
              report.synced.push({ email: added.email, added: r.added, total: r.total });
            } catch (err) {
              report.synced.push({ email: added.email, error: err?.message || String(err) });
            }
          }
        }
      } catch (err) {
        report.error = err?.message || String(err);
      }
      // Written synchronously: on Windows a pipe is asynchronous, and an
      // exit right after console.log can lose the line.
      try {
        fs.writeSync(1, `[import-accounts] ${JSON.stringify(report)}\n`);
      } catch {
        console.log(`[import-accounts] ${JSON.stringify(report)}`);
      }
      if (process.argv.includes('--quit')) {
        setTimeout(() => electron.exit(report.error ? 1 : 0), 300);
        return undefined;
      }
    }

    // Every half minute, whatever is unsaved. Nothing is written for a
    // document that has not changed since its last copy, so an open workbook
    // costs nothing to leave open.
    if (!process.env.RUTBA_OFFICE_VERIFY_CORPUS) {
      const timer = setInterval(() => {
        Promise.resolve()
          .then(() => services.doc?.autosaveAsync?.())
          .catch((err) => console.error('autosave:', err?.message || err));
      }, Number(process.env.RUTBA_AUTOSAVE_MS || 30000));
      timer.unref?.();
    }

    // A closed window frees the documents it opened. The session is the
    // engine and everything it holds — a deck's pictures, a document's
    // pages — and nothing let go of it before this.
    const { app: electronApp, BrowserWindow } = await import('electron');
    electronApp.on('browser-window-created', (_e, win) => {
      const id = win.id;
      win.once('closed', async () => {
        const gone = (await Promise.resolve(services.doc?.closeWindow?.(id)).catch(() => [])) ?? [];
        if (!gone.length) return;
        // A presenter window shows a deck its editor holds open. With the
        // editor gone the deck is gone, and a window left showing it would
        // fail every call it made: the show ends with its editor.
        for (const other of BrowserWindow.getAllWindows()) {
          let presenting = null;
          try {
            presenting = new URL(other.webContents.getURL()).searchParams.get('presenter');
          } catch {
            presenting = null;
          }
          if (presenting && gone.includes(presenting)) other.close();
        }
      });
    });

    // A check run ends by exiting, pass or fail — including when the check
    // itself throws. Without this, an error raised before the first window
    // (a corpus run pointed at no folder, say) left an application with no
    // windows, which never quits: `npm run verify:corpus` hung for as long as
    // anyone let it, having printed the reason and then waited forever.
    const finish = async (run) => {
      const { app: electronApp } = await import('electron');
      // The code a run ends with is its verdict; say what was handed over and
      // what the process ended on, so an exit code the run never chose shows.
      process.once('exit', (code) => console.log(`     [exit] the process ended with ${code}`));
      try {
        const code = (await run()) ? 0 : 1;
        console.log(`     [exit] the run hands app.exit ${code}`);
        return electronApp.exit(code);
      } catch (err) {
        console.error(`the check run stopped: ${err?.stack || err?.message || err}`);
        return electronApp.exit(1);
      }
    };

    // The document service as the checks call it: a function that answers,
    // saving at once, as their reads expect; opening as a window opens.
    const directDoc = () => ({ ...docHost.direct, open: docHost.direct.openAsync, saveNow: docHost.direct.save });
    // tools/upgrade-test.js: what this copy read from the profile an older
    // version left, the update feed, and whether its first window came up.
    if (process.env.RUTBA_OFFICE_UPGRADE_REPORT) {
      return finish(async () => {
        const { upgradeReport } = await import('./upgrade-report.js');
        return upgradeReport({ stores, windows, out: process.env.RUTBA_OFFICE_UPGRADE_REPORT, feed: process.env.RUTBA_UPGRADE_FEED !== '0' });
      });
    }
    if (process.env.RUTBA_OFFICE_VERIFY_EDIT) {
      return finish(async () => {
        const { verifyEditing } = await import('./verify-edit.js');
        return verifyEditing({ windows, doc: directDoc() });
      });
    }
    if (process.env.RUTBA_OFFICE_VERIFY_APPS) {
      return finish(async () => {
        const { verifyApps } = await import('./verify-apps.js');
        // Always seeded. A check that only passes because the developer happens
        // to have imported an archive last week is not a check.
        const { seedMail } = await import('./seed-mail.js');
        await seedMail({ stores, mail: services?.mail }).catch((e) => console.error('the mail fixture failed:', e.message));
        return verifyApps({ windows, doc: directDoc(), broadcast, update: updates, idle: (limit) => docHost.idle(limit) });
      });
    }
    if (process.env.RUTBA_OFFICE_VERIFY_CORPUS) {
      // Every file in a folder, opened for real, one window at a time.
      return finish(async () => {
        const { verifyCorpus } = await import('./verify-corpus.js');
        return verifyCorpus({ windows, doc: directDoc(), appForFile: (file) => appFor(kindFromExtension(file)) || 'home' });
      });
    }
    if (process.env.RUTBA_OFFICE_SMOKE) {
      return finish(async () => {
        // `RUTBA_SCREENS_FEATURES`: the screens build's feature captures,
        // each a window driven into the state that shows one feature.
        if (process.env.RUTBA_SCREENS_FEATURES) {
          const { runFeatureScreens } = await import('./screen-run.js');
          if (process.env.RUTBA_SMOKE_THEME) stores.settings.set('theme', process.env.RUTBA_SMOKE_THEME);
          return runFeatureScreens({
            windows,
            outDir: process.env.RUTBA_SMOKE_OUT || path.join(app, 'build', 'screens', 'features'),
            samples: process.env.RUTBA_SCREENS_SAMPLES,
            doc: directDoc(),
            stores,
            mail: services?.mail,
            broadcast,
          });
        }
        const { runSmoke } = await import('./smoke.js');
        return runSmoke({
          windows,
          outDir: process.env.RUTBA_SMOKE_OUT || path.join(app, 'build', 'smoke'),
          stores,
          mail: services?.mail,
          refusedPacks: () => packsNow().refused,
        });
      });
    }
    // The profile checks' second profile: what it was asked to do, beside the first, and no updater.
    if (peer) {
      (await peer).ready({ stores, services, windows });
      return undefined;
    }
    // The kinds of file Windows sends here follow the apps chosen, again after an update's installer
    // registered them all: a little after start, out of the way of the first window.
    // The person's installed copy only (installed-copy.js): a built copy run as a test, on a scratch
    // profile with other apps chosen, would take their file types away from the copy they use.
    const personsCopy = isInstalledCopy({ isPackaged: electron.isPackaged, platform: process.platform, exe: process.execPath, argv: process.argv, env: process.env, exists: fs.existsSync });
    if (personsCopy || process.platform !== 'win32') setTimeout(() => services?.defaults?.followAtStart().catch(() => {}), 8000).unref?.();
    // Pins and shortcuts left pointing at a copy of Office that is gone, or is
    // only its program after a move between everyone and this person, start
    // this copy instead (pin-repair.js). The person's installed copy only: never
    // a built copy run as a test, which would take their pins for itself.
    // Once for each version and folder of this copy, and again when the
    // installer's other folder comes to hold only a program (pinStamp). Not when the app is
    // quitting, and recorded only when every shortcut it meant to change took
    // the change: one it could not write (locked, offline) is tried next start.
    if (!CHECK_RUN && personsCopy) {
      let quitting = false;
      electron.once('before-quit', () => { quitting = true; });
      setTimeout(() => {
        try {
          const exe = process.execPath;
          const version = electron.getVersion();
          const folders = installerFolders(process.env);
          const here = { version, exe, folders, exists: fs.existsSync };
          if (quitting || !pinsDue({ ...here, last: stores.settings.get(PINS_REPAIRED_KEY, '') })) return;
          const { failed } = repairPinsHere({ shell, fs, exe, appData: electron.getPath('appData'), desktop: electron.getPath('desktop'), env: process.env });
          if (!failed) stores.settings.set(PINS_REPAIRED_KEY, pinStamp(here));
        } catch { /* a shortcut it could not read stays as it was */ }
      }, 10000).unref?.();
    }
    return updates?.start();
  },
});

export { holdBlob };
