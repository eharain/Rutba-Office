// The bridge, generated from the contract.
//
// Bundled to CommonJS by the desktop app's build so it can run in a sandboxed
// preload. Nothing here decides policy — it only forwards the calls the
// contract names, which is why adding a capability means editing one list.
//
// Which calls, it asks once as it starts: the methods and events of this run,
// the core's and the loaded packs' (contract.js), and the packs themselves. A
// sandboxed preload can import nothing at run time, so the answer comes in
// one synchronous request rather than from a list it was built with. A
// method of a pack that is not installed is then not on the bridge at all.
// Should the request ever go unanswered, the window is offered the core's
// methods alone, never every pack's.

import { contextBridge, ipcRenderer, sharedTexture, webUtils } from 'electron';
import { CHANNEL_PREFIX, CONTRACT_CHANNEL, WORDS_CHANNEL, coreMethods, coreEvents } from '../contract.js';

function askContract() {
  try {
    const answer = ipcRenderer.sendSync(CONTRACT_CHANNEL);
    if (answer && answer.methods && Array.isArray(answer.events)) return answer;
  } catch {
    // Answered below with the core's own list.
  }
  return { methods: coreMethods(), events: coreEvents(), packs: [], refused: [] };
}

const contract = askContract();
const METHODS = contract.methods;
const EVENTS = contract.events;
const api = { __contract: { methods: METHODS, events: EVENTS, packs: contract.packs || [], refused: contract.refused || [] } };

for (const [ns, names] of Object.entries(METHODS)) {
  api[ns] = {};
  for (const name of names) {
    const channel = `${CHANNEL_PREFIX}/${ns}:${name}`;
    api[ns][name] = (payload) => ipcRenderer.invoke(channel, payload ?? {});
  }
}

// Events are one-way, backend to renderer. Handlers are stored per channel so a
// window that reloads does not leak the previous document's listeners.
api.on = (event, handler) => {
  if (!EVENTS.includes(event)) throw new Error(`unknown event: ${event}`);
  const channel = `${CHANNEL_PREFIX}/event/${event}`;
  const wrapped = (_e, payload) => handler(payload);
  ipcRenderer.on(channel, wrapped);
  return () => ipcRenderer.removeListener(channel, wrapped);
};

// Where a dropped file lives on disk. Electron 32 took `File.path` away and
// left this in its place, and it can only be asked from the preload: without
// it every drop arrived with no path, and dragging a file onto a window did
// nothing at all. A file that is not on disk answers null.
api.pathOf = (file) => {
  try {
    return webUtils.getPathForFile(file) || null;
  } catch {
    return null;
  }
};

// A picture the main process shares from the graphics card (a web page source),
// as a VideoFrame with what was said of it. A handler draws it at once: it is
// closed when they have all returned. The call answered lets go of the handler.
const onTexture = new Set();
api.onTexture = (handler) => {
  if (!sharedTexture) return () => {};
  if (!onTexture.size) {
    sharedTexture.setSharedTextureReceiver(async ({ importedSharedTexture }, about) => {
      let picture = null;
      try {
        picture = importedSharedTexture.getVideoFrame();
        for (const fn of onTexture) fn(picture, about);
      } finally {
        picture?.close();
        importedSharedTexture.release();
      }
    });
  }
  onTexture.add(handler);
  return () => { onTexture.delete(handler); };
};

// The window's own identity, handed over at creation time so the renderer knows
// which app it is before it has asked anything.
api.boot = () => {
  const q = new URLSearchParams(globalThis.location?.search || '');
  return {
    app: q.get('app') || 'home',
    file: q.get('file') || null,
    platform: process.platform,
    arch: process.arch,
    versions: { electron: process.versions.electron, chrome: process.versions.chrome, node: process.versions.node },
  };
};

// The window's words in its language, from the language's pack when one is
// installed (L1): asked once, synchronously, by renderer/language.js before any
// app loads, so every table of words made as the apps load is already in it.
// No answer leaves the window with its built-in words.
api.__words = (tag) => {
  try {
    return ipcRenderer.sendSync(WORDS_CHANNEL, String(tag || '')) || null;
  } catch {
    return null;
  }
};

contextBridge.exposeInMainWorld('rutbaOffice', api);
