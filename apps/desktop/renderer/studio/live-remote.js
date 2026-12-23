// Live Broadcast's answers to the AI tools (live_*; the main process's
// live-tools.js asks through office-shell live-remote.js). Plain functions over
// what the window gives them, so they are tested without a window. What is
// answered goes to an AI app, in English as every tool's answer is. A change is
// refused here while on air or counting down, whatever was checked before.

import { saveScene, renameScene, moveScene } from '@rutba/studio/stack';

const ON_AIR = 'Live Broadcast is on air, so the AI tools only read it. Nothing was changed.';
const TRYING = 'Live Broadcast is being tried on this computer, so the AI tools only read it. Nothing was changed.';
/** Why nothing is changed just now; null when it may be. */
const heldWhy = (view) => { const at = view.phase(); return at === 'off' ? null : at === 'trying' ? TRYING : ON_AIR; };
const STILL_OPENING = 'Live Broadcast is still opening. Ask again in a moment.';
const CAPTURED = new Set(['screen', 'window', 'camera', 'web', 'netcam', 'guest']);

/** The windows, screens and cameras there are that the frame does not hold, the cameras first. */
export function spareOf(stack, sources, devices) {
  const firstCamera = devices.cameras[0]?.id || '';
  const has = (kind, ref) => stack.items.some((it) => (kind === 'camera' ? it.kind === 'camera' && (it.ref || firstCamera) === ref : it.ref === ref));
  const out = [];
  for (const s of sources || []) if ((s.kind === 'screen' || s.kind === 'window') && !has(s.kind, s.id)) out.push({ kind: s.kind, ref: s.id, name: s.name, thumb: s.thumbnail, aspect: s.display?.width && s.display?.height ? s.display.width / s.display.height : 16 / 9 });
  for (const c of devices.cameras) if (!has('camera', c.id)) out.push({ kind: 'camera', ref: c.id, name: c.name, thumb: null, aspect: 16 / 9 });
  // The cameras first: there are few of them, and many windows.
  return [...out.filter((x) => x.kind === 'camera'), ...out.filter((x) => x.kind === 'screen'), ...out.filter((x) => x.kind === 'window')];
}

/** The microphones the sound does not hold. */
export function spareSoundsOf(stack, devices) {
  const firstMic = devices.mics[0]?.id || '';
  return devices.mics.filter((m) => !stack.sounds.some((s) => s.kind === 'mic' && (s.ref || firstMic) === m.id)).map((m) => ({ kind: 'mic', ref: m.id, name: m.name }));
}

/** A web page by the person's own name for it, else by its site alone: the rest of an address may hold a key. */
export function webName(it) {
  let host = '';
  try { host = new URL(it.ref).hostname; } catch { /* no address to name it by */ }
  const label = String(it.label || '');
  return label && !(host && label.toLowerCase().includes(host.toLowerCase())) ? label : host || 'Web page';
}

const kindWord = (kind) => (kind === 'mic' ? 'microphone' : kind);

// A window or a camera with no permission yet has no name to choose it by.
function choices(stack, sources, devices) {
  const named = devices.labelled ? devices : { cameras: [], mics: [] };
  return [...spareOf(stack, sources, named), ...spareSoundsOf(stack, named)];
}

const scenesOf = (view) => [
  ...view.stack().scenes.map((sc) => ({ key: sc.key, name: sc.name, fixed: false })),
  ...view.fixed().map((sc) => ({ key: sc.key, name: sc.name, fixed: true })),
];

/** A scene by its number as listed, or by its name. */
function findScene(view, asked) {
  const list = scenesOf(view);
  const want = String(asked).trim();
  const named = list.filter((s) => s.name.toLowerCase() === want.toLowerCase());
  const numbered = /^\d+$/.test(want) ? list[Number(want) - 1] : undefined;
  const other = numbered && named.find((s) => s.key !== numbered.key);
  if (other) throw new Error(`"${want}" is the number of the scene "${numbered.name}" and the name of scene ${list.indexOf(other) + 1}: give "${numbered.name}" or ${list.indexOf(other) + 1}. Nothing was changed.`);
  const found = numbered ? [numbered] : named;
  if (!found.length) throw new Error(`There is no scene of that name or number. The scenes are: ${list.map((s, i) => `${i + 1} ${s.name}`).join(', ')}. Nothing was changed.`);
  if (found.length > 1) throw new Error('More than one scene has that name: give its number. Nothing was changed.');
  return found[0];
}

/** Two scenes of one name could not be told apart. */
function freeName(view, name, except = null) {
  if (scenesOf(view).some((s) => s.key !== except && s.name.toLowerCase() === name.toLowerCase())) throw new Error('There is a scene of that name already. Nothing was changed.');
}

function ownScene(view, asked, what) {
  const scene = findScene(view, asked);
  if (scene.fixed) throw new Error(`"${scene.name}" is Office's own scene: it is not ${what}. Nothing was changed.`);
  return scene;
}

const CHANGES = {
  makeScene({ name }, view) {
    freeName(view, name);
    const before = view.stack().scenes.length;
    if (saveScene(view.stack(), name).scenes.length === before) throw new Error('Live Broadcast has as many scenes as it holds. Nothing was changed.');
    view.changeStack((s) => saveScene(s, name));
    return { name, number: before + 1 };
  },

  renameScene({ scene, name }, view) {
    const found = ownScene(view, scene, 'renamed');
    freeName(view, name, found.key);
    view.changeStack((s) => renameScene(s, found.key, name));
    return { was: found.name, name };
  },

  moveScene({ scene, position }, view) {
    const found = ownScene(view, scene, 'moved');
    const own = view.stack().scenes;
    if (position > own.length) throw new Error(`There are ${own.length} scenes to put in order: give a number from 1 to ${own.length}. Nothing was changed.`);
    const from = own.findIndex((s) => s.key === found.key);
    // moveScene takes the gap dropped into: below its own place that is one further on.
    const to = from < position - 1 ? position : position - 1;
    const move = (s) => moveScene(s, found.key, to);
    const names = move(view.stack()).scenes.map((s) => s.name);
    view.changeStack(move);
    return { scenes: names };
  },

  async addSource({ source }, view) {
    if (view.recording()) throw new Error('Live Broadcast is recording, so no source is added now. Nothing was changed.');
    const { sources, devices } = await view.fresh();
    // It may have gone on air while the list was read.
    if (heldWhy(view)) throw new Error(heldWhy(view));
    const list = choices(view.stack(), sources, devices);
    let found = list.filter((x) => x.ref === source);
    if (!found.length) found = list.filter((x) => String(x.name).toLowerCase() === source.toLowerCase());
    if (!found.length) throw new Error('There is no such source to add. live_sources lists those there are. Nothing was changed.');
    if (found.length > 1) throw new Error('More than one source has that name: give its id. Nothing was changed.');
    const [sp] = found;
    if (sp.kind === 'mic') view.addSound(sp); else view.addSpare(sp);
    return { kind: kindWord(sp.kind), name: sp.name };
  },

  chooseStreams({ ids }, view) {
    view.choose(ids);
    return { ids };
  },
};

function stateOf(view) {
  const stack = view.stack();
  const air = view.air();
  return {
    phase: view.phase(),
    scenes: scenesOf(view).map((s) => ({ name: s.name, current: air.scene === s.key, fixed: s.fixed })),
    sources: stack.items.map((it) => ({
      kind: it.kind,
      name: it.kind === 'web' ? webName(it) : view.itemName(it),
      shown: Boolean(it.on),
      stopped: CAPTURED.has(it.kind) && !it.live,
    })),
    sounds: stack.sounds.map((s) => ({ name: view.soundName(s), muted: Boolean(s.muted), stopped: !s.live, level: Math.round(Math.max(0, Math.min(1, Number(view.level(s.id)) || 0)) * 100) })),
    ticked: view.ticked(),
    dropped: view.dropped(),
  };
}

/**
 * One request of the tools', answered or refused.
 *
 * @param {'state'|'sources'|'makeScene'|'renameScene'|'moveScene'|'addSource'|'chooseStreams'} op
 * @param {object} args
 * @param {object} view  the window: loaded(), phase() ('off', 'counting', 'starting', 'live',
 * 'ending' or 'trying'), recording(), stack(), air(), fixed() (Office's own scenes), itemName(item),
 * soundName(sound), level(id), ticked(), dropped(), fresh() (the sources and devices read again),
 * changeStack(fn), addSpare(spare), addSound(spare), choose(ids)
 */
export async function answerLive(op, args, view) {
  // A window just opened is still reading its setup.
  for (let n = 0; !view.loaded() && n < 60; n++) await new Promise((r) => setTimeout(r, 50));
  if (!view.loaded()) throw new Error(STILL_OPENING);
  if (op === 'state') return stateOf(view);
  if (op === 'sources') {
    const { sources, devices } = await view.fresh();
    return choices(view.stack(), sources, devices).map((x) => ({ id: x.ref, kind: kindWord(x.kind), name: x.name }));
  }
  if (!Object.hasOwn(CHANGES, op)) throw new Error('Live Broadcast does not take that request.');
  if (heldWhy(view)) throw new Error(heldWhy(view));
  return CHANGES[op](args || {}, view);
}
