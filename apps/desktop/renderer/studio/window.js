// The studio window both the Recorder and Live Broadcast are: the screen,
// windows, cameras and sound made into one picture (owner, 2026-10-19: "split
// the recording tool out to be able to record video and stream videos live";
// 2026-10-20: "there should be a way to capture pictures on camera and from
// screens etc.").
//
// One studio in which every source works the same way (D-2026-11-02-13). The
// Recorder records to a file; Live Broadcast goes live, a product of its own
// (D-2026-11-02-12, D-2026-11-03-01), with shots switched by hand, by who is
// speaking, or on a timer, and a preview of the next shot beside the one on air
// (D-2026-11-03-02).
//
// Two panels (2.23, A1): Set up, where the sources and scenes are arranged, and
// Record or Live, where the work is done with few controls. What the person has
// arranged is a named setup (A4), kept as it changes; which sources it means is
// found again each time it opens. This file holds the state and what it does.
// The panels draw it: record-panel.js, live-panel.js, setup-panel.js.

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Content, Icon, useToast, basename, t } from '@rutba/office-ui';
import { normaliseStudio } from '@rutba/studio/compositor';
import {
  normaliseStack, emptyStack, addItem, removeItem, duplicateItem, moveItem, showItem, placedAt, shapedAs, clippedTo, boxedAs,
  updateItem, updateSound, frameToSource, itemAt, saveScene, removeScene, renameScene, duplicateScene, moveScene, updateSceneFromFrame,
  applyScene, builtInScenes, recordKind, clampBox, newId, followStep, nextInRotation, followFrame, backSoonScene, soundOnlyScene, snapMove, snapPoint,
  FADE_MS, BACK_SOON, SOUND_ONLY,
} from '@rutba/studio/stack';
import {
  SETUP_EXT, SETUP_KEYS, GLOBAL_KEYS, setupSettings, globalSettings, joinSettings, newSetup, duplicateSetup, migrate, rematch, sceneMissing,
  setupId, uniqueName, menuOrder, emptyHistory, historyPush, historyUndo, historyRedo, cleanSetup, isSaved, firstStart, CHECK_SETUP,
  LAST_LIVE_ON, rememberedStreams, keepDevice, historyMap,
} from '@rutba/studio/setup';
import { takeFileName, bytesPerSecond, diskState, regionCrop } from '@rutba/studio/recorder';
import { AppFrame, useAppMenu } from '../shell.js';
import { RECORDINGS_FOLDER } from '../recordings-folder.js';
import { RECORDER_CSS, PROMPTER_CSS } from '../recording/css.js';
import { recordingType } from '../recording/session.js';
import { readInto, openLink } from './into.js';
import { closeHeld, lateCloseAllowed, sessionUnkept, arranged, offersSaved } from './close-guard.js';
import { makeTakes } from './takes.js';
import { Program } from './program.js';
import { whileStopping } from './stopping.js';
import { answerLive, spareOf, spareSoundsOf } from './live-remote.js';
import { WebPageDialog, FLIP_CSS } from './flip-strip.js';
import { WEB_LIST_CSS } from './web-list-props.js';
import { useNetCamera } from './net-camera-dialog.js';
import { cropDrag } from './crop-drag.js';
import { TALL_FRAME_CSS } from './tall-frame.js';
import { makeTallProgram } from './tall-program.js';
import { TALL_RATIO, changeTall, tallAspectOf, tallItemOf, tallPlacedAt, tallSize } from '@rutba/studio/tall';
import { StudioMedia, sourceKey } from './media.js';
import { itemName } from './list.js';
import { StudioSettings } from './settings-dialog.js';
import { STUDIO_CSS } from './css.js';
import { SCENE_ROOM_CSS } from './scene-room.js';
import { createSetupStore, openSetupFile, saveSetupFile, SETUP_FILTERS } from './setups-store.js';
import { NameDialog, ConfirmDialog, Drawn } from './parts.js';
import { KeysDialog } from './keys-list.js';
import { FollowPairDialog, pairChoices } from './follow-pair.js';
import { pointerAtRisk } from './record-extras.js';
import { nameToChange, renamedTo } from './end-card.js';
import { PrompterDialog } from './prompter.js';
import { PROMPTER_SPEEDS } from '@rutba/studio/intro';
import { useSetups, OpenSetupDialog, KeepSessionDialog, SavedSetupsBand } from './setups-menu.js';
import { RecordPanel } from './record-panel.js';
import { LivePanel } from './live-panel.js';
import { SetupPanel } from './setup-panel.js';
import { clock, watchingNow } from './shared.js';
import { MorePanel, MORE_CSS } from './more-panel.js';
import { useSpokenRun, STUDIO_SPOKEN_CSS } from './spoken-run.js';
import { useReadAgain } from './read-again.js';
import { useBeforeLive, CameraOffNote, BEFORE_LIVE_CSS } from './before-live.js';
import { speaksIntoRecording, linesOf } from '@rutba/studio/spoken';
import { SPOKEN_CSS } from '../spoken/voices.js';
import { useGuests, GUESTS_CSS } from './guests.js';
import { automaticShot, rotationKeys, shotsFrom } from './rotation.js';
import { unsetWindow } from './unset-window.js';

const DISK_EVERY_MS = 5000;
/** A recording that gives nothing is said after a second of it, and once a minute while it lasts. In looks, four a second. */
const SILENT_TICKS = 4;
const SILENT_AGAIN_TICKS = 240;
const COPY_EVERY_MS = 5000;
const SOUND_EXT = ['webm', 'weba', 'ogg', 'mp4', 'mov', 'mkv', 'm4a', 'mp3', 'wav'];
// Follow the speaker: how loud a microphone is when someone speaks into it, and how long a pause between words still counts as speaking.
const SPEAK_LEVEL = 0.06;
const SPEAK_HANG_MS = 450;
// A window's list is looked at again when this window is come back to, no more often than this.
const SOURCES_EVERY_MS = 4000;

const SCENE_NAMES = () => ({
  'screen-camera': t('studio.window.screen-and-camera'), screen: t('common.screen'), window: t('studio.window.a-window'), camera: t('common.camera'), split: t('common.side-by-side'), wide: t('common.everyone'),
  cameraN: (i) => t('studio.camera-n', { n: i + 1 }), [BACK_SOON]: t('studio.back-soon'), 'sound-only': t('studio.window.sound-only'), backSoon: t('studio.back-soon'), soundOnly: t('studio.window.sound-only'),
});

/** A source's picture aspect, from what is open or what the capture list says. */
function aspectOf(media, item, sources) {
  const size = media.sizeOf(item);
  if (size) return size.w / size.h;
  const d = sources?.find((s) => s.id === item.ref)?.display;
  return d?.width && d?.height ? d.width / d.height : 16 / 9;
}

/** The crop drawn over a source's box, from one point of the frame to another; null for one too small to be meant. */
function cropDrawn(it, p, q, fit) {
  const from = frameToSource(it, p.fx, p.fy, fit);
  const to = frameToSource(it, q.fx, q.fy, fit);
  return regionCrop({ x: Math.min(from.x, to.x), y: Math.min(from.y, to.y), w: Math.abs(to.x - from.x), h: Math.abs(to.y - from.y) }, { width: 1, height: 1 });
}

function makeCanvas(className, label) {
  const c = document.createElement('canvas');
  c.className = className;
  c.width = 1920;
  c.height = 1080;
  c.setAttribute('aria-label', label);
  return c;
}

/** The small picture a saved take shows on its card. */
function stillOf(canvas) {
  try {
    const c = document.createElement('canvas');
    c.width = 320;
    c.height = 180;
    c.getContext('2d').drawImage(canvas, 0, 0, 320, 180);
    return c.toDataURL('image/jpeg', 0.8);
  } catch {
    return null;
  }
}

/**
 * @param {object} p
 * @param {'recorder'|'broadcast'} p.kind  which app this window is
 * @param {object} [p.live]  Live Broadcast's going live: { LiveBar, LiveDialog, WhereToGo, LIVE_CSS, liveBitrate, onAirNow }
 */
export function StudioWindow({ app, shell, boot = null, kind = 'recorder', live: liveKit = null }) {
  const isLive = kind === 'broadcast' && Boolean(liveKit);
  const appName = isLive ? t('studio.live-broadcast') : t('common.recorder');
  const toast = useToast();
  const store = useMemo(() => createSetupStore(shell), [shell]);
  const canvases = useMemo(() => ({ air: makeCanvas('st-canvas st-air-canvas', t('studio.window.program')), next: makeCanvas('st-canvas st-preview-canvas', t('common.next')) }), []);
  const [settings, setSettings] = useState(() => normaliseStudio(null));
  const [stack, setStack] = useState(() => emptyStack());
  const [setup, setSetupState] = useState(null);
  const [index, setIndex] = useState(null);
  const [panel, setPanel] = useState('main'); // setup | main (Record or Live)
  const [missing, setMissing] = useState([]);
  const [loaded, setLoaded] = useState(false);
  // Read by the tools' calls, which can come before the person's setup has been read in.
  const loadedRef = useRef(false);
  loadedRef.current = loaded;
  const [sources, setSources] = useState(null);
  const [devices, setDevices] = useState({ cameras: [], mics: [], labelled: false });
  const [selected, setSelected] = useState(null);
  const [clipping, setClipping] = useState(false);
  const [drawing, setDrawing] = useState(null);
  const [guides, setGuides] = useState([]);
  const [phase, setPhase] = useState('setup'); // setup | countdown | starting | recording | stopping
  const [count, setCount] = useState(0);
  const [elapsed, setElapsed] = useState(0);
  const [paused, setPaused] = useState(false);
  const [disk, setDisk] = useState(null);
  const [keys, setKeys] = useState(null);
  const [saved, setSaved] = useState(null);
  const [ended, setEnded] = useState(null); // the broadcast that just ended: { seconds }
  const [renaming, setRenaming] = useState(false);
  const wasOut = useRef(null); // when the broadcast on now first had a stream live
  const [picture, setPicture] = useState(null);
  const [shotCount, setShotCount] = useState(null);
  const [flash, setFlash] = useState(0);
  const [askWeb, setAskWeb] = useState(false);
  const [frameShape, setFrameShape] = useState('wide');
  // The tall picture, one for the tall streams and a tall copy; and what is recording, when that is not the wide picture.
  const tallPicture = useRef(null);
  const copyProgram = useRef(null);
  const recorderNow = () => copyProgram.current || program.current;
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [keysOpen, setKeysOpen] = useState(false);
  const [moreOpen, setMoreOpen] = useState(false); // More, on the top line (S59)
  const [speechOpen, setSpeechOpen] = useState(false); // Text to speech, opened from More
  const [pairAsk, setPairAsk] = useState(null); // Follow the speaker, not paired yet: { shots, pairs }
  const [sceneMenu, setSceneMenu] = useState(null);
  const [sceneAsk, setSceneAsk] = useState(null); // { what: 'rename' | 'delete', sc }
  const [pickRow, setPickRow] = useState(null);
  const [fileOpening, setFileOpening] = useState(null);
  const [recent, setRecent] = useState([]);
  const [, setTick] = useState(0);
  const [, setHistoryTick] = useState(0);
  // What is held on air while the next shot is worked on: with Preview first, and in Set up while live.
  const [air, setAir] = useState(null);
  // Go Live: off, starting, live or ending; the destinations as the main process reports them.
  const [livePhase, setLivePhase] = useState('off');
  const [liveStatus, setLiveStatus] = useState([]);
  // On air only from the first stream that is really live until the last one ends; Showing otherwise (B153).
  const [wentOut, setWentOut] = useState(false);
  // Try it first (S47): the bar's phases run as in a broadcast, and nothing goes out.
  const [trying, setTrying] = useState(false);
  const [liveSince, setLiveSince] = useState(0);
  const [liveOpen, setLiveOpen] = useState(false);
  // How many streams there are, once the bar has read them: with none, the Live panel asks where to go live (S59).
  const [liveStreams, setLiveStreams] = useState(null);
  const [whereLater, setWhereLater] = useState(false);
  const [closeAsk, setCloseAsk] = useState(false);
  // A new session is written nowhere, so one the person has arranged is asked about before it is left (close-guard.js).
  const [changed, setChangedState] = useState(false);
  const changedRef = useRef(false);
  const setChanged = useCallback((v) => { changedRef.current = v; setChangedState(v); }, []);
  const [keepAsk, setKeepAsk] = useState(null); // { then, naming }
  // A start with setups saved says where they are, until one is opened, the session is changed or the line is closed.
  const [offerSaved, setOfferSaved] = useState(false);
  const [cameraAsk, setCameraAsk] = useState(null);
  // The bar's way in, and the element it is drawn in: kept for the window's life, so a broadcast goes on while Set up is open.
  const liveControl = useRef(null);
  const liveBarHost = useMemo(() => { const el = document.createElement('div'); el.className = 'st-livebar-host'; return el; }, []);
  const liveRecord = useRef(false);
  // No copy while Live Broadcast holds a meeting set up to be streamed only (guest-session.js copyBarred).
  const copyBarred = useRef(false);
  const editFrameRef = useRef(null);
  const phaseRef = useRef(phase);
  phaseRef.current = phase;
  const stackRef = useRef(stack);
  const settingsRef = useRef(settings);
  const setupRef = useRef(setup);
  const sourcesRef = useRef(sources);
  sourcesRef.current = sources;
  const devicesRef = useRef(devices);
  devicesRef.current = devices;
  const panelRef = useRef(panel);
  panelRef.current = panel;
  const globalRef = useRef({});
  const pathsRef = useRef(null);
  const history = useRef(emptyHistory());
  const pendingBefore = useRef(null);
  const stopRef = useRef(null);
  const pauseRef = useRef(null);
  const warned = useRef(false);
  // A recording that has given nothing (B266): shown while it is so, and Record again asked for: 'copy' (a broadcast's) or 'own'.
  const [silent, setSilent] = useState(false);
  const again = useRef(null);
  const fadeNext = useRef(0);
  const media = useMemo(() => new StudioMedia({ shell, onChange: () => setTick((n) => n + 1), onStarted: (d) => startedRef.current?.(d) }), [shell]);
  const startedRef = useRef(null);
  const program = useRef(null);
  const previewProgram = useRef(null);
  // Spoken lines (D-2026-11-13-31): a title's lines read aloud into the output, each shown on its band; the lines read while recording, timed from its start.
  const spokenItem = useCallback((id) => stackRef.current?.items.find((it) => it.id === id) || null, []);
  const spokenClock = useCallback(() => (phaseRef.current === 'recording' ? (recorderNow()?.elapsed || 0) / 1000 : null), []);
  const spoken = useSpokenRun({ shell, media, itemNow: spokenItem, clock: spokenClock });
  const spokenRef = useRef(spoken);
  spokenRef.current = spoken;
  // The AI tools' requests (capture:command 'remote', the Recorder's): the latest handler, the recording they asked for, and the take's path.
  const remoteRef = useRef(null);
  // Opened for another window (A7): what for, what it sent, the line back to it, and the answer waited for at Stop.
  const into = useMemo(() => (kind === 'recorder' ? readInto() : null), [kind]);
  const [brief, setBrief] = useState(null);
  // A script of the person's own for the prompter, when no slide gave one (S18 point 16): { title, script, speed }.
  const [ownPrompter, setOwnPrompter] = useState(null);
  const [prompterAsk, setPrompterAsk] = useState(false);
  const link = useRef(null);
  const handed = useRef(null);
  const finished = useRef(false);
  // Set when this window closes itself: its own close is not held for a question.
  const closing = useRef(false);
  const pointerOn = useRef(false);
  const remote = useRef(null);
  const takenRef = useRef(null);

  const holding = Boolean(air);
  const heldRef = useRef(air);
  heldRef.current = air;
  const airStack = air || stack;
  // A title with lines to read and their voice on counts as heard when Record is pressed (spoken.js).
  // So do words typed to say with their voice on (TypedSpeech); one said after Record keeps the sound too (Program.heardIn).
  // The sound that goes out is the air's while a shot is held for it (soundFrom, below).
  const typedHeard = spoken.ready && airStack.sound === 'on' && spoken.typed.play !== false && linesOf(spoken.typed.text).length > 0;
  media.spokenReady = typedHeard || speaksIntoRecording(airStack, { voices: spoken.ready }) || speaksIntoRecording(stack, { voices: spoken.ready });
  const onAirRef = useRef(null);
  onAirRef.current = airStack.scene;

  /* ── the setup, the stack and the settings, kept ───────────────────── */

  const putSetup = useCallback((doc) => { setupRef.current = doc; setSetupState(doc); }, []);
  const persist = useCallback((nextStack, nextSettings) => {
    const doc = setupRef.current;
    // Only a saved setup is written: the tools' own and a clean session never are.
    if (!isSaved(doc)) return;
    const fresh = { ...doc, stack: nextStack, settings: setupSettings(nextSettings) };
    setupRef.current = fresh;
    store.save(fresh);
  }, [store]);

  const change = useCallback((patch) => {
    const was = settingsRef.current;
    const next = normaliseStudio({ ...was, ...patch });
    settingsRef.current = next;
    setSettings(next);
    if (setupRef.current?.tools) return;
    const names = Object.keys(patch);
    if (setupRef.current?.clean && names.some((k) => SETUP_KEYS.includes(k) && was[k] !== next[k])) setChanged(true);
    if (names.some((k) => SETUP_KEYS.includes(k))) persist(stackRef.current, next);
    if (names.some((k) => GLOBAL_KEYS.includes(k))) {
      globalRef.current = { ...globalRef.current, ...globalSettings(next) };
      store.setGlobal(globalRef.current);
    }
  }, [persist, store, setChanged]);

  const putStack = useCallback((next) => { stackRef.current = next; setStack(next); }, []);

  /**
   * The stack changed by `fn`; kept unless `keep` is false (a drag keeps it
   * once, at its end). What is changed in Set up can be undone; `record: false`
   * for what is not arranging: a scene picked, a sound changed.
   */
  const changeStack = useCallback((fn, keep = true, { record = true } = {}) => {
    const before = stackRef.current;
    const next = normaliseStack(fn(before));
    putStack(next);
    if (setupRef.current?.clean && !changedRef.current && arranged({ record, before, next })) setChanged(true);
    if (record && panelRef.current === 'setup') {
      if (!keep) {
        if (!pendingBefore.current) pendingBefore.current = before;
      } else {
        const from = pendingBefore.current || before;
        pendingBefore.current = null;
        if (JSON.stringify(from) !== JSON.stringify(next)) {
          history.current = historyPush(history.current, from);
          setHistoryTick((n) => n + 1);
        }
      }
    }
    if (keep) persist(next, settingsRef.current);
  }, [persist, putStack, setChanged]);

  /** An arrangement changed in Set up: the frame goes with the scene it shows. */
  const changeFrame = useCallback((fn, keep = true) => changeStack((s) => followFrame(fn(s)), keep), [changeStack]);

  // A camera or microphone nobody chose has started: the source keeps the one it started with, and so does
  // what is held on air and what Undo goes back to. It is not a change the person made.
  startedRef.current = (d) => {
    const keep = (s) => keepDevice(s, d);
    history.current = historyMap(history.current, keep);
    if (pendingBefore.current) pendingBefore.current = keep(pendingBefore.current);
    setAir((a) => (a ? keep(a) : a));
    if (keep(stackRef.current) !== stackRef.current) changeStack(keep, true, { record: false });
  };

  const undo = useCallback(() => {
    const r = historyUndo(history.current, stackRef.current);
    if (!r) return;
    history.current = r.history;
    putStack(normaliseStack(r.stack));
    persist(stackRef.current, settingsRef.current);
    setHistoryTick((n) => n + 1);
  }, [persist, putStack]);
  const redo = useCallback(() => {
    const r = historyRedo(history.current, stackRef.current);
    if (!r) return;
    history.current = r.history;
    putStack(normaliseStack(r.stack));
    persist(stackRef.current, settingsRef.current);
    setHistoryTick((n) => n + 1);
  }, [persist, putStack]);

  /** The streams on in this session, kept as the last session's for the next new one (S18 point 7). */
  const rememberLiveOn = useCallback((ids) => {
    if (!isLive || !Array.isArray(ids)) return;
    const was = globalRef.current[LAST_LIVE_ON];
    if (Array.isArray(was) && was.length === ids.length && was.every((x, i) => x === ids[i])) return;
    globalRef.current = { ...globalRef.current, [LAST_LIVE_ON]: [...ids] };
    store.setGlobal(globalRef.current);
  }, [isLive, store]);

  /** A setup made the one in use: its sources found again here, then the panel it needs. `fresh`: a new session, clean or just made. */
  const applied = useRef(0);
  const applySetup = useCallback((doc, { first = false, fresh = Boolean(doc?.clean), list = sourcesRef.current, devs = devicesRef.current } = {}) => {
    const turn = (applied.current += 1);
    const r = rematch(doc, list || [], devs.labelled ? devs : null);
    const joined = joinSettings(r.setup.settings, globalRef.current);
    const paths = pathsRef.current;
    // A setup with no folder of its own, a new session's, uses the folder chosen last (S18 point 7), else Videos\Recordings.
    if (!joined.folder && globalRef.current.lastFolder) joined.folder = globalRef.current.lastFolder;
    if (!joined.folder && paths?.videos) joined.folder = `${paths.videos}${paths.separator || '\\'}${RECORDINGS_FOLDER}`;
    const held = isLive && r.setup.stack.previewFirst ? r.setup.stack : null;
    history.current = emptyHistory();
    pendingBefore.current = null;
    setChanged(false);
    putSetup(r.setup);
    settingsRef.current = joined;
    setSettings(joined);
    putStack(r.setup.stack);
    setAir(held);
    setMissing(r.missing);
    setPickRow(null);
    setSaved(null);
    setEnded(null);
    const go = first || r.missing.some((m) => m.scope === 'item');
    setPanel(go ? 'setup' : 'main');
    setSelected(r.missing.find((m) => m.scope === 'item')?.id || null);
    persist(r.setup.stack, joined);
    // A new session turns on the streams the last one had on (S18 point 7, D-2026-12-01-01), those still
    // in My streams with their key; only turned on, never sent until Go live. A saved setup keeps its own.
    if (isLive && fresh && !r.setup.liveOn.length) {
      const last = globalRef.current[LAST_LIVE_ON];
      if (Array.isArray(last) && last.length) {
        Promise.resolve(shell.live?.destinations?.()).then((streams) => {
          // Only while this session is still the one open and nothing has been turned on in it meanwhile.
          const now = setupRef.current;
          if (applied.current !== turn || !now || now.liveOn.length) return;
          const ids = rememberedStreams(last, streams);
          if (!ids.length) return;
          const next = { ...now, liveOn: ids };
          putSetup(next);
          if (isSaved(now)) store.save(next);
        }).catch(() => {});
      }
    } else if (isLive && !fresh) {
      rememberLiveOn(r.setup.liveOn);
    }
  }, [isLive, persist, putSetup, putStack, setChanged, shell, store, rememberLiveOn]);

  // What there is to show: the screens and windows, the cameras and microphones.
  // The two lists are asked for together: the screens and windows come with a
  // picture of each and are slow, and the devices need not wait for them.
  // Both are set only once both are in, so nothing is matched or opened
  // against a list still on its way (a window not yet listed would be marked
  // missing, and that saved into the setup).
  const lastSources = useRef(0);
  const [keptOut, setKeptOut] = useState(0);
  const loadSources = useCallback(async () => {
    lastSources.current = Date.now();
    const [list, devs, out] = await Promise.all([
      Promise.resolve().then(() => shell.capture.sources()).then((l) => l || [], () => []),
      StudioMedia.devices(),
      // Windows left out of the list because they hold a call or a meeting: the list says so.
      Promise.resolve().then(() => shell.capture.withheld?.()).then((r) => r?.count || 0, () => 0),
    ]);
    setKeptOut(out);
    setSources(list);
    setDevices(devs);
    return { list, devs };
  }, [shell]);

  /** A clean session (D-2026-11-22-11): what the window opens on, and what Reset returns to. */
  const cleanNow = (list = sourcesRef.current, devs = devicesRef.current) => cleanSetup({
    name: t('studio.window.new-session'), app: kind, screen: (list || []).find((x) => x.kind === 'screen') || null, hasCamera: devs.cameras.length > 0, names: SCENE_NAMES(),
  });

  const openFileRef = useRef(null);
  // A session starts clean (D-2026-11-22-11): no saved setup opens by itself, they are offered in the
  // Setups menu. The first time, what the Recorder and Live Broadcast held before setups becomes saved setups.
  useEffect(() => {
    let alive = true;
    (async () => {
      const [{ list, devs }, paths, info] = await Promise.all([loadSources(), shell.app.paths().catch(() => null), shell.app.version().catch(() => null)]);
      if (!alive) return;
      pathsRef.current = paths;
      let idx = await store.index();
      let global = await store.global();
      let first = false;
      if (firstStart(idx, global)) {
        const [recorderStack, recorderStudio, broadcastStack, broadcastStudio] = await Promise.all(['recorder.stack', 'recorder.studio', 'broadcast.stack', 'broadcast.studio'].map((k) => store.get(k)));
        const m = migrate({
          recorderStack, recorderStudio, broadcastStack, broadcastStudio,
          screen: list.find((x) => x.kind === 'screen') || null, hasCamera: devs.cameras.length > 0, names: SCENE_NAMES(), now: Date.now(),
          label: { recording: t('studio.window.my-recording-setup'), live: t('studio.window.my-live-setup'), first: t('studio.window.my-setup') },
        });
        // With nothing kept from before there is nothing to save: the list stays empty until the person saves a setup.
        const kept = m.setups.filter((x) => x.id !== 'setup-first');
        for (const s of kept) await store.save(s);
        if (kept.length) {
          await store.changeIndex(() => m.index);
          idx = m.index;
        }
        // Written at this start, so it is not taken for the first one again.
        global = m.global;
        await store.setGlobal(global);
        first = !kept.length;
      }
      if (!alive) return;
      globalRef.current = global || {};
      setIndex(idx);
      // A check starts from a setup it wrote to the store before the window opened (verify-studio-seed.js).
      // In a check run, and only then, that one is opened here, as a person opens one from the menu.
      const seeded = info?.check && idx.current[kind] === CHECK_SETUP && idx.setups.some((x) => x.id === CHECK_SETUP) ? await store.load(CHECK_SETUP) : null;
      if (!alive) return;
      if (seeded) {
        applySetup(seeded, { first, list, devs });
        setIndex(await store.used(CHECK_SETUP, kind));
      } else {
        applySetup(cleanNow(list, devs), { first, list, devs });
        // Setups saved before are not open: the window says where they are.
        setOfferSaved(true);
      }
      setLoaded(true);
      if (boot?.file) openFileRef.current?.(boot.file);
    })();
    return () => { alive = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, kind, store]);

  // Sources that come and go while nothing is running: found again as they appear.
  const busyRef = useRef(false);
  useEffect(() => {
    const doc = setupRef.current;
    if (!loaded || !doc || doc.tools || busyRef.current || !sources) return;
    const devs = devices.labelled ? devices : null;
    const r = rematch({ ...doc, stack: stackRef.current }, sources, devs);
    setMissing(r.missing);
    if (JSON.stringify(r.setup.stack) !== JSON.stringify(stackRef.current)) changeStack(() => r.setup.stack, true, { record: false });
    setAir((a) => (a ? rematch({ ...doc, stack: a }, sources, devs).setup.stack : a));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sources, devices, loaded]);
  useEffect(() => {
    const onFocus = () => { if (!busyRef.current && Date.now() - lastSources.current > SOURCES_EVERY_MS) loadSources(); };
    const onDevices = () => { StudioMedia.devices().then(setDevices); };
    window.addEventListener('focus', onFocus);
    navigator.mediaDevices?.addEventListener?.('devicechange', onDevices);
    return () => {
      window.removeEventListener('focus', onFocus);
      navigator.mediaDevices?.removeEventListener?.('devicechange', onDevices);
    };
  }, [loadSources]);

  // The programs, drawn from the start, and let go with the window: the one on air, and the next shot's.
  useEffect(() => {
    const p = new Program({ media, canvas: canvases.air });
    program.current = p;
    p.onTick = () => media.revive(stackRef.current, { fps: settingsRef.current.fps, size: settingsRef.current.size });
    p.set(settingsRef.current);
    p.start();
    const next = new Program({ media, canvas: canvases.next });
    previewProgram.current = next;
    next.set(settingsRef.current);
    return () => { p.dispose(); next.dispose(); media.dispose(); };
  }, [media, canvases]);
  useEffect(() => { program.current?.set(settings); previewProgram.current?.set(settings); }, [settings]);
  useEffect(() => {
    program.current?.setStack(airStack, { fade: fadeNext.current });
    fadeNext.current = 0;
  }, [airStack]);
  // A web page source set to go to the next by itself goes on from what is on air.
  useEffect(() => { if (loaded) media.web.onAir(airStack); }, [media, loaded, airStack]);
  useEffect(() => {
    const next = previewProgram.current;
    if (!next) return;
    next.setStack(stack);
    if (holding) next.start();
    else next.stopDrawing();
  }, [stack, holding]);

  // The sources open as the stacks say (the next shot's and the one on air). Sound goes as it does on air: a picked
  // Back soon does not bring its music in until it is taken.
  const syncItems = holding ? [...stack.items, ...air.items.filter((it) => !stack.items.some((x) => x.id === it.id))] : stack.items;
  useEffect(() => {
    if (!loaded || !sources) return;
    const items = stack.cameraOff ? syncItems.map((it) => (it.kind === 'camera' ? { ...it, live: false } : it)) : syncItems;
    media.sync({ ...stack, items }, sources, { fps: settings.fps, size: settings.size });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [media, loaded, sources, stack, air, settings.fps, settings.size]);
  const soundFrom = useMemo(() => (holding ? { ...stack, sound: air.sound, music: air.music } : stack), [holding, stack, air]);
  const soundRef = useRef(soundFrom);
  soundRef.current = soundFrom;
  const soundKey = JSON.stringify([soundFrom.sounds, soundFrom.sound, soundFrom.music]);
  useEffect(() => {
    if (!loaded) return;
    media.syncSounds(soundRef.current).then(() => StudioMedia.devices().then(setDevices));
  }, [media, loaded, soundKey]);

  /* ── the list's actions ────────────────────────────────────────────── */

  const thumbs = useMemo(() => Object.fromEntries((sources || []).map((s) => [s.id, s.thumbnail])), [sources]);
  const firstCamera = devices.cameras[0]?.id || '';
  const firstMic = devices.mics[0]?.id || '';
  const spare = useMemo(() => spareOf(stack, sources, devices), [sources, devices, stack]);
  const spareSounds = useMemo(() => spareSoundsOf(stack, devices), [devices, stack]);
  // The sounds' names, from the devices.
  const named = useMemo(() => ({
    ...stack,
    sounds: stack.sounds.map((s) => ({ ...s, name: s.name || (s.kind === 'system' ? t('studio.computer-sound') : devices.mics.find((m) => m.id === (s.ref || firstMic))?.name || t('common.microphone')) })),
    items: stack.items.map((it) => (it.kind === 'camera' && !it.name ? { ...it, name: devices.cameras.find((c) => c.id === (it.ref || firstCamera))?.name || '' } : it)),
  }), [stack, devices, firstMic, firstCamera]);

  const selItem = named.items.find((it) => it.id === selected) || null;
  const selSound = named.sounds.find((s) => s.id === selected) || null;
  useEffect(() => { if (!selItem) setClipping(false); }, [selItem]);

  const choosePicture = async (id) => {
    const picked = await shell.dialog.open({ title: t('common.choose-a-picture'), filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'] }] });
    if (!picked?.[0]) return;
    if (id) { changeStack((s) => updateItem(s, id, { path: picked[0] })); return; }
    let added;
    changeFrame((s) => { const r = addItem(s, { kind: 'picture', path: picked[0] }, { aspect: 1 }); added = r.id; return r.stack; });
    setSelected(added);
  };

  // Set up shows the wide picture or the tall one, and what is changed there is changed in the one that is shown (B185).
  const tallShown = isLive && frameShape === 'tall';
  const tallAspect = (it) => tallAspectOf(it, aspectOf(media, it, sources));
  const tallOpts = { aspectOf: tallAspect };
  /** A source as the frame in Set up shows it: null when the tall picture does not have it. */
  const inFrame = (it) => (it && tallShown ? tallItemOf(stack, it.id, tallOpts) : it);
  /** A source's box, crop or shape changed in the picture that is shown. */
  const changeInFrame = (id, change) => (tallShown
    ? changeStack((s) => changeTall(s, id, (it) => change(it, { aspect: tallAspect(it), frame: TALL_RATIO }), tallOpts))
    : changeFrame((s) => updateItem(s, id, (it) => change(it, { aspect: aspectOf(media, it, sources) }))));
  const cropTo = (id, crop) => changeInFrame(id, (it, o) => clippedTo(it, crop, o));
  /** The crop drawn from one point of the frame to another; false for one too small to be meant. */
  const cropFrom = (it, a, b, fit) => {
    const crop = cropDrawn(it, a, b, fit);
    if (crop) cropTo(it.id, crop);
    return Boolean(crop);
  };

  const barAct = {
    live: (on) => selItem && act.live(selItem.id, on),
    clip: () => setClipping((v) => !v),
    whole: () => selItem && cropTo(selItem.id, null),
    shape: (shape) => selItem && changeInFrame(selItem.id, (it, o) => shapedAs(it, shape, o)),
    place: (place) => selItem && changeInFrame(selItem.id, (it, o) => (tallShown ? tallPlacedAt : placedAt)(it, place, o)),
    box: (patch) => selItem && changeInFrame(selItem.id, (it) => boxedAs(it, patch)),
    mirror: () => selItem && changeStack((s) => updateItem(s, selItem.id, { mirror: !selItem.mirror })),
    text: (patch) => selItem && changeStack((s) => updateItem(s, selItem.id, patch)),
    change: () => selItem && choosePicture(selItem.id),
    copy: () => { if (!selItem) return; let id; changeFrame((s) => { const r = duplicateItem(s, selItem.id); id = r.id; return r.stack; }); setSelected(id); },
    remove: () => { if (!selItem) return; changeFrame((s) => removeItem(s, selItem.id)); setSelected(null); },
    sound: (patch) => selSound && act.sound(selSound.id, patch),
  };

  // A network camera, added by its address, and its details afterwards (net-camera-dialog.js).
  const netCamera = useNetCamera({ shell, changeStack, setSelected });
  const act = {
    cameraDetails: (it) => netCamera.ask(it),
    copyOf: (id) => { let added; changeFrame((s) => { const r = duplicateItem(s, id); added = r.id; return r.stack; }); setSelected(added); },
    removeItem: (id) => { changeFrame((s) => removeItem(s, id)); setSelected((sel) => (sel === id ? null : sel)); },
    rename: (id, label) => changeStack((s) => updateItem(s, id, { label })),
    show: (id, on) => changeFrame((s) => {
      let next = showItem(s, id, on);
      if (on) next = updateItem(next, id, { live: true });
      return next;
    }),
    live: (id, on) => changeStack((s) => {
      const it = s.items.find((x) => x.id === id);
      if (!it) return s;
      // Every copy of a source starts and stops with it: they are one capture.
      return { ...s, items: s.items.map((x) => (sourceKey(x) === sourceKey(it) ? { ...x, live: on } : x)) };
    }),
    // `at` is the gap to drop into, as a drop gives it: below the item itself is the same place.
    move: (id, at) => changeFrame((s) => {
      const from = s.items.findIndex((x) => x.id === id);
      return moveItem(s, id, from >= 0 && from < at ? at - 1 : at);
    }),
    addSpare: (sp, { on = true, live = true, at = null, select = false } = {}) => {
      let added = null;
      changeFrame((s) => {
        const r = addItem(s, { kind: sp.kind, ref: sp.ref, name: sp.name, on, live, shape: 'rect' }, { aspect: sp.aspect });
        added = r.id;
        return at == null ? r.stack : moveItem(r.stack, r.id, at);
      });
      if (select && added) setSelected(added);
    },
    sound: (id, patch) => changeStack((s) => updateSound(s, id, patch), true, { record: false }),
    addSound: (sp) => changeStack((s) => ({ ...s, sounds: [...s.sounds, { id: newId('mic', s.sounds.map((x) => x.id)), kind: 'mic', ref: sp.ref, name: '', live: true, muted: false, gain: 1 }] })),
    addItems: () => [
      ...[['screen', t('common.screen')], ['window', t('studio.window.a-window')]].map(([k, label]) => ({
        label, icon: k,
        items: [
          ...(spare.filter((x) => x.kind === k).length ? spare.filter((x) => x.kind === k).map((x) => ({ label: x.name, run: () => act.addSpare(x, { select: true }) })) : [{ label: t('studio.window.none-to-add'), disabled: true }]),
          ...(k === 'window' && keptOut ? ['-', { label: t('studio.window.talk-windows-cannot'), disabled: true }] : []),
        ],
      })),
      { label: t('common.camera'), icon: 'camera', items: spare.filter((x) => x.kind === 'camera').length ? spare.filter((x) => x.kind === 'camera').map((x) => ({ label: x.name, run: () => act.addSpare(x, { select: true }) })) : [{ label: t('studio.window.none-to-add'), disabled: true }] },
      { label: t('studio.window.camera-by-address'), icon: 'camera', run: () => netCamera.ask() },
      { label: t('studio.window.cameras-network'), icon: 'camera', run: () => netCamera.find() },
      ...(spareSounds.length ? [{ label: t('common.microphone'), icon: 'mic', items: spareSounds.map((x) => ({ label: x.name, run: () => act.addSound(x) })) }] : []),
      '-',
      { label: t('common.title'), icon: 'textbox', run: () => { let id; changeFrame((s) => { const r = addItem(s, { kind: 'title', text: t('studio.name-title') }); id = r.id; return r.stack; }); setSelected(id); } },
      { label: t('studio.window.picture-or-logo'), icon: 'picture', run: () => choosePicture(null) },
      { label: t('studio.window.web-page'), icon: 'globe', run: () => setAskWeb(true) },
      ...(guests.addItem ? [guests.addItem] : []),
      ...(selItem && ['screen', 'window', 'camera'].includes(selItem.kind) ? [{ label: t('studio.window.another-copy-name', { name: itemName(selItem) }), icon: 'duplicate', run: () => barAct.copy() }] : []),
      '-',
      { label: t('studio.window.refresh-the-list'), icon: 'refresh', run: loadSources },
    ],
  };

  /** A source chosen for what could not be found, or chosen again. */
  const chooseSource = (it, x) => {
    const patch = { ref: x.id, name: x.name, was: '', size: x.display?.width ? { w: x.display.width, h: x.display.height } : null };
    const apply = () => {
      changeStack((s) => updateItem(s, it.id, patch));
      setAir((a) => (a && !liveRef.current ? normaliseStack(updateItem(a, it.id, patch)) : a));
      setMissing((list) => list.filter((m) => m.id !== it.id));
    };
    if (it.kind === 'camera' && liveRef.current && airStack.items.some((o) => o.id === it.id && o.on)) setCameraAsk({ ...x, apply });
    else apply();
  };
  /** A window source made the screen it is on, so the pointer is written down (S18 point 17). */
  const useScreenFor = (it) => {
    const screen = (sourcesRef.current || []).find((x) => x.kind === 'screen');
    if (!screen) return;
    const patch = { kind: 'screen', ref: screen.id, name: screen.name, was: '', crop: null, size: screen.display?.width ? { w: screen.display.width, h: screen.display.height } : null };
    changeStack((s) => updateItem(s, it.id, patch));
    setAir((a) => (a && !liveRef.current ? normaliseStack(updateItem(a, it.id, patch)) : a));
  };
  const withItem = (st, id, patch) => updateItem(st, id, patch);

  const camera = named.items.find((it) => it.kind === 'camera') || null;
  const setCameraTo = (c) => {
    if (!camera) return;
    const patch = { ref: c.id, name: c.name };
    changeStack((s) => updateItem(s, camera.id, patch), true, { record: false });
    setAir((a) => (a ? normaliseStack(updateItem(a, camera.id, patch)) : a));
  };
  const useCamera = (c) => {
    const shown = airStack.items.some((it) => it.id === camera?.id && it.on);
    if (liveRef.current && shown) setCameraAsk(c);
    else setCameraTo(c);
  };
  const useMic = (m) => changeStack((s) => {
    const mic = s.sounds.find((x) => x.kind === 'mic');
    return mic ? updateSound(s, mic.id, { ref: m.id, name: m.name, live: true }) : s;
  }, true, { record: false });
  const toggleCamera = () => {
    const off = !stackRef.current.cameraOff;
    changeStack((s) => ({ ...s, cameraOff: off }), true, { record: false });
    setAir((a) => (a ? { ...a, cameraOff: off } : a));
  };

  /* ── the frame in Set up: select, move, resize, clip ───────────────── */

  const editFrame = () => editFrameRef.current;
  const frameAt = (e) => {
    const r = editFrame().getBoundingClientRect();
    return { fx: (e.clientX - r.left) / r.width, fy: (e.clientY - r.top) / r.height };
  };
  const onFramePointer = (e) => {
    if (e.button !== 0 || !editFrame()) return;
    const p = frameAt(e);
    const handle = e.target?.dataset?.c;
    const s = stackRef.current;
    // Clip: a part of the selected source dragged out over its box.
    if (clipping && selItem && !handle) {
      e.preventDefault();
      const it = s.items.find((x) => x.id === selItem.id);
      cropDrag({ box: it.box, from: p, at: frameAt, draw: setDrawing, crop: (a, b) => cropFrom(it, a, b, { aspect: aspectOf(media, it, sources) }), done: () => setClipping(false) });
      return;
    }
    const hit = handle ? s.items.find((x) => x.id === selected) : itemAt(s, p.fx, p.fy);
    if (!hit) { setSelected(null); return; }
    e.preventDefault();
    editFrame().focus();
    setSelected(hit.id);
    const start = hit.box;
    const aspect = start.w / start.h;
    const others = s.items.filter((it) => it.on && it.id !== hit.id).map((it) => it.box);
    const move = (ev) => {
      const q = frameAt(ev);
      const dx = q.fx - p.fx;
      const dy = q.fy - p.fy;
      let box;
      // Alt lets go of the snapping; the guides show what it is pulled to.
      const free = ev.altKey;
      if (!handle) {
        const moved = { ...start, x: start.x + dx, y: start.y + dy };
        const snapped = free ? { box: moved, guides: [] } : snapMove(moved, others);
        box = snapped.box;
        setGuides(snapped.guides);
      } else {
        // The corner opposite the one held stays where it is; Keep its shape holds the proportions, and Shift goes the other way for once.
        const left = handle.includes('w');
        const top = handle.includes('n');
        const ax = left ? start.x + start.w : start.x;
        const ay = top ? start.y + start.h : start.y;
        const at = free ? { x: q.fx, y: q.fy, guides: [] } : snapPoint(q.fx, q.fy, others);
        let w = Math.max(0.04, left ? ax - at.x : at.x - ax);
        let h = Math.max(0.04, top ? ay - at.y : at.y - ay);
        if ((hit.keep !== false) !== ev.shiftKey || hit.shape === 'circle') { if (w / h > aspect) h = w / aspect; else w = h * aspect; }
        box = { x: left ? ax - w : ax, y: top ? ay - h : ay, w, h };
        setGuides(at.guides);
      }
      changeFrame((st) => updateItem(st, hit.id, { box: clampBox(box) }), false);
    };
    const up = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      setGuides([]);
      changeFrame((st) => st);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };
  const onFrameKey = (e) => {
    if (!selItem || !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) return;
    e.preventDefault();
    const step = e.shiftKey ? 0.02 : 0.002;
    const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
    const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
    changeFrame((s) => updateItem(s, selItem.id, (it) => ({ ...it, box: clampBox({ ...it.box, x: it.box.x + dx, y: it.box.y + dy }) })));
  };

  /* ── scenes, and switching between them ────────────────────────────── */

  const special = useMemo(() => (isLive ? [{ ...backSoonScene(SCENE_NAMES()), back: true, own: false }] : [{ ...soundOnlyScene(SCENE_NAMES()), soundOnly: true, own: false }]), [isLive]);
  const scenes = useMemo(() => [...stack.scenes.map((sc) => ({ ...sc, own: true })), ...special], [stack.scenes, special]);
  const scenesRef = useRef(scenes);
  scenesRef.current = scenes;
  const fadeMs = () => (stackRef.current.transition === 'fade' ? FADE_MS : 0);
  const sceneLost = (sc) => sceneMissing(sc, missing);
  const unsetScene = (sc) => (sc.layers || []).some((l) => { const it = stack.items.find((x) => x.id === l.id); return it?.kind === 'window' && !it.ref; });

  /**
   * A shot put up. By hand while something is held on air, it is the next
   * shot, and goes on air with Take; otherwise, and always when it comes from
   * Follow the speaker or the rotation, it goes on air at once, cut or faded
   * as the transition says, with what was changed in Arrange once that is closed (B240).
   */
  const cutTo = useCallback((sc, { automatic = false } = {}) => {
    if (!sc) return;
    if (holding && automatic) {
      fadeNext.current = fadeMs();
      setAir((a) => automaticShot(a, stackRef.current, sc, panelRef.current === 'setup'));
      return;
    }
    if (!holding) fadeNext.current = fadeMs();
    changeStack((s) => applyScene(s, sc), true, { record: false });
  }, [holding, changeStack]);

  const setAuto = useCallback((auto) => changeStack((s) => ({ ...s, auto }), true, { record: false }), [changeStack]);

  /** A shot picked by hand: Follow the speaker and the rotation give way to it. A screen or a window asks which, when there is a choice. */
  const pickScene = useCallback((sc) => {
    // Moving on to a scene is to see it: the end card over the picture goes. The file is in Recordings.
    setSaved(null);
    setEnded(null);
    if (stackRef.current.auto !== 'off') setAuto('off');
    cutTo(sc);
    const layers = sc.layers || [];
    const one = layers.length === 1 ? stackRef.current.items.find((x) => x.id === layers[0].id) : null;
    if (one && (one.kind === 'screen' || one.kind === 'window')) {
      const choices = (sourcesRef.current || []).filter((x) => x.kind === one.kind);
      setPickRow(!one.ref || (choices.length > 1 && !busyRef.current) ? { kind: one.kind, item: one.id, current: one.ref } : null);
      // The pictures in the choice are of now, not of when the window opened.
      if (!busyRef.current) loadSources();
    } else {
      setPickRow(null);
    }
  }, [cutTo, setAuto, loadSources]);

  const choosePick = (x) => {
    const patch = { ref: x.id, name: x.name, was: '', size: x.display?.width ? { w: x.display.width, h: x.display.height } : null };
    changeStack((s) => updateItem(s, pickRow.item, patch), true, { record: false });
    setAir((a) => (a && !busyRef.current ? normaliseStack(updateItem(a, pickRow.item, patch)) : a));
    setPickRow(null);
  };

  /** The next shot on air: at once (Cut) or dissolved (Fade). */
  const take = useCallback((how) => {
    fadeNext.current = how === 'fade' ? FADE_MS : 0;
    setAir(stackRef.current);
  }, []);

  const togglePreview = () => {
    const st = stackRef.current;
    if (st.previewFirst) {
      // Put away, the shot on air stays on air; the one waiting is let go.
      fadeNext.current = 0;
      changeStack((s) => ({ ...(air || s), sounds: s.sounds, previewFirst: false }), true, { record: false });
      setAir(null);
      return;
    }
    setAir(st);
    changeStack((s) => ({ ...s, previewFirst: true }), true, { record: false });
  };

  // Next, Take, Cut and Fade, and Auto (S59): in view when they are asked for in More, and whenever one of them is in use, so nothing works unseen.
  const controlInUse = Boolean(stack.previewFirst) || stack.auto !== 'off';
  const showControl = settings.showControl || controlInUse;
  // Used once, it stays in view when Auto or Next is turned off again.
  useEffect(() => { if (loaded && isLive && controlInUse && !settings.showControl && !setup?.tools) change({ showControl: true }); }, [loaded, isLive, controlInUse, settings.showControl, setup?.tools]);
  /** Put away, what it was doing stops: the picture on air stays on air. */
  const setShowControl = (on) => {
    if (!on) {
      if (stackRef.current.previewFirst) togglePreview();
      if (stackRef.current.auto !== 'off') setAuto('off');
    }
    change({ showControl: on });
  };

  // Running while anything is encoded and sent, a trial included; live only when it is a real broadcast.
  const running = livePhase !== 'off';
  const live = running && !trying;
  const airNow = live && wentOut;
  const liveRef = useRef(live);
  liveRef.current = live;
  // A title's lines read again every so many minutes, while the broadcast is out.
  useReadAgain({ live: airNow, stack, spoken, media, toast });

  /** Between the panels. Set up while live works on Next and leaves the picture on air alone; back from it, what was changed waits in Next for Take. */
  const goPanel = useCallback((to) => {
    if (to === panelRef.current) return;
    if (to === 'setup') {
      if (liveRef.current) setAir((a) => a || stackRef.current);
    } else {
      setClipping(false);
      const st = stackRef.current;
      if (!st.previewFirst) {
        setAir((a) => {
          if (!a) return a;
          if (!liveRef.current) return null;
          const seen = (x) => JSON.stringify([x.items, x.video, x.scene]);
          if (seen(a) === seen(st)) return null;
          changeStack((s) => ({ ...s, previewFirst: true }), true, { record: false });
          return a;
        });
      }
    }
    setPanel(to);
  }, [changeStack]);
  const openSetupAt = useCallback((id) => { goPanel('setup'); setSelected(id); }, [goPanel]);

  // The microphones there are to pair a shot with: those on and heard.
  const mics = named.sounds.filter((s) => s.kind === 'mic');
  const cameraShots = scenes.filter((sc) => sc.layers?.length === 1 && stack.items.find((it) => it.id === sc.layers[0].id)?.kind === 'camera');
  const auto = stack.auto;

  /** What the automatic shots are chosen from: what is worked on, or what is held on air while Arrange is open over it. */
  const autoFrom = useCallback(() => shotsFrom(heldRef.current, stackRef.current, panelRef.current === 'setup'), []);

  // Follow the speaker: who is speaking, read ten times a second, and the shot of the one who has spoken long enough.
  useEffect(() => {
    if (auto !== 'follow') return undefined;
    const loud = new Map();
    let state = null;
    const tick = setInterval(() => {
      const now = performance.now();
      const st = stackRef.current;
      for (const s of st.sounds) if (s.live && !s.muted && media.level(s.id) > SPEAK_LEVEL) loud.set(s.id, now);
      const speaking = [...loud].filter((e) => now - e[1] < SPEAK_HANG_MS).map(([id]) => id);
      const shots = autoFrom().scenes;
      const there = new Set(shots.map((sc) => sc.key));
      const pairs = Object.fromEntries(Object.entries(st.follow).filter(([k]) => there.has(k)));
      const r = followStep(state, { now, speaking, pairs, wide: there.has('wide') ? 'wide' : null, on: onAirRef.current });
      state = r.state;
      if (r.cut) cutTo(shots.find((sc) => sc.key === r.cut), { automatic: true });
    }, 100);
    return () => clearInterval(tick);
  }, [auto, media, cutTo]);

  // The timed rotation: the chosen shots in turn, or the cameras' and the wide shot when none are chosen; the computer's own picture only when chosen (B239).
  useEffect(() => {
    if (auto !== 'rotate') return undefined;
    const tick = setInterval(() => {
      const from = autoFrom();
      const there = from.scenes;
      const keys = rotationKeys(there, from.items, from.rotate.keys);
      const next = nextInRotation(keys, onAirRef.current);
      if (next && next !== onAirRef.current) cutTo(there.find((sc) => sc.key === next), { automatic: true });
    }, stack.rotate.every * 1000);
    return () => clearInterval(tick);
  }, [auto, stack.rotate.every, cutTo]);

  const startFollow = () => {
    const there = new Set(scenes.map((sc) => sc.key));
    let pairs = Object.fromEntries(Object.entries(stack.follow).filter(([k]) => there.has(k)));
    // Each camera with its own microphone, in their orders, when there are as many of one as of the other.
    if (!Object.keys(pairs).length && cameraShots.length > 1 && cameraShots.length === mics.length) {
      pairs = Object.fromEntries(cameraShots.map((sc, i) => [sc.key, mics[i].id]));
      changeStack((s) => ({ ...s, follow: pairs }), true, { record: false });
      toast(cameraShots.map((sc, i) => `${sc.name}: ${mics[i].name}`).join(' · '), { ms: 6000 });
    }
    // Not paired yet: the shots and the microphones side by side, to pair in one place (S18 point 23).
    if (!Object.keys(pairs).length) {
      setPairAsk(pairChoices(scenes, cameraShots, mics, stack.follow));
      return;
    }
    setAuto('follow');
  };
  const startFollowWith = (pairs) => {
    setPairAsk(null);
    changeStack((s) => ({ ...s, follow: { ...s.follow, ...pairs } }), true, { record: false });
    setAuto('follow');
  };
  const startRotate = (every) => changeStack((s) => ({ ...s, auto: 'rotate', rotate: { ...s.rotate, every } }), true, { record: false });

  const saveAsScene = () => changeStack((s) => saveScene(s, t('studio.window.scene-n', { n: s.scenes.length + 1 })));
  const moveSceneBy = (from, onto) => changeStack((s) => moveScene(s, from, s.scenes.findIndex((x) => x.key === onto)));
  const sceneMenuItems = (sc) => {
    // Back soon's card, picture and music are set in Properties with nothing selected: its card's menu goes there (S18 point 25).
    if (sc.back && isLive) return [{ label: t('studio.window.set-back-soon'), icon: 'picture', run: () => { setSelected(null); setPanel('setup'); } }];
    if (!sc.own) return [];
    const paired = stack.follow[sc.key] || '';
    const inRotation = stack.rotate.keys.includes(sc.key);
    return [
      { label: t('common.rename-2'), icon: 'textbox', run: () => setSceneAsk({ what: 'rename', sc }) },
      { label: t('common.duplicate'), icon: 'duplicate', run: () => changeStack((s) => duplicateScene(s, sc.key, t('studio.name-copy', { name: sc.name }))) },
      { label: t('studio.window.update-frame'), icon: 'refresh', run: () => changeStack((s) => updateSceneFromFrame(s, sc.key)) },
      { label: t('common.delete'), icon: 'trash', run: () => setSceneAsk({ what: 'delete', sc }) },
      ...(isLive ? [
        '-',
        { label: t('studio.window.show-microphone'), icon: 'mic', items: [
          ...mics.map((m) => ({ label: m.name, checked: paired === m.id, run: () => changeStack((s) => ({ ...s, follow: { ...s.follow, [sc.key]: m.id } })) })),
          { label: t('studio.window.no-microphone'), checked: !paired, run: () => changeStack((s) => { const f = { ...s.follow }; delete f[sc.key]; return { ...s, follow: f }; }) },
        ] },
        { label: t('studio.window.in-the-rotation'), icon: 'refresh', checked: inRotation, run: () => changeStack((s) => ({ ...s, rotate: { ...s.rotate, keys: inRotation ? s.rotate.keys.filter((k) => k !== sc.key) : [...s.rotate.keys, sc.key] } })) },
      ] : []),
    ];
  };

  /* ── the setups ────────────────────────────────────────────────────── */

  const screenNow = () => (sourcesRef.current || []).find((x) => x.kind === 'screen') || null;
  const takenIds = () => (index?.setups || []).map((x) => x.id);
  const takenNames = () => (index ? menuOrder(index).map((x) => x.name) : []);

  /** What leaves the session runs at once, or once the person has said what becomes of a new session they arranged. */
  const leaveSession = useCallback((then) => {
    if (sessionUnkept({ setup: setupRef.current, changed: changedRef.current })) setKeepAsk({ then, naming: false });
    else then();
  }, []);

  const openSetupNow = useCallback(async (id) => {
    const doc = await store.load(id);
    if (!doc) return;
    setOfferSaved(false);
    applySetup(doc);
    setIndex(await store.used(id, kind));
  }, [store, applySetup, kind]);
  const openSetup = useCallback((id) => leaveSession(() => openSetupNow(id)), [leaveSession, openSetupNow]);

  const newSetupNamed = async (name) => {
    const doc = newSetup({ id: setupId(takenIds(), Date.now()), name: uniqueName(name, takenNames()), app: kind, now: Date.now(), screen: screenNow(), hasCamera: devicesRef.current.cameras.length > 0, names: SCENE_NAMES(), settings: setupSettings(settingsRef.current) });
    await store.add(doc);
    applySetup(doc, { first: true, fresh: true });
    setIndex(await store.used(doc.id, kind));
  };
  const duplicateNamed = async (name) => {
    const doc = duplicateSetup({ ...setupRef.current, stack: stackRef.current, settings: setupSettings(settingsRef.current) }, { id: setupId(takenIds(), Date.now()), name: uniqueName(name, takenNames()), now: Date.now() });
    await store.add(doc);
    // The copy, or the session saved under a name, is the one open, on the panel the person is on.
    applySetup(doc, { first: panelRef.current === 'setup' });
    setIndex(await store.used(doc.id, kind));
  };
  const renameSetup = async (name) => {
    if (!isSaved(setupRef.current)) return;
    const doc = { ...setupRef.current, stack: stackRef.current, name };
    putSetup(doc);
    setIndex(await store.rename(doc));
  };
  // The person's own command, on the saved setup that is open: it goes, and the session is clean.
  const deleteSetup = async () => {
    const doc = setupRef.current;
    if (!isSaved(doc)) return;
    applySetup(cleanNow());
    setIndex(await store.remove(doc.id));
  };

  /**
   * Reset (D-2026-11-22-11): the open session back to clean, on the panel it
   * is on. A saved setup that was open is closed and stays saved as it is; a
   * clean session's own changes go, so that is asked first.
   */
  const [resetAsk, setResetAsk] = useState(false);
  const resetSession = () => {
    if (busyRef.current) return;
    const was = setupRef.current;
    setOfferSaved(false);
    applySetup(cleanNow(), { first: panelRef.current === 'setup' });
    setClipping(false);
    setFrameShape('wide');
    spokenRef.current?.changeTyped?.({ text: '' });
    if (isSaved(was)) toast(t('studio.window.name-closed-stays', { name: was.name }), { ms: 6000 });
  };
  const askReset = () => {
    if (busyRef.current) return;
    if (isSaved(setupRef.current)) resetSession();
    else setResetAsk(true);
  };

  const saveToFile = async () => {
    const doc = { ...setupRef.current, stack: stackRef.current, settings: setupSettings(settingsRef.current) };
    const path = await shell.dialog.save({ title: t('studio.window.save-file'), defaultPath: `${doc.name}.${SETUP_EXT}`, filters: SETUP_FILTERS() });
    if (!path) return;
    try {
      const absent = await saveSetupFile({ shell, path: new RegExp(`\\.${SETUP_EXT}$`, 'i').test(path) ? path : `${path}.${SETUP_EXT}`, setup: doc, streams: doc.streams });
      toast(absent.length ? t('studio.window.saved-n-files', { n: absent.length }) : t('common.saved-name', { name: basename(path) }), { tone: absent.length ? undefined : 'good', ms: 5000 });
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
    }
  };
  const openPath = async (path) => {
    try {
      const opened = await openSetupFile({ shell, path, store, sources: sourcesRef.current || [], devices: devicesRef.current.labelled ? devicesRef.current : null, app: kind });
      // A setup saved for the other app opens there.
      if (opened.savedApp && opened.savedApp !== kind && !boot?.handed) {
        shell.win.create({ app: opened.savedApp, file: path, query: { handed: 1 } });
        shell.win.close({ force: true });
        return;
      }
      setFileOpening(opened);
    } catch {
      toast(t('studio.window.setup-file-could'), { tone: 'bad', ms: 6000 });
    }
  };
  openFileRef.current = openPath;
  const openFromFile = async () => {
    const picked = await shell.dialog.open({ title: t('common.open-a-file'), filters: SETUP_FILTERS() });
    if (picked?.[0]) openPath(picked[0]);
  };
  const addOpenedFile = () => leaveSession(async () => {
    const doc = fileOpening.setup;
    setFileOpening(null);
    setOfferSaved(false);
    await store.add(doc);
    applySetup(doc);
    setIndex(await store.used(doc.id, kind));
  });

  // The question's three answers: saved under a name and then left, left as it is, or not left at all.
  const keepNamed = async (name) => {
    const then = keepAsk?.then;
    setKeepAsk(null);
    await duplicateNamed(name);
    await then?.();
  };
  const keepDropped = () => {
    const then = keepAsk?.then;
    setKeepAsk(null);
    // Said once: the close that follows is not asked again.
    setChanged(false);
    then?.();
  };

  /* ── the disk ──────────────────────────────────────────────────────── */

  const camerasShown = airStack.cameraOff ? 0 : airStack.items.filter((it) => it.on && it.kind === 'camera').length;
  // Each camera with a file of its own writes as well as the picture of the whole.
  const ownFiles = into ? into.into !== 'slide' : Boolean(settings.isolated);
  const cameraFiles = ownFiles ? camerasShown : 0;
  const rate = useMemo(() => bytesPerSecond({ fps: settings.fps, cap: settings.size, quality: settings.quality, camera: false, mic: true, system: false }, { screen: settings.size === 720 ? { width: 1280, height: 720 } : { width: 1920, height: 1080 } })
    + cameraFiles * bytesPerSecond({ fps: 30, cap: 720, quality: settings.quality, camera: false, mic: false, system: false }, { screen: { width: 1280, height: 720 } }), [cameraFiles, settings.fps, settings.size, settings.quality]);
  const checkDisk = useCallback(async () => {
    // The drive being written: a recording into a slide goes to the temporary folder, not the recordings folder.
    const where = (phaseRef.current === 'recording' && takenRef.current) || settings.folder;
    if (!where) return null;
    try {
      const { free } = await shell.capture.space({ path: where });
      const state = { ...diskState(free, rate), free };
      setDisk(state);
      return state;
    } catch {
      return null;
    }
  }, [shell, settings.folder, rate]);
  useEffect(() => { if (phase === 'setup') checkDisk(); }, [phase, checkDisk]);

  // The recordings folder's latest takes, for the menu's Recent Recordings.
  const loadRecent = useCallback(async () => {
    if (!settings.folder) return;
    try {
      const list = await shell.fs.list({ path: settings.folder, filter: SOUND_EXT });
      setRecent((list || []).filter((f) => !f.dir).sort((a, b) => (b.mtime || 0) - (a.mtime || 0)).slice(0, 10));
    } catch { setRecent([]); }
  }, [shell, settings.folder]);
  useEffect(() => { loadRecent(); }, [loadRecent, saved]);

  /* ── recording ─────────────────────────────────────────────────────── */

  const getTall = useCallback(() => {
    const size = settingsRef.current.size;
    const was = tallPicture.current;
    if (was && (was.inUse() || was.canvas.width === tallSize(size).width)) return was;
    tallPicture.current = makeTallProgram({ wide: program.current, media, size });
    return tallPicture.current;
  }, [media]);

  const recKind = recordKind(airStack);
  const begin = useCallback(async () => {
    try {
      setSaved(null);
      spokenRef.current.clearCues();
      const current = program.current?.stack || stackRef.current;
      const soundOnly = recordKind(current) === 'sound';
      const set = settingsRef.current;
      // For Video every source is a file of its own and there is no other; for a slide one file; on its own the Recorder makes one, and the sources too when asked.
      const takes = (into ? into.into !== 'slide' : set.isolated && !soundOnly) ? await makeTakes({ stack: current, media, shell, settings: set }) : [];
      let path = null;
      let type = null;
      if (into?.into === 'slide') {
        type = recordingType();
        ({ path } = await shell.fs.temp({ ext: type.startsWith('video/mp4') ? 'mp4' : 'webm' }));
      } else if (!into) {
        const name = soundOnly ? takeFileName(t('common.sound'), new Date(), 'weba') : takeFileName(t('common.recording'), new Date(), 'webm');
        ({ path } = await shell.capture.take({ dir: set.folder, name }));
      }
      takenRef.current = path;
      if (liveRecord.current && !soundOnly && settingsRef.current.liveCopyShape === 'tall') {
        const tall = getTall();
        tall.attach();
        copyProgram.current = tall;
      }
      // A disk that stops taking the recording ends it now: every frame after that would be lost unseen.
      // Set after the tall copy is in place, for it is that copy which is recording then.
      recorderNow().onWriteFailed = () => { if (phaseRef.current === 'recording') stopRef.current?.(); };
      await recorderNow().record({ shell, path, soundOnly, type, takes });
      pointerOn.current = false;
      const screenTake = takes.find((k) => k.role === 'screen');
      if (into && screenTake?.ref) {
        const pt = await shell.capture.pointer({ on: true, id: screenTake.ref, fps: set.fps }).catch(() => null);
        pointerOn.current = Boolean(pt?.tracking);
        if (!pt?.tracking) toast(t('studio.window.pointer-not-written'), { ms: 7000 });
      }
      setPhase('recording');
      setPaused(false);
      warned.current = false;
      const c = await shell.capture.controls({ on: true, paused: false, minimise: settingsRef.current.minimise }).catch(() => null);
      setKeys(c);
    } catch (err) {
      copyProgram.current?.detach();
      copyProgram.current = null;
      setPhase('setup');
      toast(err?.message || String(err), { tone: 'bad', ms: 6000 });
    }
  }, [shell, toast, into, media]);

  const record = useCallback(async () => {
    if (phaseRef.current !== 'setup') return;
    if (!recordKind(program.current?.stack || stackRef.current)) { toast(t('studio.window.video-sound-both'), { ms: 5000 }); return; }
    const state = await checkDisk();
    if (state?.level === 'stop') { toast(t('studio.window.not-enough-space'), { tone: 'bad', ms: 6000 }); return; }
    if (settingsRef.current.countdown > 0) { setCount(settingsRef.current.countdown); setPhase('countdown'); }
    else { setPhase('starting'); begin(); }
  }, [checkDisk, begin, toast]);

  useEffect(() => {
    if (phase !== 'countdown') return undefined;
    if (count <= 0) { setPhase('starting'); begin(); return undefined; }
    const timer = setTimeout(() => setCount((n) => n - 1), 1000);
    return () => clearTimeout(timer);
  }, [phase, count, begin]);

  /* ── for another window (A7) ───────────────────────────────────────── */

  useEffect(() => {
    if (!into) return undefined;
    const line = openLink(into.channel, (m) => {
      if (m.type === 'brief') setBrief(m);
      else if (m.type === 'took') handed.current?.(true);
      else if (m.type === 'gone') { link.current = null; handed.current?.(false); }
    });
    link.current = line;
    line.post({ type: 'ready' });
    const bye = () => { if (link.current && !finished.current) line.post({ type: 'cancel' }); };
    window.addEventListener('pagehide', bye);
    if (into.title) shell.win.setTitle({ title: t('studio.window.recording-into-name', { name: into.title }) }).catch(() => {});
    return () => { window.removeEventListener('pagehide', bye); link.current = null; line.close(); };
  }, [into, shell]);

  /** The takes given to the window that asked. Answers false if nobody took them: they are then shown here, as a recording is. */
  const handOver = useCallback((done, pointer, spokenCues = []) => new Promise((resolve) => {
    if (!link.current) { resolve(false); return; }
    // The pointer's moves and clicks, the shortcuts pressed and what each click hit (S31).
    const marks = pointer && (pointer.samples?.length || pointer.clicks?.length || pointer.keys?.length) ? pointer : null;
    const firstScreen = done.takes.findIndex((k) => k.role === 'screen');
    const takes = done.takes.length ? done.takes.map((k, i) => (i === firstScreen && marks ? { ...k, pointer: marks } : k)) : [{
      role: 'screen', path: done.path, contentType: done.type.split(';')[0], ext: done.path.split('.').pop(), carrier: true, hasAudio: done.heard,
      width: canvases.air.width, height: canvases.air.height, duration: done.seconds, written: done.written,
    }];
    const answered = (took) => {
      clearTimeout(timer);
      // An answer after the wait gave up: the window that asked has the recording after all, so this one closes now
      // (11 Nov gate: a busy slide window answered after 4 s, and the Recorder stayed open over a file the slide then removed).
      // A late answer closes only a Recorder with nothing running: one that has
      // started recording again since keeps its own question for closing.
      handed.current = (late) => { if (late && lateCloseAllowed(phaseRef.current)) shell.win.close({ force: true }).catch(() => {}); };
      if (took) {
        // Still "stopping" as far as the page's last render knows: without
        // this its own guard holds the close to ask "Stop recording?".
        closing.current = true;
        shell.win.close({ force: true }).catch(() => { closing.current = false; });
      }
      resolve(took);
    };
    // A window that closes answers 'gone' at once; this is only for one that went without a word.
    const timer = setTimeout(() => answered(false), 20000);
    handed.current = answered;
    finished.current = true;
    link.current.post({ type: 'done', takes, ...(spokenCues.length ? { spoken: spokenCues } : {}) });
  }), [shell, canvases]);

  const setPrompterSpeed = useCallback((speed) => {
    if (!brief?.prompter) { setOwnPrompter((p) => (p ? { ...p, speed } : p)); return; }
    setBrief((b) => ({ ...b, prompter: { ...b.prompter, speed } }));
    link.current?.post({ type: 'speed', value: speed });
  }, [brief]);

  const stop = useCallback(async () => {
    if (phaseRef.current === 'countdown') { setPhase('setup'); return; }
    if (phaseRef.current !== 'recording') return;
    setPhase('stopping');
    shell.capture.controls({ on: false }).catch(() => {});
    const thumb = stillOf(canvases.air);
    try {
      const pointer = pointerOn.current ? await shell.capture.pointer({ on: false }).catch(() => null) : null;
      pointerOn.current = false;
      const done = await recorderNow().stop();
      const cues = spokenRef.current.takeCues(done.seconds);
      if (done.failed && into) toast(t('studio.window.writing-stopped-reason', { reason: done.failed }), { tone: 'bad', ms: 10000 });
      // Which file it is, when it is not the only one.
      const unopened = done.unplayable.map((file) => basename(file)).join(', ');
      if (unopened) toast([unopened, t('pictures.file-could-not')].join(': '), { tone: 'bad', ms: 10000 });
      if (into && await handOver(done, pointer, cues)) return;
      // Kept apart with no file of the whole: the first take stands for it on the card.
      const shown = done.path ? done : { ...done, path: done.takes[0]?.path || '', written: done.takes.reduce((n, k) => n + (k.written || 0), 0) };
      setSaved({ ...shown, thumb, ...(cues.length && done.takes?.length ? { spoken: cues } : {}) });
      if (done.failed) toast(t('studio.window.writing-stopped-reason', { reason: done.failed }), { tone: 'bad', ms: 10000 });
      else if (!done.unplayable.length) toast(t('common.saved-name', { name: basename(shown.path) }), { tone: 'good', ms: 5000 });
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
    } finally {
      // Kept or not, the tall copy is over: the next recording is not made from it.
      copyProgram.current?.detach();
      copyProgram.current = null;
      setPhase('setup');
      setPaused(false);
      setElapsed(0);
    }
  }, [shell, toast, canvases, into, handOver]);
  stopRef.current = stop;

  // Record again, from the notice that nothing is recorded yet. A recording that has begun meanwhile is left alone.
  const recordAgain = useCallback(() => {
    if (phaseRef.current !== 'recording' || !recorderNow()?.nothingYet) return;
    again.current = liveRecord.current ? 'copy' : 'own';
    stopRef.current?.();
  }, []);
  useEffect(() => {
    const what = again.current;
    if (!what || (phase !== 'setup' && phase !== 'recording')) return;
    if (what === 'copy' && phase === 'setup' && liveRecord.current && !closing.current) {
      again.current = 'copy started';
      setPhase('starting');
      begin();
      return;
    }
    // Once only: a start that failed has said why, and is not tried again by itself.
    again.current = null;
    if (what === 'own' && phase === 'setup' && !closing.current) record();
    // A broadcast that ended while its copy was starting takes the copy with it.
    else if (what === 'copy started' && phase === 'recording' && !liveRecord.current) stopRef.current?.();
  }, [phase, begin, record]);

  const togglePause = useCallback(() => {
    if (phaseRef.current !== 'recording') return;
    // The one that records: a broadcast's tall copy has a program of its own.
    const p = recorderNow();
    if (p.paused) p.resume();
    else p.pause();
    setPaused(p.paused);
    shell.capture.controls({ on: true, paused: p.paused }).catch(() => {});
    if (pointerOn.current) shell.capture.pointer({ on: true, paused: p.paused }).catch(() => {});
  }, [shell]);
  pauseRef.current = togglePause;
  useEffect(() => () => { if (pointerOn.current) shell.capture.pointer({ on: false }).catch(() => {}); }, [shell]);

  // The computer is held awake while something goes out or is recorded, the screen too unless it is sound alone (B134).
  const onBattery = useCallback(() => toast(t('studio.window.computer-battery-plug'), { ms: 9000 }), [toast]);
  const awakeFor = running || (phase !== 'setup' && recKind !== 'sound') ? 'picture' : phase !== 'setup' ? 'sound' : null;
  useEffect(() => {
    shell.capture.awake?.({ kind: awakeFor }).then((r) => { if (r?.battery) onBattery(); }).catch(() => {});
  }, [shell, awakeFor, onBattery]);
  useEffect(() => () => { shell.capture.awake?.({ kind: null }).catch(() => {}); }, [shell]);

  const pictureRef = useRef(null);
  useEffect(() => shell.on('capture:command', ({ command, ...request } = {}) => {
    if (command === 'remote') remoteRef.current?.(request);
    else if (command === 'stop') stopRef.current?.();
    else if (command === 'pause') pauseRef.current?.();
    else if (command === 'picture') pictureRef.current?.();
    else if (command === 'battery') onBattery();
  }), [shell, onBattery]);
  // Take Picture's key, from anywhere while this window is open.
  const [pictureKey, setPictureKey] = useState('');
  useEffect(() => {
    shell.capture.pictureKey({ on: true }).then((r) => setPictureKey(r?.key || '')).catch(() => {});
    return () => { shell.capture.pictureKey({ on: false }).catch(() => {}); };
  }, [shell]);

  useEffect(() => {
    if (phase !== 'recording') return undefined;
    setSilent(false);
    let quiet = 0;
    const tick = setInterval(() => {
      const now = recorderNow();
      setElapsed(now?.elapsed || 0);
      // Looked at a second running: after a long hold-up a piece may be waiting its turn behind this.
      quiet = now?.nothingYet ? quiet + 1 : 0;
      setSilent(quiet >= SILENT_TICKS);
      if (quiet % SILENT_AGAIN_TICKS !== SILENT_TICKS) return;
      toast(t('common.not-recorded-yet'), { tone: 'bad', ms: 12000, action: { label: t('common.record-again'), run: recordAgain } });
      shell.capture.controls({ on: true, paused: false, alert: true }).catch(() => {});
    }, 250);
    const watch = setInterval(async () => {
      const state = await checkDisk();
      if (!state || phaseRef.current !== 'recording') return;
      if (state.level === 'stop') {
        toast(t('studio.window.disk-nearly-full'), { tone: 'bad', ms: 8000 });
        stopRef.current?.();
      } else if (state.level === 'low' && !warned.current) {
        warned.current = true;
        toast(t('studio.window.about-minutes-minutes', { minutes: Math.max(1, Math.floor(state.minutes)) }), { ms: 8000 });
      }
    }, DISK_EVERY_MS);
    // The window that asked keeps a copy of what is recorded so far, to offer back after a crash.
    const copy = link.current ? setInterval(() => { if (phaseRef.current === 'recording') link.current?.post({ type: 'progress', takes: program.current.takesSoFar() }); }, COPY_EVERY_MS) : null;
    return () => { clearInterval(tick); clearInterval(watch); if (copy) clearInterval(copy); };
  }, [phase, checkDisk, toast, shell, recordAgain]);

  /* ── pictures, at any time ─────────────────────────────────────────── */

  const selRef = useRef(null);
  selRef.current = selItem;
  const snapNow = useCallback(async () => {
    setShotCount(null);
    try {
      const of = settingsRef.current.shot === 'program' ? null : selRef.current;
      const shot = await program.current?.snapshot(of);
      if (!shot) { toast(t('studio.window.nothing-take-yet'), { tone: 'bad', ms: 5000 }); return; }
      const { path } = await shell.capture.take({ dir: settingsRef.current.folder, name: takeFileName(t('common.picture'), new Date(), 'png') });
      await shell.fs.write({ path, bytes: shot.bytes });
      setFlash((n) => n + 1);
      setPicture((old) => {
        if (old?.url) URL.revokeObjectURL(old.url);
        return { path, width: shot.width, height: shot.height, url: URL.createObjectURL(new Blob([shot.bytes], { type: 'image/png' })) };
      });
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 6000 });
    }
  }, [shell, toast, into, media]);

  const takePicture = useCallback(() => {
    if (shotCount != null) return;
    if (settingsRef.current.shotTimer > 0) setShotCount(settingsRef.current.shotTimer);
    else snapNow();
  }, [shotCount, snapNow]);
  pictureRef.current = takePicture;

  // Home's Take a picture (?picture=1): one taken, once what was kept has had a moment to show.
  const askedPicture = useRef(new URLSearchParams(location.search).has('picture'));
  useEffect(() => {
    if (!loaded || !askedPicture.current || !stack.items.length) return;
    askedPicture.current = false;
    setTimeout(() => pictureRef.current?.(), 1500);
  }, [loaded, stack]);

  useEffect(() => {
    if (shotCount == null) return undefined;
    if (shotCount <= 0) { snapNow(); return undefined; }
    const timer = setTimeout(() => setShotCount((n) => (n == null ? n : n - 1)), 1000);
    return () => clearTimeout(timer);
  }, [shotCount, snapNow]);

  useEffect(() => () => { if (picture?.url) URL.revokeObjectURL(picture.url); }, [picture]);

  const copyPicture = useCallback(async () => {
    try {
      const { bytes } = await shell.fs.read({ path: picture.path });
      await shell.clipboard.writeImage({ bytes });
      toast(t('studio.window.picture-clipboard'), { tone: 'good', ms: 3000 });
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 6000 });
    }
  }, [shell, picture, toast]);

  /* ── going live (Live Broadcast) ───────────────────────────────────── */

  // The bitrate the slowest destination can carry: the encoder follows it, and the bar says so.
  const [liveRate, setLiveRate] = useState(null);
  useEffect(() => (isLive ? shell.on('live:status', ({ destinations = [], kbps, target, trying: trial } = {}) => {
    if (trial) return;
    setLiveStatus(destinations);
    setWentOut((was) => liveKit.onAirNow(was, { status: destinations, open: true }));
    if (wasOut.current == null && liveKit.onAirNow(false, { status: destinations, open: true })) wasOut.current = Date.now();
    if (kbps) setLiveRate({ kbps, target });
  }) : undefined), [shell, isLive]);
  const kbps = isLive ? liveKit.liveBitrate(settings.size, settings.fps) : 0;

  // The bar on top of the Live panel runs the broadcast; here a copy is kept as it goes.
  const barPhase = useCallback((p, since, trial = null, pictures = null) => {
    setLivePhase(p);
    setTrying(Boolean(trial) && p !== 'off');
    if (trial) {
      if (p === 'starting') { setSaved(null); setEnded(null); }
      // From here the picture is what matters, not the question where to go live.
      if (p === 'live') setWhereLater(true);
      if (trial.result) setEnded({ seconds: trial.result.seconds, tried: trial.result });
      return;
    }
    // Each broadcast begins with nothing out, whatever the last one ended with.
    if (p === 'off') { setWentOut(false); setLiveStatus([]); }
    // The end card says how long it was out, whether a copy was kept or not. One that never went out has no card.
    if (p === 'starting') { wasOut.current = null; setSaved(null); setEnded(null); }
    if (p === 'off' && wasOut.current != null) { setEnded({ seconds: (Date.now() - wasOut.current) / 1000, pictures }); wasOut.current = null; }
    if (since) setLiveSince(since);
    if (p === 'live' && settingsRef.current.liveCopy && !copyBarred.current && phaseRef.current === 'setup') { liveRecord.current = true; setPhase('starting'); begin(); }
    if (p === 'off' && liveRecord.current) { liveRecord.current = false; stopRef.current?.(); }
  }, [begin]);

  // The end card: put away for the next one, and the file it shows given another name.
  const clearEnd = useCallback(() => { setSaved(null); setEnded(null); }, []);
  const renameSaved = useCallback(async (typed) => {
    setRenaming(false);
    const from = saved?.path;
    const to = from ? renamedTo(from, typed) : null;
    if (!to || to.path === from) return;
    try {
      await shell.app.renameRecent({ path: from, name: to.name });
      setSaved((now) => (now?.path === from ? { ...now, path: to.path, ...(now.takes?.length ? { takes: now.takes.map((k) => (k.path === from ? { ...k, path: to.path } : k)) } : {}) } : now));
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
    }
  }, [shell, saved, toast]);

  const endLive = useCallback(async () => { await liveControl.current?.end(); }, []);

  // Which streams are on is the setup's.
  const changeLiveOn = useCallback((ids) => {
    const doc = setupRef.current;
    if (!doc) return;
    const fresh = { ...doc, liveOn: ids };
    putSetup(fresh);
    if (isSaved(doc)) store.save(fresh);
    rememberLiveOn(ids);
  }, [putSetup, store, rememberLiveOn]);

  const [, setLiveTick] = useState(0);
  useEffect(() => {
    if (livePhase !== 'live') return undefined;
    const tick = setInterval(() => setLiveTick((n) => n + 1), 1000);
    return () => clearInterval(tick);
  }, [livePhase]);

  // Closing the window while live is asked first; the broadcast ends with it.
  // So is closing on a new session the person arranged, which is written nowhere.
  useEffect(() => {
    const onBefore = (e) => {
      if (closeHeld({ phase: phaseRef.current, live: liveRef.current, closing: closing.current })) {
        e.preventDefault();
        e.returnValue = false;
        setCloseAsk(true);
        return;
      }
      if (closing.current || !sessionUnkept({ setup: setupRef.current, changed: changedRef.current })) return;
      e.preventDefault();
      e.returnValue = false;
      setKeepAsk({ naming: false, then: () => { closing.current = true; return shell.win.close({ force: true }).catch(() => { closing.current = false; }); } });
    };
    window.addEventListener('beforeunload', onBefore);
    return () => window.removeEventListener('beforeunload', onBefore);
  }, []);

  // Restart and update asks first about a take still being recorded, as it does about unsaved work,
  // and about a new session the person arranged and has not saved.
  const unkept = sessionUnkept({ setup, changed });
  useEffect(() => {
    const taking = phase === 'recording' || phase === 'stopping';
    shell.win.setDirty({ dirty: taking || unkept, name: taking || !unkept ? t('common.recording') : setup.name, asksItself: true }).catch(() => {});
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, phase, unkept]);

  // Gone in the middle of a recording: the keys and the tray are let go.
  useEffect(() => () => { if (phaseRef.current === 'recording') shell.capture.controls({ on: false }).catch(() => {}); }, [shell]);

  const chooseFolder = useCallback(async () => {
    const picked = await shell.dialog.open({ title: t('studio.window.save-recordings-in'), directory: true, defaultPath: settings.folder });
    if (!picked?.[0]) return;
    change({ folder: picked[0] });
    // Remembered for the next new session, beside the settings kept in every setup; never joined into a setup's own.
    globalRef.current = { ...globalRef.current, lastFolder: picked[0] };
    store.setGlobal(globalRef.current);
  }, [shell, settings.folder, change, store]);
  const choosePlaceholder = useCallback(async () => {
    const picked = await shell.dialog.open({ title: t('common.choose-a-picture'), filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'] }] });
    if (picked?.[0]) changeStack((s) => ({ ...s, placeholder: picked[0] }));
  }, [shell, changeStack]);
  const chooseMusic = useCallback(async () => {
    const picked = await shell.dialog.open({ title: t('studio.window.choose-music'), filters: [{ name: t('common.sound'), extensions: ['mp3', 'm4a', 'wav', 'ogg', 'weba', 'webm', 'flac'] }] });
    if (picked?.[0]) changeStack((s) => ({ ...s, music: picked[0] }));
  }, [shell, changeStack]);

  // Opened for a slide, a scene or a voice: a setup of its own, never saved and never in the menu, as the tools' is.
  const intoReady = useRef(false);
  useEffect(() => {
    if (!into || !loaded || !sources || intoReady.current) return;
    intoReady.current = true;
    setPanel('main');
    if (into.into === 'video' && into.kind !== 'voice') return;
    const voice = into.kind === 'voice';
    let st = { ...emptyStack(), sounds: stackRef.current.sounds.map((x) => (voice && x.kind === 'mic' ? { ...x, live: true, muted: false } : x)) };
    const screen = sources.find((x) => x.kind === 'screen') || sources[0];
    if (!voice && screen) st = addItem(st, { kind: screen.kind === 'window' ? 'window' : 'screen', ref: screen.id, name: screen.name }).stack;
    if (into.into === 'intro') st = addItem(st, { kind: 'camera', ref: '', shape: 'circle' }).stack;
    if (voice) st = applyScene(st, { key: SOUND_ONLY });
    putSetup({ ...setupRef.current, tools: true, name: t('studio.window.this-recording') });
    putStack(normaliseStack(st));
    setAir(null);
  }, [into, loaded, sources, putSetup, putStack]);

  /* ── the AI tools' Recorder (recorder_* tools, office-shell recorder-remote.js) ── */

  // A recording the tools ask for is made as a person's is: the source shown, the settings set,
  // Record pressed, without the countdown. It runs in a setup of its own, never saved and never
  // in the menu; the person's own setup, stack and settings come back when it ends.
  // What it answers goes to the AI app, in English as every tool's answer is, not the window's words.
  // The Recorder takes its own, and Live Broadcast its own (below).
  const answer = useCallback((reply, result, error = null) => {
    shell.capture.remoteReply({ reply, result, error: error ? String(error) : null }).catch(() => {});
  }, [shell]);
  useEffect(() => {
    if ((kind !== 'recorder' && kind !== 'broadcast') || into) return undefined;
    shell.capture.remoteListen({ on: true }).catch(() => {});
    return () => { shell.capture.remoteListen({ on: false }).catch(() => {}); };
  }, [shell, kind]);
  const giveBack = useCallback((kept) => {
    putSetup(kept.setup);
    putStack(kept.stack);
    change(kept.settings);
  }, [putSetup, putStack, change]);
  remoteRef.current = kind !== 'recorder' || into ? null : async ({ op, args = {}, reply } = {}) => {
    if (op === 'sources') {
      try {
        const list = (await shell.capture.sources()) || [];
        setSources(list);
        answer(reply, list.map((x) => ({ id: x.id, name: x.name, kind: x.kind })));
      } catch (err) {
        answer(reply, null, err?.message || err);
      }
      return;
    }
    if (op === 'state') {
      answer(reply, { phase, seconds: Math.round(elapsed / 1000), disk: disk ? { level: disk.level, minutes: Math.floor(disk.minutes) } : null, saved, forTools: Boolean(remote.current) });
      return;
    }
    if (op === 'start') {
      // A Recorder the tools have just opened is still reading in the person's setup, which would land
      // over the tools' own and take their window away: the start waits for it.
      for (let n = 0; !loadedRef.current && n < 300; n++) await new Promise((r) => setTimeout(r, 50));
      if (!loadedRef.current) { answer(reply, null, 'The Recorder is still opening. Ask again in a moment.'); return; }
      if (phaseRef.current !== 'setup' || remote.current) { answer(reply, null, 'The Recorder is already recording.'); return; }
      let list = [];
      try { list = (await shell.capture.sources()) || []; } catch { /* none to give */ }
      const src = list.find((x) => x.id === args.source);
      if (!src) { answer(reply, null, 'That window or screen is not there to record. recorder_windows names those there are.'); return; }
      // A stack of its own: the source, the camera when asked, the title, the sounds asked for.
      let s = { ...emptyStack(), sounds: [{ id: 'mic-1', kind: 'mic', ref: '', name: '', live: Boolean(args.microphone), muted: false, gain: 1 }, { id: 'system-1', kind: 'system', ref: '', name: '', live: args.sound !== false, muted: false, gain: 1 }] };
      const screenAdded = addItem(s, { kind: src.kind === 'window' ? 'window' : 'screen', ref: src.id, name: src.name });
      s = screenAdded.stack;
      if (args.camera) s = addItem(s, { kind: 'camera', ref: '', shape: 'circle' }).stack;
      const want = builtInScenes(s).find((sc) => sc.key === (args.scene || 'screen')) || builtInScenes(s).find((sc) => sc.key === 'screen');
      s = applyScene(s, want);
      if (args.title) s = addItem(s, { kind: 'title', text: args.title }).stack;
      const kept = { setup: setupRef.current, stack: stackRef.current, settings: settingsRef.current };
      remote.current = { startReply: reply, kept, item: screenAdded.id, source: src.id, folder: args.folder, triggered: false };
      setSources(list);
      putSetup({ ...kept.setup, tools: true, name: t('studio.window.for-the-tools') });
      putStack(normaliseStack(s));
      setAir(null);
      change({ size: args.size ?? settings.size, fps: args.fps ?? settings.fps, folder: args.folder, countdown: 0 });
      // A source that gives no picture: said, and the person's own put back.
      const asked = remote.current;
      setTimeout(() => {
        if (remote.current !== asked || asked.triggered) return;
        remote.current = null;
        giveBack(asked.kept);
        answer(reply, null, 'The Recorder had no picture of that window to record.');
      }, 20000);
      return;
    }
    if (op === 'stop') {
      if (phaseRef.current !== 'recording') { answer(reply, null, 'Nothing is recording.'); return; }
      remote.current = { ...(remote.current || { kept: null, triggered: true }), stopReply: reply };
      stopRef.current?.();
    }
  };
  /* ── Live Broadcast read and prepared by the AI tools (live_*, live-remote.js) ── */

  const livePhaseRef = useRef(livePhase);
  livePhaseRef.current = livePhase;
  const airRef = useRef(airStack);
  airRef.current = airStack;
  // The window's own side of a request. Read from the refs: a request may take a moment.
  const liveView = () => ({
    loaded: () => loadedRef.current && Boolean(liveControl.current),
    phase: () => { const bar = liveControl.current?.phase?.() || 'off'; return bar !== 'off' ? bar : livePhaseRef.current; },
    recording: () => phaseRef.current !== 'setup',
    stack: () => stackRef.current,
    air: () => airRef.current,
    fixed: () => scenesRef.current.filter((sc) => !sc.own),
    itemName: (it) => it.label || (it.kind === 'guest' && guests.nameOf(it)) || itemName(it.kind === 'camera' && !it.name ? { ...it, name: devicesRef.current.cameras.find((c) => c.id === (it.ref || devicesRef.current.cameras[0]?.id))?.name || '' } : it),
    soundName: (s) => s.name || (s.kind === 'system' ? t('studio.computer-sound') : devicesRef.current.mics.find((m) => m.id === (s.ref || devicesRef.current.mics[0]?.id))?.name || t('common.microphone')),
    level: (id) => media.level(id),
    ticked: () => setupRef.current?.liveOn || [],
    dropped: () => liveControl.current?.dropped?.() || 0,
    fresh: async () => { const { list, devs } = await loadSources(); return { sources: list, devices: devs }; },
    changeStack: (fn) => changeStack(fn),
    addSpare: (sp) => act.addSpare(sp),
    addSound: (sp) => act.addSound(sp),
    choose: (ids) => changeLiveOn(ids),
  });
  if (kind === 'broadcast' && !into) {
    remoteRef.current = async ({ op, args = {}, reply } = {}) => {
      try {
        answer(reply, await answerLive(op, args, liveView()));
      } catch (err) {
        answer(reply, null, err?.message || err);
      }
    };
  }

  // Record pressed once the asked-for source gives its picture and the settings are in place.
  const remoteItem = remote.current ? stack.items.find((it) => it.id === remote.current.item) : null;
  const remoteReady = Boolean(remoteItem && media.stateOf(remoteItem) === 'live');
  useEffect(() => {
    const r = remote.current;
    if (!r?.startReply || r.triggered || phase !== 'setup' || !remoteReady) return;
    if (settings.folder !== r.folder || settings.countdown !== 0) return;
    r.triggered = true;
    record();
  }, [phase, remoteReady, settings, record]);
  // Its answers: started, stopped and saved, or ended by the person's own Stop.
  useEffect(() => {
    const r = remote.current;
    if (!r) return;
    if (r.startReply && r.triggered && phase === 'recording') {
      answer(r.startReply, { recording: true, path: takenRef.current, source: remoteItem?.name || r.source });
      r.startReply = null;
      return;
    }
    if (phase !== 'setup' || !r.triggered) return;
    if (r.startReply) answer(r.startReply, null, 'The recording did not start.');
    if (r.stopReply) answer(r.stopReply, saved ? { path: saved.path, seconds: Math.round(saved.seconds ?? 0), bytes: saved.written ?? null } : null, saved ? null : 'The recording could not be saved.');
    remote.current = null;
    if (r.kept) giveBack(r.kept);
  }, [phase, saved, remoteItem, answer, giveBack]);

  /* ── the keys ──────────────────────────────────────────────────────── */

  // Ctrl+1 and Ctrl+2 change panel, Ctrl+Z and Ctrl+Y undo in Set up. 1 to 9 put up a scene, B Back soon,
  // Space takes the next shot on air with the transition set.
  useEffect(() => {
    const onKey = (e) => {
      const tag = e.target?.tagName;
      const typing = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || e.target?.isContentEditable;
      if (e.ctrlKey || e.metaKey) {
        if (e.altKey) return;
        if (e.key === '1') { e.preventDefault(); goPanel('setup'); return; }
        if (e.key === '2') { e.preventDefault(); goPanel('main'); return; }
        if (typing || panel !== 'setup') return;
        const k = e.key.toLowerCase();
        if (k === 'z' && !e.shiftKey) { e.preventDefault(); undo(); } else if (k === 'y' || (k === 'z' && e.shiftKey)) { e.preventDefault(); redo(); }
        return;
      }
      if (e.altKey || typing || panel !== 'main') return;
      if (e.key === ' ' && holding && tag !== 'BUTTON') { e.preventDefault(); take(stackRef.current.transition); return; }
      if (isLive && e.key.toLowerCase() === 'b') { e.preventDefault(); pickScene(special[0]); return; }
      const n = Number(e.key);
      const numbered = scenes.filter((sc) => sc.own);
      if (n >= 1 && n <= 9 && numbered[n - 1]) { e.preventDefault(); pickScene(numbered[n - 1]); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  /* ── the menu ──────────────────────────────────────────────────────── */

  // No New or Open: a second window would share the one camera, and a recording is opened in Video.
  const settingsLabel = isLive ? t('studio.window.live-broadcast') : t('studio.window.recorder-settings');
  const appMenu = useAppMenu({
    shell,
    appKey: kind,
    own: [
      ...(isLive ? [{ label: t('studio.window.live-destinations'), icon: 'globe', run: () => setLiveOpen(true) }] : []),
      { label: t('studio.window.open-in-video'), icon: 'video', run: async () => {
        const files = await shell.dialog.open({ title: t('common.open-in-video'), defaultPath: settings.folder, filters: [{ name: t('studio.window.video-and-sound'), extensions: SOUND_EXT }] });
        if (files?.[0]) shell.win.create({ app: 'video', file: files[0] });
      } },
      { label: t('studio.window.recordings-folder'), icon: 'folderOpen', run: () => { if (settings.folder) shell.shell.openPath({ path: settings.folder }).catch(() => {}); } },
      { label: t('studio.window.recent-recordings'), icon: 'clock', items: recent.length ? recent.map((f) => ({ label: f.name, icon: 'video', title: f.path, run: () => shell.win.create({ app: 'video', file: f.path }) })) : [{ label: t('studio.window.no-recordings-yet'), disabled: true }] },
      // Left out while recording, live or in the tools' hands, as the Setups button is locked then.
      ...(phase !== 'setup' || running || !setup || setup.tools ? [] : [{ label: t('studio.reset-new-session'), icon: 'refresh', run: askReset }]),
      { label: settingsLabel, icon: 'settings', run: () => setSettingsOpen(true) },
      { label: t('studio.keyboard-keys'), icon: 'info', run: () => setKeysOpen(true) },
    ],
  });

  /* ── the window ────────────────────────────────────────────────────── */

  const recording = phase === 'recording' || phase === 'stopping';
  const recWord = paused ? t('common.paused') : silent ? t('common.not-recorded-yet') : t('common.recording');
  const busy = phase !== 'setup' || running;
  busyRef.current = busy || Boolean(setup?.tools);
  // Guests from Talk (guests.js): not in a Recorder opened for another window, nor in the tools' own session.
  const guests = useGuests({
    shell, how: isLive ? 'live' : 'record', enabled: !into && !setup?.tools, loaded, media, canvas: canvases.air, stack, airStack, changeStack, setAir,
    onAir: isLive ? live || recording : recording, copy: isLive && settings.liveCopy, taping: recording || phase === 'starting' || phase === 'countdown', toast,
  });
  copyBarred.current = guests.copyBarred;
  const noCopy = guests.copyBarred;
  const liveFor = live && liveSince ? Date.now() - liveSince : 0;
  const anyShown = stack.items.some((it) => it.on);
  const canRecord = phase === 'setup' && Boolean(recKind) && disk?.level !== 'stop';
  const minutes = disk ? Math.floor(disk.minutes) : null;
  const diskNote = disk == null ? '' : disk.level === 'stop' ? t('studio.window.not-enough-space')
    : disk.minutes < 120 ? t('studio.window.room-about-minutes', { minutes: Math.max(0, minutes) })
      : t('studio.window.room-about-hours', { hours: Math.floor(disk.minutes / 60) });
  const viewers = live ? watchingNow(liveStatus) : null;
  const liveRateText = live && liveRate?.kbps && liveRate.kbps < liveRate.target ? `${t('studio.window.n-kb-s', { n: liveRate.kbps })} ${t('studio.window.lowered-keep-upload')}` : '';
  const recordLabel = recKind === 'sound' ? t('studio.window.record-sound') : t('common.record');
  const recordTip = `${recordLabel}. ${t('studio.window.computer-stays-awake')}`;
  const stopTip = keys?.stop ? `${t('common.stop')} (${keys.stop})` : t('common.stop');
  const mainLabel = isLive ? t('common.live') : t('common.record');

  const setups = useSetups({ setup, index, busy: busy || Boolean(setup?.tools), lockedWhy: live ? t('studio.window.locked-while-live') : trying ? t('studio.window.locked-while-try') : phase !== 'setup' ? t('studio.window.locked-while') : setup?.tools ? t('studio.window.kept-opened-window') : '', saved: isSaved(setup), openSetup, newSetupNamed, duplicateNamed, renameSetup, deleteSetup, saveToFile, openFromFile, reset: askReset });

  // Two buttons with their words: Arrange, or the way back from it, and More (S59). Guests joins them while people are here.
  const top = (
    <div className="st-top" role="toolbar" aria-label={appName}>
      {into ? <span className="st-into"><Icon name="record" size={13} />{into.title ? t('studio.window.recording-into-name', { name: into.title }) : t('studio.window.recording-slide')}</span> : null}
      {panel === 'setup' ? (
        <span className="st-undo">
          <button type="button" className="st-hist st-undo-btn" disabled={!history.current.back.length} aria-label={t('common.undo')} data-tip={t('studio.window.undo-change-made-arrange', { panel: mainLabel })} onClick={undo}><Icon name="undo" size={15} /></button>
          <button type="button" className="st-hist st-redo-btn" disabled={!history.current.ahead.length} aria-label={t('common.redo')} data-tip={t('studio.window.redo-change-made-arrange')} onClick={redo}><Icon name="redo" size={15} /></button>
        </span>
      ) : null}
      <span className="st-top-gap" />
      {loaded ? guests.button : null}
      {!loaded ? null : (
        <span className="st-panels">
          {panel === 'setup'
            ? <button type="button" className="st-tool-btn st-back" data-panel="main" data-tip={`${mainLabel} (Ctrl+2)`} onClick={() => goPanel('main')}><Icon name="chevronLeft" size={14} />{isLive ? t('studio.window.back-to-live') : t('studio.window.back-to-record')}</button>
            : <button type="button" className="st-tool-btn st-arrange" data-panel="setup" data-tip={t('studio.window.move-size-add')} onClick={() => goPanel('setup')}><Icon name="layers" size={15} />{t('common.arrange')}</button>}
        </span>
      )}
      <button type="button" className={`st-tool-btn st-more-btn${moreOpen ? ' on' : ''}`} aria-haspopup="dialog" aria-expanded={moreOpen} onClick={() => setMoreOpen((v) => !v)}><Icon name="more" size={15} />{t('common.more')}</button>
    </div>
  );

  const emptyWindow = isLive ? unsetWindow(airStack) : null;
  const unsetOnAir = emptyWindow ? {
    name: scenes.find((sc) => sc.key === airStack.scene)?.name || t('studio.window.a-window'),
    choose: () => { goPanel('main'); setPickRow({ kind: 'window', item: emptyWindow.id, current: '' }); if (!busyRef.current) loadSources(); },
  } : null;
  const airName = scenes.find((sc) => sc.key === airStack.scene)?.name;
  // What happens now and the time left on the disk; the size, frames, quality and folder are said once, in Settings.
  const status = (
    <span className="st-status" data-phase={phase}>
      {airNow ? `${t('common.live')} ${clock(liveFor)} · ` : trying ? `${t('studio.trying-nobody-see')} · ` : ''}
      {auto === 'follow' ? `${t('studio.window.following-the')} · ` : auto === 'rotate' ? `${t('studio.window.new-shot-every', { n: stack.rotate.every })} · ` : ''}
      {isLive && airName ? `${airNow ? t('studio.window.on-air-name', { name: airName }) : t('studio.window.showing-name', { name: airName })} · ` : ''}
      {recording ? `${recWord} · ${clock(elapsed)}` : saved ? (saved.unplayable?.includes(saved.path) ? `${basename(saved.path)}: ${t('pictures.file-could-not')}` : t('common.saved-name', { name: basename(saved.path) })) : t('common.ready')}
      {camerasShown > 1 ? ` · ${t('studio.window.n-cameras', { n: camerasShown })}` : ''}
      {diskNote && !recording ? ` · ${diskNote}` : ''}
    </span>
  );

  const cameraNote = (st) => <CameraOffNote stack={st} onTurnOn={toggleCamera} />;
  const overlayShared = (
    <>
      {shotCount != null && shotCount > 0 && phase !== 'countdown' ? <div className="rec-count st-shot-count" aria-live="assertive"><span key={shotCount}>{shotCount}</span></div> : null}
      {flash ? <div key={flash} className="st-flash" aria-hidden="true" /> : null}
      {panel !== 'setup' && phase === 'setup' && !running && (saved || ended) ? null : cameraNote(panel === 'setup' ? stack : airStack)}
    </>
  );

  const shownBoxes = stack.video === 'on' ? stack.items.filter((it) => it.on && !(stack.cameraOff && it.kind === 'camera')) : [];
  const selBox = selItem && selItem.on ? selItem.box : null;
  // What the person works on, drawn over the frame in Set up: the boxes, the clip being drawn, the hints.
  const overlay = (
    <>
      <div className="st-boxes">
        {shownBoxes.map((it) => (
          <div key={it.id} className={`st-box${it.shape === 'circle' ? ' circle' : ''}${selected === it.id ? ' on' : ''}${selected === it.id && clipping ? ' clipping' : ''}`} data-id={it.id}
            style={{ left: `${it.box.x * 100}%`, top: `${it.box.y * 100}%`, width: `${it.box.w * 100}%`, height: `${it.box.h * 100}%` }}>
            {selected === it.id && !clipping ? ['nw', 'ne', 'sw', 'se'].map((c) => <span key={c} className="st-handle" data-c={c} />) : null}
          </div>
        ))}
      </div>
      {guides.map((g, i) => <div key={i} className={`st-guide ${g.axis}`} style={g.axis === 'x' ? { left: `${g.at * 100}%` } : { top: `${g.at * 100}%` }} />)}
      {drawing ? (
        <Drawn drawing={drawing} />
      ) : null}
      {clipping && selBox && !drawing ? <div className="rec-hint">{t('studio.window.drag-over-part', { name: itemName(selItem) })}</div> : null}
      {stack.video === 'on' && !anyShown && loaded ? <div className="st-empty">{sources == null ? t('common.looking-open') : t('studio.window.show-screen-window')}</div> : null}
    </>
  );

  // A start with setups saved says where they are, over whichever panel is open.
  const savedList = index ? menuOrder(index) : [];
  const savedBand = !into && offersSaved({ shown: offerSaved, setup, changed, count: savedList.length, busy })
    ? <SavedSetupsBand list={savedList} onOpen={openSetup} onClose={() => setOfferSaved(false)} /> : null;

  const beforeLive = useBeforeLive({ stack: airStack, setup, changed, list: savedList, sceneName: airName || '', openSetup, turnOn: toggleCamera });

  // Everything the panels draw from and act on.
  const s = {
    savedBand, cameraNote,
    into, brief, setPrompterSpeed, ownPrompter, editPrompter: () => setPrompterAsk(true),
    shell, media, program: program.current, canvases, isLive, stack, named, scenes, sources, devices, settings, setup, missing, loaded,
    holding, air, airStack, onAirKey: airStack.scene, nextKey: stack.scene, anyShown,
    phase, recording, paused, elapsed, count, busy, canRecord, recordLabel, recordTip, stopTip, record, stop, togglePause,
    ending: phase === 'setup' && !running && Boolean(saved || ended), saved, ended, clearEnd, askRename: () => setRenaming(true), picture, takePicture, copyPicture, pictureKey, shotCount, overlayShared,
    live, trying, airNow, livePhase, liveFor, liveBarHost, setLiveOpen, frameShape, setFrameShape: (v) => { setClipping(false); setFrameShape(v); }, noCopy,
    change, changeStack, changeFrame, act, barAct, take, togglePreview, showControl, setShowControl, setAuto, startFollow, startRotate,
    pickScene, sceneLost, unsetScene, openSetupAt, sceneMenu, setSceneMenu, sceneMenuItems, moveSceneBy, saveAsScene,
    pickRow, setPickRow, choosePick, useMic, useCamera, toggleCamera,
    selected, setSelected, selItem, selSound, thumbs, chooseSource, withItem, inFrame, tallOpts, drawing, setClipping, setDrawing,
    tallCropDrawn: (it, p, q) => cropFrom(it, p, q, { aspect: tallAspect(it), frame: TALL_RATIO }), onAirIds: live ? airStack.items.filter((it) => it.on).map((it) => it.id) : [], clipping, overlay, editFrameRef, onFramePointer, onFrameKey, setGuides,
    fileOpening, setFileOpening, addOpenedFile, chooseFolder, choosePlaceholder, chooseMusic,
    spoken, toast, guests, setups, speechOpen, setSpeechOpen, openSettings: () => setSettingsOpen(true), openKeys: () => setKeysOpen(true), toMain: () => goPanel('main'),
    // Asked until there is a stream, or until the person would sooner set up the picture; never in the tools' own session.
    whereTo: isLive && !running && !whereLater && !setup?.tools && liveStreams?.count === 0
      ? { WhereToGo: liveKit.WhereToGo, platforms: liveStreams.platforms, pick: (platform) => liveControl.current?.add(platform), try: () => liveControl.current?.try(), later: () => setWhereLater(true) } : null,
    recent,
    // What is written under the broadcast, beside the picture (B133).
    comments: isLive ? <liveKit.LiveComments shell={shell} /> : null,
    // Only where the pointer is written down: a recording for another window that keeps its sources (begin, above).
    pointerRisk: into && into.into !== 'slide' ? pointerAtRisk(airStack) : null, useScreenFor, canUseScreen: (sources || []).some((x) => x.kind === 'screen'),
  };

  return (
    <AppFrame app={app} shell={shell} title={airNow ? `${t('common.live')} ${clock(liveFor)}` : trying ? t('studio.trying-nobody-see') : recording ? `${recWord} ${clock(elapsed)}` : appName} menu={appMenu} ribbon={top} status={status}>
      <style>{RECORDER_CSS}</style>
      {brief?.prompter || ownPrompter ? <style>{PROMPTER_CSS}</style> : null}
      <style>{STUDIO_CSS}</style>
      <style>{SCENE_ROOM_CSS}</style>
      <style>{MORE_CSS}</style>
      <style>{SPOKEN_CSS + STUDIO_SPOKEN_CSS}</style>
      {isLive ? <style>{liveKit.LIVE_CSS}</style> : null}
      {isLive && loaded ? createPortal(<liveKit.LiveBar shell={shell} toast={toast} program={program} media={media} fps={settings.fps} kbps={kbps} size={settings.size} makeTall={getTall} copy={live && (recording || phase === 'starting')} blocked={phase === 'countdown' || phase === 'starting'} countdown={settings.countdown} on={setup ? setup.liveOn : undefined} onChangeOn={changeLiveOn} onStreams={setLiveStreams} tryHere={!s.whereTo} bitrateFor={liveKit.liveBitrate} onSmaller={change} onPhase={barPhase} rateText={liveRateText} viewers={viewers} control={liveControl} unset={unsetOnAir} before={beforeLive.before} />, liveBarHost) : null}
      {isLive && liveOpen ? <liveKit.LiveDialog shell={shell} toast={toast} onChanged={(list) => liveControl.current?.setList(list)} onReady={(ids) => liveControl.current?.ready(ids)} onClose={() => setLiveOpen(false)} /> : null}
      <style>{FLIP_CSS}{WEB_LIST_CSS}</style>
      <style>{BEFORE_LIVE_CSS}</style>
      {beforeLive.dialog}
      <style>{GUESTS_CSS}</style>
      {guests.dialog}
      {renaming && saved ? <NameDialog title={t('common.rename')} label={t('common.name')} value={nameToChange(saved.path)} okLabel={t('common.rename')} onOk={renameSaved} onClose={() => setRenaming(false)} /> : null}
      {setups?.dialogs}
      {moreOpen && loaded ? <MorePanel s={s} onClose={() => setMoreOpen(false)} /> : null}
      <style>{TALL_FRAME_CSS}</style>
      {netCamera.dialog}
      {askWeb ? <WebPageDialog allowLoopback={Boolean(window.__rutbaLocalPages)} onClose={() => setAskWeb(false)} onAdd={({ url, refs, name }) => { setAskWeb(false); changeStack((s) => addItem(s, { kind: 'web', ref: url, refs, name, sound: false }).stack); }} /> : null}
      {settingsOpen ? (
        <StudioSettings settings={settings} setupName={setup.name} kept={!setup.clean} busy={busy} live={isLive} noCopy={noCopy} pictureKey={pictureKey} apart={!isLive && !into} title={settingsLabel.replace('…', '')} change={change} chooseFolder={chooseFolder} onClose={() => setSettingsOpen(false)} />
      ) : null}
      <OpenSetupDialog s={s} />
      {prompterAsk ? <PrompterDialog script={ownPrompter?.script || ''} onClose={() => setPrompterAsk(false)}
        onShow={(script) => { setOwnPrompter((p) => ({ title: t('studio.window.your-script'), speed: p?.speed || PROMPTER_SPEEDS.normal, script })); setPrompterAsk(false); }}
        onHide={ownPrompter ? () => { setOwnPrompter(null); setPrompterAsk(false); } : null} /> : null}
      {keysOpen ? <KeysDialog isLive={isLive} stopKey={keys?.stop || ''} onClose={() => setKeysOpen(false)} /> : null}
      {pairAsk ? <FollowPairDialog shots={pairAsk.shots} mics={mics} pairs={pairAsk.pairs} onStart={startFollowWith} onClose={() => setPairAsk(null)} /> : null}
      <KeepSessionDialog ask={keepAsk} onName={() => setKeepAsk((a) => (a ? { ...a, naming: true } : a))} onSave={keepNamed} onDrop={keepDropped} onClose={() => setKeepAsk(null)} />
      {resetAsk ? <ConfirmDialog title={t('studio.window.reset-this-session')} body={t('studio.window.clears-sources-scenes')} okLabel={t('common.reset')} onOk={resetSession} onClose={() => setResetAsk(false)} /> : null}
      {closeAsk && liveRef.current ? <ConfirmDialog title={t('studio.window.end-broadcast')} body={t('studio.window.live-closing-window')} okLabel={t('studio.window.end-broadcast-close')} onOk={async () => { closing.current = true; await endLive(); await stopRef.current?.(); shell.win.close({ force: true }); }} onClose={() => setCloseAsk(false)} /> : null}
      {closeAsk && !liveRef.current ? <ConfirmDialog title={t('studio.window.stop-recording')} body={t('studio.window.recording-running')} okLabel={t('studio.window.stop-and-close')} onOk={async () => { closing.current = true; await stopRef.current?.(); await whileStopping(() => phaseRef.current); shell.win.close({ force: true }); }} onClose={() => setCloseAsk(false)} /> : null}
      {cameraAsk ? <ConfirmDialog tone="plain" title={t('studio.window.change-camera-air')} body={t('studio.window.picture-air-changes', { name: cameraAsk.name })} okLabel={t('common.change')} onOk={() => (cameraAsk.apply ? cameraAsk.apply() : setCameraTo(cameraAsk))} onClose={() => setCameraAsk(null)} /> : null}
      {sceneAsk?.what === 'rename' ? <NameDialog title={t('common.rename')} label={t('common.name')} value={sceneAsk.sc.name} okLabel={t('common.rename')} onOk={(name) => { changeStack((st) => renameScene(st, sceneAsk.sc.key, name)); setSceneAsk(null); }} onClose={() => setSceneAsk(null)} /> : null}
      {sceneAsk?.what === 'delete' ? <ConfirmDialog title={t('studio.delete-name', { name: sceneAsk.sc.name })} body={t('studio.window.scene-goes-setup')} okLabel={t('common.delete')} onOk={() => changeStack((st) => removeScene(st, sceneAsk.sc.key))} onClose={() => setSceneAsk(null)} /> : null}

      <Content>
        {!loaded ? null : panel === 'setup' ? <SetupPanel s={s} /> : isLive ? <LivePanel s={s} /> : <RecordPanel s={s} />}
      </Content>

    </AppFrame>
  );
}
