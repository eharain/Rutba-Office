// Rutba Video: a video editor on the studio engine.
//
// The project is a studio document (docs/STUDIO.md D1): every clip a layer
// with a window on the clock, on a lane, a video's picture and sound grouped.
// The window keeps the document and its undo history, and everything it does
// to it is the engine's arithmetic (@rutba/studio/project); the stage is the
// engine's own painter at the playhead, and an export is the engine playing
// the project into a recorder with its sound. A project is saved as .rvid
// (D2) and copied to the recovery folder while it has unsaved work.
//
// Nothing here reaches the file system but through `shell`, and media only
// through the engine's transport (media.js), so a web host could give the
// same window its own.

import { RecentFiles } from '../../start-page.js';
import { RECORDINGS_FOLDER } from '../../recordings-folder.js';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Spacer, Chip, Empty, Button, Icon, Panel, Content, useToast, useCommands, useMenu, menuItems, basename, t, tn } from '@rutba/office-ui';
import { History } from '@rutba/editing/history';
import { timecode } from '@rutba/media/timeline';
import { PlayMeter, METER_CSS } from './meter.js';
import { samePath, withRenamed } from './renamed.js';
import { online, worksHere } from '../../place.js';
import { holdMade, keepBeside, keepSources, newBeside } from './online.js';
import { frontOf, whileInFront } from './front.js';
import { buildPlan, startAudioPreview, soundLayers, clipFromSoundLayer, driveVideoElements, pauseVideoElements, unsupportedReason, loadVideo, releaseVideos, frameToSourcePoint } from '@rutba/studio/host';
import {
  emptyProject, normaliseProject, addMedia, splitAt, splitAll, trimStart, trimEnd, removeClips, closeGap, copyClips,
  pasteClips, duplicateClips, unlinkClips, linkClips, addMarker, nextMarker, previousMarker, setTransition, addTitle,
  planPatches, projectMedia, projectDuration, clipById, clipsAt, sectionOf, laneOf, partnersOf, previousOnLane, setRange,
  clearRange, TITLE_PRESETS, withPartners, placeMedia, insertLane, moveLane, splitLane, brokenLocks, laneCount, speedOf, setReversed, addGraphic, replaceMedia, addSoundOnly,
  NEW_CAPTION, quickAdd,
  TRANSITIONS, isMoving, motionProps, motionValue, motionPointAt, changeAtTime, addMotionPoint, removeMotionPoint,
} from '@rutba/studio/project';
import { AUDIO_LIBRARY_KEY, PLAYABLE_ENDINGS, normaliseLibrary, addFileEntries, addRemoteEntry, removeEntry, rememberFile, entrySound, webAudioFolder } from '@rutba/studio/audio-library';
import { writeRvid, readRvid, sourceList } from '@rutba/studio/rvid';
import { placeTakes, settleTakes, takeFileName } from '@rutba/studio/recorder';
import { parseCaptions, placeCaptions, captionsOf, writeSrt, writeVtt, isCaption } from '@rutba/studio/captions';
import { pointerOf, applyAutoZoom } from '@rutba/studio/pointer';
import {
  isIntro, newIntro, recordScene, setLayout, moveScene, removeScene, addScene, updateScene, useTake, applyBrand, normaliseBrand,
  setPrompterSpeed, composeIntro, sceneSpans, sceneById, sceneAt, RECORDED, LAYOUTS,
} from '@rutba/studio/intro';
import ScenesPanel, { LAYOUT_NAMES } from './intro/scenes.js';
import { BrandDialog, BRAND_KEY } from './intro/brand.js';
import { INTRO_CSS } from './intro/css.js';
import { SpokenLines, SayDialog, VIDEO_SPOKEN_CSS } from './spoken.js';
import { placeSpokenCues, soundedTakes } from '@rutba/studio/spoken';
import { SPOKEN_CSS } from '../../spoken/voices.js';
import { useRecorderWindow } from '../../recording/open-recorder.js';
import { AppFrame, useAppMenu, useDirtyGuard, useWindowFile, askFileFree, useFileDrop } from '../../shell.js';
import { MediaLibrary, mediaKind, MEDIA_EXTENSIONS, seekTo } from './media.js';
import Timeline, { transitionName, transitionIcon } from './timeline.js';
import Stage from './stage.js';
import VideoRibbon, { TITLE_NAMES } from './ribbon.js';
import Inspector from './inspector.js';
import { ExportDialog, ExportProgress, exportProject, exportFormat, writeBesideFilm, renderStills, PRESET_TAGS } from './export.js';
import { cutsOf, docForCut, cutTargets } from './cuts.js';
import { runRenderJob, sayLine } from './render-job.js';
import { exportEnding as endingOf, exportTarget, folderOf, coverFile } from './export-steps.js';
import { NO_PICTURE } from '../../recording/has-picture.js';
import { bitrateWords, megabytes, presetDoc } from '@rutba/studio/presets';
import { CSS } from './css.js';
import { writeReversed } from './reverse.js';
import Library, { LIBRARY_CSS, LIBRARY_TABS, EFFECT_NAMES } from './library.js';
import { BOXED_KINDS, kindNames } from './layer-names.js';
import { effectWav } from '@rutba/studio/effects';
import MonitorView, { openMonitorLink } from './monitor.js';
import { STARTERS, starterByKey, buildStarter, markStandIns } from '@rutba/studio/starters';
import { STARTER_NAMES, STARTER_LINES, STARTER_ICONS, STARTER_WORDS, STARTER_MENU, standInPicture } from './starters.js';
import VideoPlayer, { playsInPlayer, lockedFilmSays } from './player.js';
import { familiesIn, loadFamilies } from './fonts.js';

/** The timeline's share of the editor's height when nothing else is chosen: the preview has the larger part. */
export const TIMELINE_SHARE = 0.36;
/** The fewest pixels the timeline keeps (its ruler and a lane) and the preview keeps (the stage and its transport bar). */
const TIMELINE_MIN = 120;
const PREVIEW_MIN = 200;

/**
 * The timeline's height in an editor `editorH` tall at `share` of it,
 * kept between its own least and what leaves the preview its least; on an
 * editor too short for both, the preview's least gives way first.
 */
export function splitHeight(editorH, share) {
  if (!(editorH > 0)) return 260;
  const most = Math.max(TIMELINE_MIN, editorH - PREVIEW_MIN);
  return Math.round(Math.max(TIMELINE_MIN, Math.min(most, editorH * share)));
}

const FPS = 30;
const AUTOSAVE_FIRST_MS = 1500;
const AUTOSAVE_EVERY_MS = 30000;
/** How long Freeze Frame holds the picture, and what of the clip's look the still keeps. */
const FREEZE_SECONDS = 2;
const FREEZE_LOOK = ['fit', 'turn', 'flipX', 'flipY', 'fx', 'fy', 'fw', 'fh', 'rot', 'opacity', 'crop', 'blend', 'insetShape'];

/** A clip drawn in a box of its own, which a drag on the stage moves: a title, a shape, a picture in picture or a still not set to fill the frame. */
export const standsInBox = (p) => p.type === 'text' || p.type === 'shape' || p.type === 'icon' || p.type === 'wordart' || BOXED_KINDS.includes(p.type) || (p.type === 'video' && Boolean(p.fw)) || (p.type === 'image' && !p.fit);

/** A clip with `change` made: a field set to undefined is taken off, so a still can stop filling the frame. */
export function withChange(p, change) {
  const next = { ...p, ...change };
  for (const [k, v] of Object.entries(change)) if (v === undefined) delete next[k];
  return next;
}

/**
 * A clip with `change` made at `time` on the project's clock. A clip that
 * moves over time takes its place, size, angle and opacity into its point at
 * that time, made there when it had none (D-2026-11-22-14: dragging it at
 * another time is how its next point is set); a still one is changed as it is.
 */
export function changedAt(p, time, change) {
  if (!isMoving(p)) return withChange(p, change);
  const next = { ...changeAtTime(p, time - p.timing.start, change) };
  for (const [k, v] of Object.entries(change)) if (v === undefined) delete next[k];
  return next;
}

/**
 * The In to Out stretch on the preview's scrub bar: the band, and an In and
 * an Out flag that drag along the bar (owner, 2026-10-16: "video start and
 * end markers"). The bar's ends sit half a thumb in from its edges.
 */
function ScrubRange({ range, duration, onBegin, onMove, docRef }) {
  const ref = React.useRef(null);
  const at = (frac) => `calc(8px + (100% - 16px) * ${Math.max(0, Math.min(1, frac))})`;
  const drag = (edge) => (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const base = docRef.current;
    const r = ref.current.getBoundingClientRect();
    let begun = false;
    const move = (ev) => {
      if (!begun) {
        begun = true;
        onBegin(edge === 'in' ? t('video.move-in') : t('video.move-out'));
      }
      const frac = (ev.clientX - r.left - 8) / Math.max(1, r.width - 16);
      onMove(edge, Math.round(Math.max(0, Math.min(1, frac)) * duration * 100) / 100, base);
    };
    const up = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };
  return (
    <span className="vd-scrub-range" ref={ref}>
      <span className="vd-scrub-band" style={{ left: at(range.in / duration), width: `calc((100% - 16px) * ${Math.max(0, (range.out - range.in) / duration)})` }} />
      <span className="vd-scrub-edge e-in" data-edge="in" style={{ left: at(range.in / duration) }} role="slider" aria-label={t('video.in-point')} aria-valuetext={timecode(range.in)} data-tip={t('video.point-time-drag', { time: timecode(range.in) })} onPointerDown={drag('in')} />
      <span className="vd-scrub-edge e-out" data-edge="out" style={{ left: at(range.out / duration) }} role="slider" aria-label={t('video.out-point')} aria-valuetext={timecode(range.out)} data-tip={t('video.out-point-time', { time: timecode(range.out) })} onPointerDown={drag('out')} />
    </span>
  );
}

/** A key for this window's recovery copy. */
const newCopyKey = () => `v${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;

/**
 * Video's two modes (owner, 2026-10-20): a video or a sound file opened in
 * Video plays in the player; Edit Video, a new video, a .rvid project, a
 * picture, a recording or an introduction open the editor. Once in the
 * editor the window stays there.
 */
export default function VideoTool({ app, shell, boot }) {
  const [playing, setPlaying] = useState(() => (boot?.file && playsInPlayer(boot.file) && !new URLSearchParams(location.search).has('edit') ? boot.file : null));
  const [editBoot, setEditBoot] = useState(boot);
  // A window that shows another Video window's preview, on a second screen.
  const [monitorKey] = useState(() => new URLSearchParams(location.search).get('monitor'));
  if (monitorKey) return <MonitorView app={app} shell={shell} monitorKey={monitorKey} />;
  if (playing) {
    return <VideoPlayer app={app} shell={shell} file={playing} onEdit={(file) => { setEditBoot({ ...boot, file }); setPlaying(null); }} />;
  }
  return <VideoEditor app={app} shell={shell} boot={editBoot} />;
}

function VideoEditor({ app, shell, boot }) {
  const toast = useToast();
  const media = useMemo(() => new MediaLibrary(), []);
  const [doc, setDoc] = useState(() => emptyProject());
  const docRef = useRef(doc);
  docRef.current = doc;
  const history = useRef(new History({ limit: 200 }));
  const [, setHistoryTick] = useState(0);
  const [selected, setSelected] = useState([]);
  const [time, setTime] = useState(0);
  const timeRef = useRef(0);
  timeRef.current = time;
  const [playing, setPlaying] = useState(false);
  const [path, setPath] = useState(null);
  const [dirty, setDirty] = useState(false);
  const [tab, setTab] = useState('home');
  const [pps, setPps] = useState(60);
  const [follow, setFollow] = useState(true);
  // The preview shown as the tall 9:16 version Export makes (S5): the project laid out again, itself unchanged.
  const [tallView, setTallView] = useState(false);
  const [mediaVersion, setMediaVersion] = useState(0);
  const [paintTick, setPaintTick] = useState(0);
  const [missing, setMissing] = useState(() => new Set());
  const [busy, setBusy] = useState(null);
  const [exportOpen, setExportOpen] = useState(false);
  const [recordOpen, setRecordOpen] = useState(false);
  // Text to speech (D-2026-11-16-01): open at the playhead it was asked at.
  const [sayAt, setSayAt] = useState(null);
  const [exporting, setExporting] = useState(null);
  // How the last export ended: { code, step, reason, exit } (export-steps.js).
  const [exportEnding, setExportEnding] = useState(null);
  // The last export's measure, on the editor for the checks: its time, speed and encoder.
  const [lastExport, setLastExport] = useState(null);
  // The encoders are asked once, early, so the Export box knows its format when it opens.
  useEffect(() => { exportFormat(); }, []);
  // The destination last exported for, offered first next time.
  const [lastPreset, setLastPreset] = useState('project');
  useEffect(() => { shell.store.get({ key: 'video.exportPreset', fallback: 'project' }).then((v) => setLastPreset(v || 'project')).catch(() => {}); }, [shell]);
  // How a project's own layout is made again for another shape (an introduction's scenes).
  const relayoutRef = useRef(null);
  const [transitionSeconds, setTransitionSeconds] = useState(1);
  // The timeline's share of the editor's height, the preview having the rest:
  // kept on this computer, and the same share whatever the window's size.
  const [timelineShare, setTimelineShare] = useState(TIMELINE_SHARE);
  const [editorH, setEditorH] = useState(0);
  useEffect(() => { shell.store.get({ key: 'video.timelineShare', fallback: null }).then((v) => { if (Number.isFinite(v) && v > 0 && v < 1) setTimelineShare(v); }).catch(() => {}); }, [shell]);
  // The panels beside the preview, each shown or folded to a rail, and the library's tab: kept on this computer.
  const [panels, setPanels] = useState({ library: true, properties: true, tab: 'media' });
  useEffect(() => { shell.store.get({ key: 'video.panels', fallback: null }).then((v) => { if (v && typeof v === 'object') setPanels((p) => ({ ...p, library: v.library !== false, properties: v.properties !== false, tab: LIBRARY_TABS.includes(v.tab) ? v.tab : p.tab })); }).catch(() => {}); }, [shell]);
  const setPanel = useCallback((change) => setPanels((p) => {
    const next = { ...p, ...change };
    shell.store.set({ key: 'video.panels', value: next }).catch(() => {});
    return next;
  }), [shell]);
  // The editor measured whenever it is drawn or resized, however late it first appears.
  const editorWatch = useRef(null);
  const editorRef = useCallback((el) => {
    editorWatch.current?.disconnect();
    editorWatch.current = null;
    if (!el) return;
    const measure = () => setEditorH(el.clientHeight);
    measure();
    if (typeof ResizeObserver === 'function') {
      editorWatch.current = new ResizeObserver(measure);
      editorWatch.current.observe(el);
    }
  }, []);
  const timelineH = splitHeight(editorH, timelineShare);
  const clipboard = useRef(null);
  const canvasRef = useRef(null);
  const copyKey = useRef(newCopyKey());
  const exportAbort = useRef(null);
  const appMenuOpen = useRef(null);
  const appMenuNewIntro = useRef(null);
  const appMenu = useAppMenu({
    shell,
    appKey: 'video',
    onNew: () => shell.win.create({ app: 'video' }),
    onOpen: () => appMenuOpen.current?.(),
    newItems: [
      { label: t('video.new-introduction'), icon: 'scenes', run: () => appMenuNewIntro.current?.() },
      // The starters, from any window: in one with work in it, each opens a window of its own.
      ...STARTERS.map((s) => ({ label: STARTER_MENU()[s.key], icon: STARTER_ICONS[s.key], run: () => startStarterRef.current?.(s.key) })),
    ],
  });
  // An introduction: the scene picked, the scene being recorded, the brand kit.
  const [sceneId, setSceneId] = useState(null);
  const [sceneRecord, setSceneRecord] = useState(null);
  const [brandOpen, setBrandOpen] = useState(false);
  const [brand, setBrand] = useState(() => normaliseBrand(null));
  useEffect(() => { shell.store.get({ key: BRAND_KEY, fallback: null }).then((b) => setBrand(normaliseBrand(b))).catch(() => {}); }, [shell]);

  // Every decoder ready and every thumbnail made repaints what shows it; only
  // a decoder or a picture ready rebuilds the plan, and only a sound decoded
  // while the preview plays restarts it, so that the sound is heard. A seek
  // landing ('frame') is a repaint alone: rebuilding the plan for it
  // restarted a playing preview, whose restart sought again, without end.
  useEffect(() => media.onChange((kind) => {
    if (kind === 'media') setMediaVersion((v) => v + 1);
    setPaintTick((v) => v + 1);
    if (kind === 'sound' && playback.current) restartRef.current?.(timeRef.current);
  }), [media]);
  useEffect(() => () => media.dispose(), [media]);

  // The faces the titles and captions name, loaded so the canvas draws them,
  // and the plan made again when they are, so captions wrap in them (S37).
  const familiesKey = useMemo(() => familiesIn(doc).join('\n'), [doc]);
  useEffect(() => {
    if (!familiesKey) return undefined;
    let live = true;
    loadFamilies(familiesKey.split('\n')).then((loaded) => {
      if (!live || !loaded.length) return;
      setMediaVersion((v) => v + 1);
      setPaintTick((v) => v + 1);
    });
    return () => { live = false; };
  }, [familiesKey]);

  /* ── the document, its history, its plan ───────────────────────────── */

  const duration = useMemo(() => projectDuration(doc), [doc]);

  const planCanvas = useMemo(() => document.createElement('canvas'), []);
  const tallShown = tallView && doc.options.aspect !== 'vertical';
  const plan = useMemo(() => {
    const videos = Object.fromEntries(media.videos);
    const assets = Object.fromEntries(media.images);
    const shown = tallShown ? presetDoc(doc, 'vertical', { relayout: relayoutRef.current }) : doc;
    return buildPlan({ canvas: planCanvas, images: [], options: shown.options, layerPatches: planPatches(shown), videos, assets });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [doc, mediaVersion, tallShown]);
  const planRef = useRef(plan);
  planRef.current = plan;

  /** Record the document as it is now, then change it: one undo step (a `group` merges a run of the same change). */
  const edit = useCallback((label, fn, group = null, { lanes = false } = {}) => {
    const before = docRef.current;
    const next = fn(before);
    if (!next || next === before) return false;
    // A locked track's clips stay as they are, whatever the command.
    if (brokenLocks(before, next, { lanesMoved: lanes }).length) {
      toast(t('video.would-change-clip'), { ms: 5000 });
      return false;
    }
    history.current.record({ state: before, label, group, meta: selectedRef.current });
    docRef.current = next;
    setDoc(next);
    setDirty(true);
    setHistoryTick((n) => n + 1);
    return true;
  }, [toast]);
  const selectedRef = useRef(selected);
  selectedRef.current = selected;

  // A drag records once as it starts and writes as it moves.
  const beginLive = useCallback((label) => {
    history.current.record({ state: docRef.current, label, meta: selectedRef.current });
    setHistoryTick((n) => n + 1);
  }, []);
  const live = useCallback((next) => {
    docRef.current = next;
    setDoc(next);
    setDirty(true);
  }, []);
  /** Whether a clip is on a locked track: the stage does not pick it. */
  const laneLocked = useCallback((id) => {
    const d = docRef.current;
    const p = d.patches.find((x) => x.id === id);
    return Boolean(p && (d.lanes?.[sectionOf(p)] || {})[laneOf(p)]?.locked);
  }, []);

  const undo = useCallback(() => {
    const step = history.current.undo(docRef.current, selectedRef.current);
    if (!step) return;
    setDoc(step.state);
    setSelected((step.meta || []).filter((id) => clipById(step.state, id)));
    setDirty(true);
    setHistoryTick((n) => n + 1);
  }, []);
  const redo = useCallback(() => {
    const step = history.current.redo(docRef.current, selectedRef.current);
    if (!step) return;
    setDoc(step.state);
    setSelected((step.meta || []).filter((id) => clipById(step.state, id)));
    setDirty(true);
    setHistoryTick((n) => n + 1);
  }, []);

  /* ── the playhead and playback ─────────────────────────────────────── */

  const playback = useRef(null);
  const playStarts = useRef(0);
  // The preview on another screen: the link to its window, and when this preview started playing, on the wall clock.
  const monitor = useRef(null);
  const playWall = useRef(null);
  const [monitorOpen, setMonitorOpen] = useState(false);

  const seek = useCallback((t0) => {
    const next = Math.max(0, Math.min(Math.max(duration, 0), Number(t0) || 0));
    timeRef.current = next;
    setTime(next);
    if (playback.current) restartRef.current?.(next);
  }, [duration]);

  const audioClips = useCallback((p) => {
    const clips = [];
    for (const layer of soundLayers(p)) {
      const buffer = media.sounds.get(layer.url);
      if (buffer) clips.push(clipFromSoundLayer(layer, buffer, p, { volume: 1, fadeIn: 0, fadeOut: 0 }));
    }
    return clips.length ? { clips } : null;
  }, [media]);

  const stop = useCallback(() => {
    const pb = playback.current;
    if (!pb) return;
    playback.current = null;
    cancelAnimationFrame(pb.raf);
    clearInterval(pb.timer);
    pb.audio?.stop();
    pauseVideoElements(planRef.current);
    playWall.current = null;
    monitor.current?.stop(timeRef.current);
    setPlaying(false);
    setPaintTick((n) => n + 1);
  }, []);

  /** Play forward at `rate` (1, 2, 4), or backward (a negative rate, by stepping, without sound). */
  const play = useCallback((rate = 1) => {
    stop();
    const p = planRef.current;
    let from = timeRef.current;
    if (rate > 0 && from >= projectDuration(docRef.current) - 0.02) from = 0;
    const pb = { rate, from, t0: performance.now(), raf: 0, timer: 0, audio: null };
    playback.current = pb;
    setPlaying(true);
    if (rate === 1) pb.audio = startAudioPreview(audioClips(p), p, from);
    // The other screen plays on its own clock from the same moment; shuttling, it follows the playhead.
    if (rate === 1) {
      playWall.current = { from, wall: Date.now() };
      monitor.current?.play(from, playWall.current.wall);
    }
    // Counted for the window checks: a preview left alone starts once.
    playStarts.current += 1;
    const end = projectDuration(docRef.current);
    const tick = () => {
      if (playback.current !== pb) return;
      const now = pb.from + ((performance.now() - pb.t0) / 1000) * pb.rate;
      if (now >= end || now <= 0) {
        const at = Math.max(0, Math.min(end, now));
        stop();
        timeRef.current = at;
        setTime(at);
        return;
      }
      if (pb.rate === 1) driveVideoElements(planRef.current, now);
      timeRef.current = now;
      setTime(now);
    };
    // A timer rather than animation frames: the clock is the wall's, so a
    // window that is not being drawn (behind another, or off the desktop)
    // still plays on to the end instead of stopping where it was. Faster
    // than real time and backwards, the decoder is sought frame by frame.
    pb.timer = setInterval(tick, rate === 1 ? 1000 / 60 : 1000 / FPS);
  }, [stop, audioClips]);

  const restartRef = useRef(null);
  restartRef.current = (at) => {
    const pb = playback.current;
    if (!pb) return;
    const rate = pb.rate;
    timeRef.current = at;
    play(rate);
  };

  const toggle = useCallback(() => (playback.current ? stop() : play(1)), [play, stop]);

  // J, K and L: back, stop, forward, each press of J or L faster.
  const shuttle = useCallback((dir) => {
    const pb = playback.current;
    if (dir === 0) return stop();
    const rate = pb && Math.sign(pb.rate) === dir ? Math.min(8, Math.abs(pb.rate) * 2) * dir : dir;
    play(rate);
    return undefined;
  }, [play, stop]);

  const stepFrames = useCallback((n) => {
    stop();
    seek(Math.round((timeRef.current + n / FPS) * FPS) / FPS);
  }, [stop, seek]);

  useEffect(() => () => stop(), [stop]);

  // A project changed under a playing preview plays on from where it is. The
  // project, not the plan: the plan is also rebuilt when a decoder comes
  // ready, which the playing preview picks up from planRef without starting
  // its sound again.
  useEffect(() => {
    if (playback.current) restartRef.current?.(timeRef.current);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [doc]);

  /* ── opening, adding, saving ───────────────────────────────────────── */

  /** The timeline zoomed so a project of `length` seconds fills it, with a little room after. */
  const fitTo = useCallback((length) => {
    const w = (document.querySelector('.vd-tl-scroll')?.clientWidth || 900) - 140;
    setPps(Math.max(4, Math.min(600, w / Math.max(1, length * 1.12))));
  }, []);

  /**
   * Put files on the timeline, one after another: `where` is 'end' (after
   * the clips on the picked clip's picture track, V1 when none is picked),
   * 'layer' (a new track from the playhead) or 'insert' (at the playhead on
   * the picked track, what follows moved on), as placeMedia does it.
   */
  const addFiles = useCallback(async (files, { initial = false, where = 'end' } = {}) => {
    const list = files.filter((f) => mediaKind(f) && mediaKind(f) !== 'project');
    if (!list.length) return;
    setBusy(tn(list.length, 'video.adding-count-file'));
    const added = [];
    const failed = [];
    for (const file of list) {
      try {
        const stat = await shell.fs.stat({ path: file }).catch(() => null);
        // A locked film plays, but is not edited or exported (owner, 13 Nov).
        if (stat?.locked && lockedFilmSays) {
          toast(await lockedFilmSays(basename(file)), { tone: 'bad', ms: 8000 });
          continue;
        }
        const info = await media.describe(file, { name: basename(file), size: stat?.size ?? null });
        added.push(info);
      } catch {
        failed.push(basename(file));
      }
    }
    setBusy(null);
    if (added.length) {
      const wasEmpty = !docRef.current.patches.some((p) => p.timing);
      const place = (d) => {
        const picked = selectedRef.current.map((id) => clipById(d, id)).find((p) => p && sectionOf(p) === 'v');
        const { doc: out, ids } = placeMedia(d, added, { where, lane: picked ? laneOf(picked) : 0, at: timeRef.current });
        setSelected(ids.slice(0, 1));
        return out;
      };
      if (initial) {
        // A file opened in Video from outside is a project of one clip that
        // nobody has changed yet: nothing to save until it is edited.
        const next = place(docRef.current);
        docRef.current = next;
        setDoc(next);
      } else {
        edit(tn(added.length, 'video.add-count-clip'), place);
      }
      if (wasEmpty) requestAnimationFrame(() => fitTo(projectDuration(docRef.current)));
    }
    if (failed.length) {
      toast(t('video.names-could-not', { names: failed.join(', ') }), { tone: 'bad', ms: 7000 });
    }
  }, [shell, media, edit, toast]);

  /** A caption file (.srt or .vtt) onto the caption track: its cues as captions, replacing any there. */
  const importCaptions = useCallback(async (given = null) => {
    let file = given;
    if (!file) {
      const picked = await shell.dialog.open({
        title: t('video.import-captions'),
        filters: [{ name: t('video.captions-srt-vtt'), extensions: ['srt', 'vtt'] }, { name: t('common.all-files'), extensions: ['*'] }],
        multiple: false,
      });
      file = picked?.[0] || null;
    }
    if (!file) return;
    try {
      const { bytes } = await shell.fs.read({ path: file });
      const { cues } = parseCaptions(new TextDecoder('utf-8').decode(bytes), file);
      if (!cues.length) {
        toast(t('video.name-holds-no', { name: basename(file) }), { tone: 'bad', ms: 6000 });
        return;
      }
      let ids = [];
      edit(t('video.import-captions'), (d) => { const r = placeCaptions(d, cues, { aspect: d.options.aspect }); ids = r.ids; return r.doc; });
      setSelected(ids.slice(0, 1));
      toast(tn(cues.length, 'video.count-caption-name', { name: basename(file) }), { tone: 'good', ms: 5000 });
    } catch (err) {
      toast(t('common.name-could-not', { name: basename(file), reason: err.message }), { tone: 'bad', ms: 8000 });
    }
  }, [shell, edit, toast]);

  /** The caption track written as a SubRip or a WebVTT file, by the name chosen. */
  const exportCaptions = useCallback(async () => {
    const cues = captionsOf(docRef.current);
    if (!cues.length) return;
    const base = (path ? basename(path) : t('video.untitled-video')).replace(/\.[^.]+$/, '');
    const target = await shell.dialog.save({
      title: t('video.export-captions'),
      defaultPath: `${base}.srt`,
      filters: [{ name: t('video.sub-rip-captions'), extensions: ['srt'] }, { name: t('video.web-vtt-captions'), extensions: ['vtt'] }],
    });
    if (!target) return;
    const vtt = /\.vtt$/i.test(target);
    const file = /\.(srt|vtt)$/i.test(target) ? target : `${target}.srt`;
    try {
      await shell.fs.write({ path: file, bytes: new TextEncoder().encode(vtt ? writeVtt(cues) : writeSrt(cues)) });
      toast(tn(cues.length, 'video.count-caption-written', { name: basename(file) }), { tone: 'good', ms: 5000 });
    } catch (err) {
      toast(t('video.captions-could-not', { reason: err.message }), { tone: 'bad', ms: 8000 });
    }
  }, [shell, path, toast]);

  // A file this window holds was renamed in Office: it goes by its new name here too, in every undo step as well (B218).
  const fileMoved = useCallback(({ from, to }) => {
    media.renamed(from, to);
    const next = withRenamed(docRef.current, from, to);
    for (const step of [...history.current.past, ...history.current.future]) step.state = withRenamed(step.state, from, to);
    clipboard.current = withRenamed(clipboard.current, from, to);
    setPath((p) => (samePath(p, from) ? to : p));
    if (next === docRef.current) return;
    docRef.current = next;
    setDoc(next);
    setDirty(true); // the project on disk still says the old name
  }, [media]);
  useEffect(() => shell.on('recent:renamed', fileMoved), [shell, fileMoved]);

  /** Read a .rvid and make it this window's project. */
  const openProject = useCallback(async (file, { bytes = null, recovered = null } = {}) => {
    stop();
    setBusy(t('video.opening-the-project'));
    try {
      const raw = bytes || (await shell.fs.read({ path: file })).bytes;
      const read = await readRvid(raw, {
        projectPath: recovered ? recovered.path : file,
        exists: async (p) => Boolean(await shell.fs.exists({ path: p }).catch(() => false)),
      });
      const next = normaliseProject(read.doc);
      if (isIntro(next)) { setSceneId(next.intro.scenes[0]?.id || null); setTab('intro'); }
      history.current.clear();
      setDoc(next);
      docRef.current = next;
      setSelected([]);
      seek(0);
      setPath(recovered ? recovered.path : file);
      setDirty(Boolean(recovered) || read.moved.length > 0);
      const gone = new Set(read.missing);
      const failures = await media.loadProject(projectMedia(next));
      for (const f of failures) gone.add(f.url);
      setMissing(gone);
      let shown = next;
      if (next.recording?.unfinished) {
        const lengths = {};
        for (const p of next.patches) if (p.take && p.type === 'video' && media.videos.get(p.url)?.duration) lengths[p.url] = media.videos.get(p.url).duration;
        for (const p of next.patches) if (p.take && p.type === 'sound' && !lengths[p.url] && media.sounds.get(p.url)?.duration) lengths[p.url] = media.sounds.get(p.url).duration;
        shown = settleTakes(next, lengths);
        docRef.current = shown;
        setDoc(shown);
      }
      requestAnimationFrame(() => fitTo(projectDuration(shown)));
      if (!recovered) shell.app.addRecent({ path: file, app: 'video' }).catch(() => {});
      if (read.moved.length) toast(tn(read.moved.length, 'video.count-file-moved'), { ms: 6000 });
      if (gone.size) toast(tn(gone.size, 'video.count-file-project'), { tone: 'bad', ms: 8000 });
    } catch (err) {
      toast(t('common.name-could-not', { name: basename(file || ''), reason: err.message }), { tone: 'bad', ms: 8000 });
    } finally {
      setBusy(null);
    }
  }, [shell, media, toast, stop, seek]);

  const openFiles = useCallback(async () => {
    const files = await shell.dialog.open({
      title: t('common.open'),
      filters: [
        { name: t('video.video-projects-media'), extensions: ['rvid', ...MEDIA_EXTENSIONS, 'srt', 'vtt'] },
        { name: t('common.all-files'), extensions: ['*'] },
      ],
      multiple: true,
    });
    if (!files?.length) return;
    const project = files.find((f) => mediaKind(f) === 'project');
    if (project) {
      if (doc.patches.length || dirty) shell.win.create({ app: 'video', file: project });
      else openProject(project);
      return;
    }
    const captions = files.find((f) => /\.(srt|vtt)$/i.test(f));
    if (captions) importCaptions(captions);
    addFiles(files);
  }, [shell, doc, dirty, openProject, addFiles, importCaptions]);
  appMenuOpen.current = openFiles;

  const insertMedia = useCallback(async (where = 'end') => {
    const files = await shell.dialog.open({
      title: t('video.add-media'),
      filters: [
        { name: t('video.video-sound-pictures'), extensions: MEDIA_EXTENSIONS },
        { name: t('common.all-files'), extensions: ['*'] },
      ],
      multiple: true,
    });
    if (files?.length) addFiles(files, { where: typeof where === 'string' ? where : 'end' });
  }, [shell, addFiles]);

  // Where what Video makes from a clip goes: beside a saved project, in a
  // folder of its own; else where recordings go.
  const madeFolder = useCallback(async () => {
    const paths = await shell.app.paths().catch(() => null);
    const sep = paths?.separator || '\\';
    return path ? `${path.slice(0, Math.max(path.lastIndexOf('\\'), path.lastIndexOf('/')))}${sep}${t('video.made-in-video')}` : `${paths?.videos || ''}${sep}${RECORDINGS_FOLDER}`;
  }, [shell, path]);

  // Where sound fetched from the web goes: one library folder for every
  // project, as the library itself is, not beside whichever project was open.
  const audioFolder = useCallback(async () => webAudioFolder(await shell.app.paths().catch(() => null), RECORDINGS_FOLDER), [shell]);

  // Freeze Frame: the clip's picture at the playhead, as a PNG at the
  // source's own size, held for two seconds; the clip goes on after it.
  const freezeFrame = useCallback(async (clip) => {
    if (!clip || clip.type !== 'video') return;
    const at = timeRef.current;
    const source = Math.max(0, (clip.offset || 0) + (at - clip.timing.start) * speedOf(clip));
    setBusy(t('video.taking-the-frame'));
    let entry = null;
    try {
      entry = await loadVideo(clip.url);
      const el = entry.el;
      await seekTo(el, Math.min(source, Math.max(0, (el.duration || source) - 0.04)));
      const c = document.createElement('canvas');
      c.width = el.videoWidth || entry.width || 1280;
      c.height = el.videoHeight || entry.height || 720;
      c.getContext('2d').drawImage(el, 0, 0, c.width, c.height);
      const blob = await new Promise((resolve) => c.toBlob(resolve, 'image/png'));
      if (!blob) throw new Error(t('video.frame-could-not'));
      const bytes = new Uint8Array(await blob.arrayBuffer());
      const name = takeFileName(t('common.frame'), new Date(), 'png');
      let file;
      if (online) file = holdMade(name, bytes, 'image/png');
      else {
        ({ path: file } = await shell.capture.take({ dir: await madeFolder(), name }));
        await shell.fs.write({ path: file, bytes });
      }
      const info = await media.describe(file, { name: basename(file), size: bytes.length });
      setBusy(null);
      const look = {};
      for (const k of FREEZE_LOOK) if (clip[k] !== undefined) look[k] = clip[k];
      let ids = [];
      edit(t('video.freeze-frame'), (d) => {
        const held = { ...d, settings: { ...d.settings, stillSeconds: FREEZE_SECONDS } };
        const r = placeMedia(held, [info], { where: 'insert', lane: laneOf(clip), at });
        ids = r.ids;
        return { ...r.doc, settings: d.settings, patches: r.doc.patches.map((p) => (ids.includes(p.id) ? { ...p, ...look } : p)) };
      });
      setSelected(ids.slice(0, 1));
    } catch (err) {
      setBusy(null);
      toast(t('video.frame-could-not-taken', { reason: err?.message || String(err) }), { tone: 'bad', ms: 7000 });
    } finally {
      if (entry) releaseVideos([entry]);
    }
  }, [shell, media, madeFolder, edit, toast]);

  // Reverse: the clip and its own sound from a copy written backward, made
  // once; reversed again, back to the source with no copy needed.
  const reverseClip = useCallback(async (clip) => {
    if (!clip || clip.type !== 'video') return;
    if (clip.reversed) { edit(t('video.reverse'), (d) => setReversed(d, clip.id)); return; }
    const name = basename(clip.url).replace(/\.[^.]+$/, '');
    setBusy(t('video.reversing-name', { name }));
    const front = frontOf({
      onHidden: () => setBusy(t('video.export.tab-hidden-waiting')),
      onFront: () => setBusy(t('video.reversing-name', { name })),
    });
    try {
      let file = `/hold/${t('video.name-reversed', { name })}.mp4`;
      if (!online) {
        const dir = await madeFolder();
        const sep = dir.includes('/') && !dir.includes('\\') ? '/' : '\\';
        file = `${dir}${sep}${t('video.name-reversed', { name })}.mp4`;
        for (let n = 2; await shell.fs.exists({ path: file }).catch(() => false); n++) file = `${dir}${sep}${t('video.name-reversed', { name })} (${n}).mp4`;
      }
      const out = await whileInFront(front, null, () => writeReversed(clip, media, shell, file, {
        front,
        onProgress: (p) => setBusy(t('video.reversing-name-percent', { name, percent: Math.round((Number(p) || 0) * 100) })),
      }));
      file = out.path;
      const info = await media.describe(file, { name: basename(file), size: out.size });
      edit(t('video.reverse'), (d) => setReversed(d, clip.id, info));
    } catch (err) {
      toast(t('video.clip-could-not', { reason: err?.message || String(err) }), { tone: 'bad', ms: 8000 });
    } finally {
      front?.close();
      setBusy(null);
    }
  }, [shell, media, madeFolder, edit, toast]);

  // The preview on another screen: a window of its own, sent the project and the playhead.
  const toggleMonitor = useCallback(async () => {
    if (monitor.current) {
      monitor.current.close();
      monitor.current = null;
      setMonitorOpen(false);
      return;
    }
    const key = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
    monitor.current = openMonitorLink(key, () => ({ doc: docRef.current, time: timeRef.current, playing: playWall.current }), () => {
      monitor.current?.close();
      monitor.current = null;
      setMonitorOpen(false);
    });
    setMonitorOpen(true);
    await shell.win.create({ app: 'video', query: { monitor: key } }).catch((err) => {
      monitor.current?.close();
      monitor.current = null;
      setMonitorOpen(false);
      toast(err?.message || String(err), { tone: 'bad', ms: 6000 });
    });
  }, [shell, toast]);
  useEffect(() => () => monitor.current?.close(), []);
  useEffect(() => { monitor.current?.doc(doc); }, [doc]);
  useEffect(() => { if (!playWall.current) monitor.current?.time(time); }, [time]);

  // A starter: its stand-in pictures drawn once into a folder of their own,
  // and the project laid out on them. In a window with work in it, a new
  // window opens on the starter instead.
  const startStarterRef = useRef(null);
  const startStarter = useCallback(async (key) => {
    const def = starterByKey(key);
    if (!def) return;
    if (docRef.current.patches.some((p) => p.timing) || dirty) {
      shell.win.create({ app: 'video', query: { starter: key } }).catch(() => {});
      return;
    }
    setBusy(t('video.setting-out-starter'));
    try {
      const dir = online ? '' : await madeFolder();
      const sep = dir.includes('/') && !dir.includes('\\') ? '/' : '\\';
      const folder =`${dir}${sep}${STARTER_NAMES()[key] || key}`;
      if (!online) await shell.fs.mkdirp({ path: folder });
      const [w, h] = def.aspect === 'vertical' ? [1080, 1920] : [1920, 1080];
      const pictures = [];
      for (let i = 0; i < def.pictures; i++) {
        const name = `${t('video.picture-n', { n: i + 1 })}.png`;
        const file = online ? holdMade(name, await standInPicture(i, w, h), 'image/png') : `${folder}${sep}${name}`;
        if (!online && !(await shell.fs.exists({ path: file }).catch(() => false))) await shell.fs.write({ path: file, bytes: await standInPicture(i, w, h) });
        pictures.push(await media.describe(file, { name: basename(file) }));
      }
      const next = markStandIns(buildStarter(key, pictures, STARTER_WORDS(key)), pictures.map((p) => p.url));
      edit(STARTER_NAMES()[key] || key, () => next);
      setSelected([]);
      requestAnimationFrame(() => fitTo(projectDuration(next)));
      toast(t('video.pick-picture-press'), { ms: 7000 });
    } catch (err) {
      toast(t('video.starter-could-not', { reason: err?.message || String(err) }), { tone: 'bad', ms: 7000 });
    } finally {
      setBusy(null);
    }
  }, [shell, media, madeFolder, edit, dirty, toast]);
  startStarterRef.current = startStarter;

  // Replace Media: another file of the same kind where the picked clip is, in its place and for its time.
  const replaceClip = useCallback(async (clip) => {
    if (!clip || !['video', 'image'].includes(clip.type)) return;
    const files = await shell.dialog.open({
      title: t('video.replace-media'),
      filters: [
        clip.type === 'image'
          ? { name: t('common.pictures'), extensions: MEDIA_EXTENSIONS.filter((x) => mediaKind(`a.${x}`) === 'image') }
          : { name: t('common.videos'), extensions: MEDIA_EXTENSIONS.filter((x) => mediaKind(`a.${x}`) === 'video') },
      ],
      multiple: false,
    });
    const file = files?.[0];
    if (!file) return;
    try {
      const stat = await shell.fs.stat({ path: file }).catch(() => null);
      if (stat?.locked && lockedFilmSays) {
        toast(await lockedFilmSays(basename(file)), { tone: 'bad', ms: 8000 });
        return;
      }
      const info = await media.describe(file, { name: basename(file), size: stat?.size ?? null });
      edit(t('video.replace-media'), (d) => replaceMedia(d, clip.id, info));
    } catch {
      toast(t('video.names-could-not', { names: basename(file) }), { tone: 'bad', ms: 7000 });
    }
  }, [shell, media, edit, toast]);

  // The library's shapes and icons at the playhead, and its sound effects, written once beside the project.
  const addGraphicHere = useCallback((patch) => {
    let ids = [];
    const label = patch.type === 'icon' ? t('video.add-icon') : patch.type === 'wordart' ? t('video.add-word-art') : patch.type === 'shape' ? t('video.add-shape') : t('video.add-name', { name: kindNames()[patch.type] || '' }).trim();
    edit(label, (d) => {
      const r = addGraphic(d, patch, { at: timeRef.current });
      ids = r.ids;
      return r.doc;
    });
    setSelected(ids.slice(0, 1));
    // A QR code is added with nothing to scan: the properties open and the box its address is typed in takes the caret.
    if (patch.type === 'qr' && !patch.data && ids[0]) {
      awaitsAddress.current = { id: ids[0], waited: 0 };
      setPanel({ properties: true });
    }
  }, [edit, setPanel]);
  const awaitsAddress = useRef(null);
  // The log of what was done in a recording, copied or saved as text (S31).
  const textOut = useMemo(() => ({
    copy: async (text) => {
      try {
        await shell.clipboard.writeText({ text });
        toast(t('video.copied'), { ms: 2500 });
      } catch (err) {
        toast(err?.message || String(err), { tone: 'bad', ms: 6000 });
      }
    },
    save: async (text, name) => {
      const target = await shell.dialog.save({ title: t('video.save-as-text'), defaultPath: name, filters: [{ name: t('common.text'), extensions: ['txt'] }] }).catch(() => null);
      if (!target) return;
      const file = /\.txt$/i.test(target) ? target : `${target}.txt`;
      try {
        await shell.fs.write({ path: file, bytes: new TextEncoder().encode(`${text}\n`) });
        toast(t('common.saved-name', { name: basename(file) }), { tone: 'good', ms: 5000 });
      } catch (err) {
        toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
      }
    },
  }), [shell, toast]);
  // Which point of a picture's source is drawn at a point of the frame (fractions), the picture as it is without its zoom: what "Zoom to this" aims at (S41).
  const pointOnPicture = useCallback((pictureId, fx, fy) => {
    const p = planRef.current;
    const layer = p?.layers.find((l) => l.id === pictureId);
    if (!layer) return null;
    const at = frameToSourcePoint(p, { ...layer, keys: null }, layer.timing?.start ?? 0, fx * p.W, fy * p.H);
    return at ? { ...at, aspect: p.W / p.H } : null;
  }, []);
  // A logo or other picture the person picks: its path, or null.
  const pickPicture = useCallback(async () => {
    const picked = await shell.dialog.open({ title: t('video.choose-the-logo'), filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'webp', 'svg', 'gif'] }], multiple: false }).catch(() => null);
    return picked?.[0] || null;
  }, [shell]);
  // The caption layer and the quick adds of the social app's video tool (S17): the words are the person's to type.
  const addQuick = useCallback(async (kind) => {
    if (kind === 'caption') { addGraphicHere({ ...NEW_CAPTION, text: t('video.type-paste-words') }); return; }
    if (kind === 'logo') {
      const url = brand.logo?.url || doc.intro?.brand?.logo?.url || await pickPicture();
      if (url) addGraphicHere(quickAdd('logo', { logo: url }));
      return;
    }
    const patch = quickAdd(kind, { text: kind === 'pill' ? t('video.new') : kind === 'footer' ? t('video.your-web-address') : '' });
    if (patch) addGraphicHere(patch);
  }, [addGraphicHere, brand, doc.intro, pickPicture]);
  useEffect(() => {
    const want = awaitsAddress.current;
    if (!want) return;
    const box = selected[0] === want.id ? document.querySelector('.vd-qr-data') : null;
    if (box) box.focus();
    // Found, or not there after the renders that follow the adding: it is not waited for any longer.
    want.waited += 1;
    if (box || want.waited > 4) awaitsAddress.current = null;
  });
  const addEffect = useCallback(async (key) => {
    try {
      if (online) {
        // Held once a project: the same effect again is the same file.
        const name = `${EFFECT_NAMES()[key] || key}.wav`;
        const had = sourceList(docRef.current).find((s) => basename(s.url) === name && media.sounds.get(s.url));
        await addFiles([had?.url || holdMade(name, effectWav(key), 'audio/wav')], { where: 'insert' });
        return;
      }
      const dir = await madeFolder();
      const sep = dir.includes('/') && !dir.includes('\\') ? '/' : '\\';
      const file =`${dir}${sep}${EFFECT_NAMES()[key] || key}.wav`;
      if (!(await shell.fs.exists({ path: file }).catch(() => false))) {
        await shell.fs.mkdirp({ path: dir });
        await shell.fs.write({ path: file, bytes: effectWav(key) });
      }
      await addFiles([file], { where: 'insert' });
    } catch (err) {
      toast(t('video.sound-could-not', { reason: err?.message || String(err) }), { tone: 'bad', ms: 7000 });
    }
  }, [shell, media, madeFolder, addFiles, toast]);

  // The audio library (D-2026-11-22-10): a list of sound and video files from
  // this computer and of addresses that play from the web, kept with the
  // person's settings so every project has it. An entry goes onto the
  // timeline as sound; taking one off the list changes no project.
  const [audioList, setAudioList] = useState([]);
  const audioRef = useRef(audioList);
  useEffect(() => { shell.store.get({ key: AUDIO_LIBRARY_KEY, fallback: [] }).then((v) => { audioRef.current = normaliseLibrary(v); setAudioList(audioRef.current); }).catch(() => {}); }, [shell]);
  const keepAudio = useCallback((next) => {
    audioRef.current = next;
    setAudioList(next);
    // Online a file from the computer is held by this page alone: the list kept for next time leaves it out.
    shell.store.set({ key: AUDIO_LIBRARY_KEY, value: online ? next.filter((e) => !String(e.path || e.file || '').startsWith('/local/')) : next }).catch(() => {});
  }, [shell]);
  const audioAddFiles = useCallback(async () => {
    const files = await shell.dialog.open({
      title: t('video.add-audio-library'),
      filters: [{ name: t('video.sound-video-files'), extensions: PLAYABLE_ENDINGS }],
      multiple: true,
    });
    if (!files?.length) return;
    const r = addFileEntries(audioRef.current, files);
    keepAudio(r.list);
    if (r.skipped.length) toast(t('video.names-not-sound', { names: r.skipped.map(basename).join(', ') }), { tone: 'bad', ms: 7000 });
  }, [shell, keepAudio, toast]);
  const audioAddAddress = useCallback((address) => {
    const r = addRemoteEntry(audioRef.current, address);
    if (r.error) return r.error;
    keepAudio(r.list);
    return null;
  }, [keepAudio]);
  // The addresses being fetched, by entry: each says so in the list and can be stopped there.
  const [audioFetching, setAudioFetching] = useState([]);
  const fetchRuns = useRef(new Map());
  /**
   * The file an entry plays from, with its sound decoded: its own file, or
   * the one its address is fetched into, once. Why it could not be had is one
   * of three plain reasons (entrySound), and a load that failed is not kept.
   */
  const audioSoundOf = useCallback(async (entry) => {
    const run = { id: `m${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`, stopped: false };
    return entrySound(entry, {
      exists: (path) => shell.fs.exists({ path }).catch(() => false),
      fetchRemote: async (url) => {
        fetchRuns.current.set(entry.id, run);
        setAudioFetching([...fetchRuns.current.keys()]);
        try {
          return await shell.capture.webMedia({ url, dir: await audioFolder(), id: run.id });
        } finally {
          if (fetchRuns.current.get(entry.id) === run) fetchRuns.current.delete(entry.id);
          setAudioFetching([...fetchRuns.current.keys()]);
        }
      },
      decode: (file) => media.sound(file),
      remember: (file) => keepAudio(rememberFile(audioRef.current, entry.id, file)),
      forget: (file) => media.forgetSound(file),
      stopped: () => run.stopped,
      folder: await audioFolder(),
    });
  }, [shell, media, audioFolder, keepAudio]);
  const audioCancel = useCallback((entryId) => {
    const run = fetchRuns.current.get(entryId);
    if (!run) return;
    run.stopped = true;
    shell.capture.webMediaStop({ id: run.id }).catch(() => {});
  }, [shell]);
  /** Why an entry's sound could not be had, in plain words. A fetch the person stopped is not said. */
  const audioSays = useCallback((entry, err) => {
    if (err?.reason === 'cancelled') return;
    const name = entry.name;
    const words = err?.reason === 'gone' ? t('video.name-not-may', { name })
      : err?.reason === 'fetch' ? t('video.name-could-not-fetched', { name })
      : err?.reason === 'play' ? t('video.name-cannot-played', { name })
      : t('video.sound-could-not', { reason: err?.message || String(err) });
    toast(words, { tone: 'bad', ms: 7000 });
  }, [toast]);
  const audioSound = useCallback(async (entry) => {
    try {
      return (await audioSoundOf(entry)).buffer;
    } catch (err) {
      audioSays(entry, err);
      return null;
    }
  }, [audioSoundOf, audioSays]);
  const audioAdd = useCallback(async (entry) => {
    try {
      const { file, buffer } = await audioSoundOf(entry);
      const stat = await shell.fs.stat({ path: file }).catch(() => null);
      // A locked film plays, but is not edited or exported (owner, 13 Nov).
      if (stat?.locked && lockedFilmSays) {
        toast(await lockedFilmSays(basename(file)), { tone: 'bad', ms: 8000 });
        return;
      }
      let ids = [];
      edit(t('video.add-sound'), (d) => {
        const r = addSoundOnly(d, { url: file, name: basename(file), duration: buffer.duration, size: stat?.size ?? null }, { at: timeRef.current });
        ids = r.ids;
        return r.doc;
      });
      setSelected(ids.slice(0, 1));
    } catch (err) {
      audioSays(entry, err);
    }
  }, [shell, audioSoundOf, audioSays, edit, toast]);
  // Taken off the list with an Undo, which puts it back where it was (B11).
  const audioRemove = useCallback((id) => {
    const before = audioRef.current;
    const at = before.findIndex((e) => e.id === id);
    if (at < 0) return;
    const entry = before[at];
    keepAudio(removeEntry(before, id));
    toast(t('video.taken-off-sound', { name: entry.name }), {
      ms: 8000,
      action: {
        label: t('common.undo'),
        run: () => {
          const now = audioRef.current;
          if (now.some((e) => e.id === id)) return;
          keepAudio([...now.slice(0, at), entry, ...now.slice(at)]);
        },
      },
    });
  }, [keepAudio, toast]);

  const saveTo = useCallback(async (target) => {
    try {
      if (target !== path) await askFileFree(shell, target);
      const stayed = online ? await keepSources(docRef.current, target, (from, to) => fileMoved({ from, to })) : [];
      const bytes = writeRvid(docRef.current, { projectPath: target });
      const written = await shell.fs.write({ path: target, bytes });
      target = written?.path || target; // eslint-disable-line no-param-reassign
      setPath(target);
      setDirty(false);
      shell.doc.dropCopy({ key: copyKey.current }).catch(() => {});
      shell.app.addRecent({ path: target, app: 'video' }).catch(() => {});
      if (stayed.length) toast(t('video.files-stay-computer', { names: stayed.join(', ') }), { ms: 12000 });
      else toast(t('common.saved-name', { name: basename(target) }), { tone: 'good' });
      return true;
    } catch (err) {
      toast(t('common.project-could-not', { reason: err.message }), { tone: 'bad', ms: 8000 });
      return false;
    }
  }, [shell, path, fileMoved, toast]);

  const saveAs = useCallback(async () => {
    const target = await shell.dialog.save({
      title: t('common.save-project'),
      defaultPath: path || t('video.untitled-video') + '.rvid',
      filters: [{ name: t('common.rutba-video-project'), extensions: ['rvid'] }],
    });
    if (!target) return false;
    return saveTo(/\.rvid$/i.test(target) ? target : `${target}.rvid`);
  }, [shell, path, saveTo]);

  const save = useCallback(() => (path ? saveTo(path) : saveAs()), [path, saveTo, saveAs]);

  useWindowFile(shell, path);
  useDirtyGuard({ shell, dirty, name: path ? basename(path) : t('video.untitled-video'), onSave: save });

  // Opened on a file, or on recovered work.
  useEffect(() => {
    // Opened hidden by a render run (main/render-run.js): its job, and nothing else (S15).
    const renderAsked = new URLSearchParams(location.search).get('render');
    if (renderAsked) {
      let job = null;
      try { job = JSON.parse(renderAsked); } catch { job = null; }
      if (job) runRenderJob({ shell, media, job });
      else sayLine({ event: 'end', ...endingOf(Object.assign(new Error('The window was handed no job it could read.'), { code: 'BAD_INPUT' })) });
      return;
    }
    const recover = new URLSearchParams(location.search).get('recover');
    // Edit in Video from the Recorder, each source kept apart: the takes on a new timeline.
    const handedTakes = new URLSearchParams(location.search).get('takes');
    if (handedTakes) {
      let handedLines = [];
      try { handedLines = JSON.parse(new URLSearchParams(location.search).get('spoken') || '[]'); } catch { handedLines = []; }
      try { landTakesRef.current?.({ takes: JSON.parse(handedTakes), spoken: Array.isArray(handedLines) ? handedLines : [] }); } catch { /* an address that says nothing */ }
    }
    // The launcher's Introduction video, or New Introduction Video: a new introduction.
    if (new URLSearchParams(location.search).get('intro')) startIntroRef.current?.();
    // New from a starter, opened in a window of its own.
    const starter = new URLSearchParams(location.search).get('starter');
    if (starter) startStarterRef.current?.(starter);
    if (recover) {
      (async () => {
        try {
          const copy = await shell.doc.readCopy({ file: recover });
          const m = /^window-([A-Za-z0-9_-]+)\./.exec(recover);
          if (m) copyKey.current = m[1];
          await openProject(copy.path || copy.name, { bytes: copy.bytes, recovered: copy });
          toast(t('common.recovered-unsaved-work'), { ms: 6000 });
        } catch (err) {
          toast(err.message, { tone: 'bad' });
        }
      })();
    } else if (boot.file) {
      if (mediaKind(boot.file) === 'project') openProject(boot.file);
      else addFiles([boot.file], { initial: true });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useFileDrop(useCallback((files) => {
    const project = files.find((f) => mediaKind(f) === 'project');
    if (project) shell.win.create({ app: 'video', file: project });
    const captions = files.find((f) => /\.(srt|vtt)$/i.test(f));
    if (captions) importCaptions(captions);
    addFiles(files);
  }, [addFiles, shell, importCaptions]));

  // Autosave: a copy in the recovery folder soon after the first unsaved
  // change, then every half minute while there is unsaved work, dropped on a
  // save and when the window closes properly. A crash leaves it for the launcher.
  const copied = useRef({ at: 0, doc: null });
  useEffect(() => {
    if (!dirty || !doc.patches.length) return undefined;
    const since = Date.now() - copied.current.at;
    const wait = copied.current.at ? Math.max(0, AUTOSAVE_EVERY_MS - since) : AUTOSAVE_FIRST_MS;
    const timer = setTimeout(() => {
      if (copied.current.doc === docRef.current) return;
      copied.current = { at: Date.now(), doc: docRef.current };
      shell.doc.keepCopy({
        key: copyKey.current,
        kind: 'video',
        name: path ? basename(path) : t('video.untitled-video'),
        path,
        bytes: writeRvid(docRef.current, { projectPath: path }),
      }).catch(() => {});
    }, wait);
    return () => clearTimeout(timer);
  }, [doc, dirty, path, shell]);
  useEffect(() => {
    const away = () => { shell.doc.dropCopy({ key: copyKey.current }).catch(() => {}); };
    window.addEventListener('pagehide', away);
    return () => window.removeEventListener('pagehide', away);
  }, [shell]);

  /* ── an introduction ───────────────────────────────────────────────── */

  const intro = isIntro(doc);
  /** The template's words, in this window's language. */
  const introWords = () => ({ title: t('common.your-name'), subtitle: t('common.do-line'), endTitle: t('common.thanks-for-watching'), endSubtitle: t('common.where-to-find-you'), placeholder: t('video.record-this-scene') });

  /** This window's project made a new introduction, in the brand kit kept for this person. */
  const startIntro = useCallback(async () => {
    stop();
    const kept = normaliseBrand(await shell.store.get({ key: BRAND_KEY, fallback: null }).catch(() => null));
    setBrand(kept);
    const next = newIntro({ brand: kept, words: introWords() });
    history.current.clear();
    docRef.current = next;
    setDoc(next);
    setDirty(false);
    setSelected([]);
    setSceneId(next.intro.scenes[0].id);
    setTab('intro');
    seek(0);
    if (kept.logo) media.image(kept.logo.url).catch(() => {});
    requestAnimationFrame(() => fitTo(projectDuration(next)));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, media, stop, seek, fitTo]);
  const startIntroRef = useRef(null);
  startIntroRef.current = startIntro;
  appMenuNewIntro.current = () => {
    if (!docRef.current.patches.some((p) => p.timing) && !dirty) startIntro();
    else shell.win.create({ app: 'video', query: { intro: 1 } });
  };

  // The brand's logo is a picture every scene draws: loaded when it changes.
  const logoUrl = doc.intro?.brand?.logo?.url || null;
  useEffect(() => { if (logoUrl) media.image(logoUrl).catch(() => {}); }, [logoUrl, media]);
  // An export to another shape lays the scenes out again for it.
  relayoutRef.current = intro ? (d, aspect) => composeIntro(d, { aspect }) : null;

  const currentScene = intro ? (sceneById(doc, sceneId) || sceneAt(doc, time) || doc.intro.scenes[0]) : null;
  const sceneIndex = currentScene ? doc.intro.scenes.findIndex((s) => s.id === currentScene.id) : -1;
  const pickScene = useCallback((id, start) => { setSceneId(id); stop(); seek(start); }, [stop, seek]);
  const sceneEdit = useCallback((label, fn, group = null) => edit(label, fn, group), [edit]);

  /** A scene's take, read like any added file and put in its scene; the scenes after it move on. */
  const landScene = useCallback(async ({ takes }) => {
    const id = sceneRecord;
    setSceneRecord(null);
    stop();
    if (!id) return;
    setBusy(t('video.adding-the-take'));
    try {
      const files = [];
      for (const k of takes) {
        const info = await media.describe(k.path, { name: basename(k.path), size: k.written ?? null });
        files.push({
          role: k.role, url: k.path, name: basename(k.path).replace(/\.[^.]+$/, ''), duration: info.duration || k.duration,
          width: info.width || k.width, height: info.height || k.height, hasAudio: Boolean(k.hasAudio && info.hasAudio),
          ...(k.crop ? { crop: k.crop } : {}), ...(k.role === 'camera' ? { mirror: k.mirror !== false } : {}), ...(k.pointer ? { pointer: k.pointer } : {}),
        });
      }
      edit(t('video.record-scene'), (d) => recordScene(d, id, files).doc);
      setSceneId(id);
      const span = sceneSpans(docRef.current).find((s) => s.id === id);
      if (span) seek(span.start);
      requestAnimationFrame(() => fitTo(projectDuration(docRef.current)));
      toast(t('video.take-scene-record'), { tone: 'good', ms: 5000 });
    } catch (err) {
      toast(t('video.recording-could-not', { reason: err.message }), { tone: 'bad', ms: 8000 });
    } finally {
      setBusy(null);
    }
  }, [sceneRecord, media, edit, stop, seek, fitTo, toast]);

  const saveBrand = useCallback(async (kit) => {
    const b = normaliseBrand(kit);
    setBrandOpen(false);
    // The kit is kept for every project, so online its logo goes into My files at once.
    if (online && b.logo?.url?.startsWith('/local/')) b.logo = { ...b.logo, url: await keepBeside(b.logo.url, '').catch(() => b.logo.url) };
    setBrand(b);
    shell.store.set({ key: BRAND_KEY, value: b }).catch(() => {});
    if (b.logo) media.image(b.logo.url).catch(() => {});
    if (isIntro(docRef.current)) edit(t('common.brand-kit'), (d) => applyBrand(d, b));
    toast(t('video.brand-kit-kept'), { tone: 'good', ms: 4000 });
  }, [shell, media, edit, toast]);

  /* ── record ────────────────────────────────────────────────────────── */

  /** A take as the timeline places it: its file as the source. */
  const asTake = (k) => ({ ...k, url: k.path, name: basename(k.path).replace(/\.[^.]+$/, ''), size: k.written ?? null });

  // While a recording runs, the project with its takes so far is the
  // window's recovery copy: a crash leaves it for the launcher to offer.
  const recordingCopy = useCallback((takes) => {
    try {
      const { doc: withTakes } = placeTakes(docRef.current, takes.map(asTake), { unfinished: true });
      shell.doc.keepCopy({
        key: copyKey.current,
        kind: 'video',
        name: path ? basename(path) : t('video.untitled-video'),
        path,
        bytes: writeRvid(withTakes, { projectPath: path }),
      }).catch(() => {});
    } catch {
      /* the copy is a safety net, not the recording */
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, path]);

  /** The takes, read like any added file, placed together after what is there. */
  const landTakes = useCallback(async ({ takes, spoken = [] }) => {
    // A voice-over goes where the playhead stood; a screen recording after what is there.
    const voiceAt = takes.length && takes.every((k) => k.role === 'voice') ? timeRef.current : null;
    setRecordOpen(false);
    stop();
    setBusy(t('video.adding-the-recording'));
    try {
      const placed = [];
      // With lines read while recording, the take that carries the sound has their voice in it.
      for (const k of soundedTakes(takes, spoken)) {
        const info = await media.describe(k.path, { name: basename(k.path), size: k.written ?? null });
        placed.push(asTake({ ...k, duration: info.duration || k.duration, width: info.width || k.width, height: info.height || k.height, hasAudio: Boolean(k.hasAudio && info.hasAudio) }));
      }
      const wasEmpty = !docRef.current.patches.some((p) => p.timing);
      let ids = [];
      let at = 0;
      edit(t('common.record'), (d) => {
        const r = placeTakes(d, placed, { at: voiceAt });
        ids = r.ids;
        at = r.doc.patches.find((p) => p.id === r.ids[0])?.timing.start || 0;
        // The lines the Recorder read aloud while recording, line by line over the takes (their voice is in the takes' sound).
        if (spoken.length) return placeSpokenCues(r.doc, spoken, { at, show: spoken.some((c) => c.show !== false) }).doc;
        return r.doc;
      });
      setSelected(ids.slice(0, 1));
      seek(at);
      if (wasEmpty) requestAnimationFrame(() => fitTo(projectDuration(docRef.current)));
      toast(tn(placed.length, 'video.recording-timeline-count'), { tone: 'good', ms: 5000 });
    } catch (err) {
      toast(t('video.recording-could-not', { reason: err.message }), { tone: 'bad', ms: 8000 });
    } finally {
      setBusy(null);
      copied.current = { at: 0, doc: null };
    }
  }, [media, edit, stop, seek, fitTo, toast]);

  const landTakesRef = useRef(null);
  landTakesRef.current = landTakes;

  /** Record closed without a recording: the copy goes back to the project as it is. */
  const recordClosed = useCallback(() => {
    setRecordOpen(false);
    copied.current = { at: 0, doc: null };
    if (dirty && docRef.current.patches.length) {
      shell.doc.keepCopy({ key: copyKey.current, kind: 'video', name: path ? basename(path) : t('video.untitled-video'), path, bytes: writeRvid(docRef.current, { projectPath: path }) }).catch(() => {});
    } else {
      shell.doc.dropCopy({ key: copyKey.current }).catch(() => {});
    }
  }, [shell, dirty, path]);

  /* ── export ────────────────────────────────────────────────────────── */

  /**
   * What an export says as it goes, on the box: each step before the first
   * frame (B85), how far and how fast, a stall, and each go again with its
   * reason. `track.step` is the last step reached, for how it ended. The
   * box is drawn again a few times a second, not once a frame: the
   * window's own redraws would otherwise take the time the encoder needs.
   */
  const exportWatch = (track) => {
    let shown = 0;
    return {
      onStep: (step, detail) => {
        track.step = step;
        setExporting((e) => (e ? { ...e, step, stepAt: detail?.at ?? null, stepOf: detail?.of ?? null } : e));
      },
      // The same film stopped part way before: on from its last finished part, the bar from there (S30).
      onResume: (part) => setExporting((e) => (e ? { ...e, progress: part ? part.at / part.of : 0, since: null, from: 0, stalled: null, note: part ? t('video.going-last-go', { at: timecode(part.at) }) : t('video.encoder-cannot-go') } : e)),
      // A graphics encoder that stalled after a part: a new one, from that part, before the processor's.
      onFromPart: ({ at }) => setExporting((e) => (e ? { ...e, stalled: null, note: t('video.graphics-encoder-stalled-going', { at: timecode(at) }) } : e)),
      // Over the size: the next go starts from nothing, with the reason on the box.
      onAgain: ({ size, limit, video }) => setExporting((e) => (e ? { ...e, progress: 0, since: null, from: 0, note: t('video.came-out-size', { size: megabytes(size), limit: megabytes(limit), rate: bitrateWords(video) }) } : e)),
      // Online: the tab is hidden, and the export waits for it; then it is back, and the speed is measured afresh.
      onHidden: () => setExporting((e) => (e ? { ...e, hidden: true } : e)),
      onFront: () => setExporting((e) => (e ? { ...e, hidden: false, since: null, stalled: null, note: t('video.export.tab-back-going') } : e)),
      onProgress: (p) => {
        const now = performance.now();
        if (p < 1 && now - shown < 150) return;
        shown = now;
        // The speed is measured from the first frame encoded, not from the press:
        // reading the sources and mixing the sound come before it.
        setExporting((e) => (e ? { ...e, progress: p, since: e.since ?? now, from: e.since == null ? p : e.from, stalled: null } : e));
      },
      // A recording with the sound and no picture: made again from the start, with the reason on the box.
      onNoPicture: () => setExporting((e) => (e ? { ...e, progress: 0, since: null, from: 0, stalled: null, note: t('video.first-try-came') } : e)),
      // The encoder owes frames and has sent nothing for some seconds: said on the box, not shown as a falling speed.
      onStall: (seconds) => setExporting((e) => (e ? { ...e, stalled: seconds } : e)),
      // Started again on the processor's encoder: from nothing, with the reason on the box.
      onSoftware: ({ stalled, decoder }) => setExporting((e) => (e ? { ...e, progress: 0, since: null, from: 0, stalled: null, software: true, note: decoder ? t('video.video-decoder-stalled') : stalled ? t('video.graphics-encoder-stalled') : t('video.graphics-encoder-stopped') } : e)),
    };
  };

  /**
   * Several cuts in one Export (S40): the file named once, each cut written
   * beside it as "<film> (<cut>)", one after another, each with its
   * chapters, figures and cover. A cut that fails is said and the rest go
   * on; Cancel stops them all. The cuts are kept in the project.
   */
  const runCuts = useCallback(async ({ quality, format, cover = null, cuts }) => {
    const kept = cutsOf({ cuts });
    if (JSON.stringify(cutsOf(docRef.current)) !== JSON.stringify(kept)) edit(t('video.the-cuts'), (d) => ({ ...d, cuts: kept }));
    const base = (path ? basename(path) : t('video.untitled-video')).replace(/\.[^.]+$/, '');
    let target = await shell.dialog.save({
      title: t('video.export-the-cuts'),
      defaultPath: `${base}.${format.ext}`,
      filters: [{ name: format.ext === 'mp4' ? t('common.mp4-video-mp4') : t('common.web-m-video'), extensions: [format.ext] }],
    });
    if (!target) return;
    stop();
    target = exportTarget(target, path ? folderOf(path) : null);
    const files = cutTargets(target, cuts, format.ext);
    // Online a file that is there already goes by its own number, so a cut beside it needs a new path.
    if (online) for (const [i, f] of files.entries()) files[i] = await newBeside(target, basename(f));
    const abort = new AbortController();
    exportAbort.current = abort;
    setExportEnding(null);
    const made = [];
    const failed = [];
    const track = { step: null };
    let last = null;
    let ending = null;
    try {
      for (const [i, cut] of cuts.entries()) {
        if (abort.signal.aborted) break;
        const file = files[i];
        const { doc: cutDoc, range, length } = docForCut(docRef.current, cut);
        const label = { at: i + 1, of: cuts.length, name: cut.name };
        if (length <= 0) {
          failed.push({ name: cut.name, reason: t('video.export.nothing-export-yet') });
          continue;
        }
        setExporting({ progress: 0, total: length, fast: Boolean(format.fast), since: null, from: 0, note: null, step: null, cut: label });
        track.step = null;
        try {
          const out = await exportProject(cutDoc, media, shell, file, { ...exportWatch(track), format, quality, range, preset: cut.preset, relayout: relayoutRef.current, signal: abort.signal, fit: null, fresh: false });
          const film = out.path || file;
          const beside = await writeBesideFilm(cutDoc, shell, film, out, { range });
          let coverMade = null;
          if (cover) {
            try {
              const [still] = await renderStills(cutDoc, media, shell, { stills: [{ at: Math.min(cover.at, length), file: coverFile({ cover, film }), kind: cover.kind }], quality, range, preset: cut.preset, relayout: relayoutRef.current });
              coverMade = still?.file || null;
            } catch (err) {
              failed.push({ name: cut.name, reason: t('video.film-made-cover', { reason: err?.message || String(err) }) });
            }
          }
          made.push({ name: cut.name, file: basename(file), size: out.size, cover: coverMade ? basename(coverMade) : null });
          last = { ...out, total: length, chapters: beside.chapters ? basename(beside.chapters) : null, figures: beside.figures ? basename(beside.figures) : null, cover: coverMade ? basename(coverMade) : null };
          ending = endingOf(null, track.step);
        } catch (err) {
          ending = endingOf(err, track.step);
          if (err?.name === 'AbortError' || abort.signal.aborted) break;
          failed.push({ name: cut.name, reason: err?.code === NO_PICTURE ? t('common.video-encoder-gave') : err?.message || String(err) });
        }
      }
    } finally {
      exportAbort.current = null;
      setExporting(null);
    }
    if (last) setLastExport({ ...last, cuts: made });
    if (ending) setExportEnding(ending);
    const names = made.map((m) => m.file).join(', ');
    if (failed.length) {
      const why = failed.map((f) => t('video.name-reason', f)).join(' ');
      toast(made.length ? t('video.wrote-made-cuts', { made: made.length, of: cuts.length, names, why }) : t('video.no-cut-written', { why }), { tone: 'bad', ms: 12000 });
    } else if (made.length) {
      toast(tn(made.length, 'video.wrote-count-cut', { names }), { tone: 'good', ms: 8000 });
    }
  }, [shell, media, path, toast, stop, edit]);

  const runExport = useCallback(async ({ quality, range, format, preset = 'project', fit = null, cover = null, fresh = false, cuts = null }) => {
    setExportOpen(false);
    if (cuts?.length) {
      await runCuts({ quality, format, cover, cuts });
      return;
    }
    setLastPreset(preset);
    shell.store.set({ key: 'video.exportPreset', value: preset }).catch(() => {});
    const base = (path ? basename(path) : t('video.untitled-video')).replace(/\.[^.]+$/, '');
    // A file fitted under a size says so in its name, after where it is going.
    const tags = [PRESET_TAGS()[preset], fit ? t('video.under-size', { size: megabytes(fit.limit) }) : null].filter(Boolean).join(', ');
    let target = await shell.dialog.save({
      title: t('video.export-video'),
      defaultPath: `${base}${tags ? ` (${tags})` : ''}.${format.ext}`,
      filters: [{ name: format.ext === 'mp4' ? t('common.mp4-video-mp4') : t('common.web-m-video'), extensions: [format.ext] }],
    });
    if (!target) return;
    stop();
    const total = range ? range.out - range.in : projectDuration(docRef.current);
    const abort = new AbortController();
    exportAbort.current = abort;
    setExporting({ progress: 0, total, fast: Boolean(format.fast), since: null, from: 0, note: null, step: null });
    setExportEnding(null);
    const track = { step: null };
    const watch = exportWatch(track);
    try {
      // A path given relative to the project goes beside it (B97).
      target = exportTarget(target, path ? folderOf(path) : null);
      const out = await exportProject(docRef.current, media, shell, target, {
        ...watch,
        format,
        quality,
        range,
        preset,
        relayout: relayoutRef.current,
        signal: abort.signal,
        fit,
        fresh,
      });
      target = out.path || target;
      // The markers as a chapters list beside the film (S2), and its figures (S27).
      const beside = await writeBesideFilm(docRef.current, shell, target, out, { range });
      const chapters = beside.chapters ? basename(beside.chapters) : null;
      // A cover picture beside the film, at the time asked (S39). The film is made either way.
      let coverMade = null;
      if (cover) {
        try {
          const [still] = await renderStills(docRef.current, media, shell, { stills: [{ at: cover.at, file: coverFile({ cover, film: target }), kind: cover.kind }], quality, range, preset, relayout: relayoutRef.current });
          coverMade = still?.file || null;
        } catch (err) {
          toast(t('video.film-made-cover', { reason: err?.message || String(err) }), { tone: 'bad', ms: 9000 });
        }
      }
      setLastExport({ ...out, total, chapters, figures: beside.figures ? basename(beside.figures) : null, cover: coverMade ? basename(coverMade) : null });
      setExportEnding(endingOf(null, track.step));
      const size = megabytes(out.size);
      const film = out.fast
        ? t('video.exported-name-size-time', { name: basename(target), size, time: timecode(out.seconds) })
        : t('video.exported-name-size', { name: basename(target), size });
      const made = chapters ? t('video.made-chapters-name', { made: film, name: chapters }) : film;
      if (out.fit?.over) {
        toast(t('video.name-size-still', { name: basename(target), size, limit: megabytes(out.fit.limit), tries: out.fit.tries.length }), { tone: 'bad', ms: 12000 });
      } else if (out.fit?.tries.length > 1) {
        toast(t('video.made-first-go', { made, limit: megabytes(out.fit.limit) }), { tone: 'good', ms: 9000 });
      } else {
        toast(coverMade ? t('video.made-cover-name', { made, name: basename(coverMade) }) : made, { tone: 'good', ms: 6000 });
      }
    } catch (err) {
      // How it ended, for a script that drives the window: on .vd-editor's data-export-error (S30).
      setExportEnding(endingOf(err, track.step));
      if (err?.name !== 'AbortError') toast(t('video.export-stopped-reason', { reason: err?.code === NO_PICTURE ? t('common.video-encoder-gave') : err.message }), { tone: 'bad', ms: 8000 });
    } finally {
      exportAbort.current = null;
      setExporting(null);
    }
  }, [shell, media, path, toast, stop, runCuts]);

  /* ── commands ──────────────────────────────────────────────────────── */

  const ripple = doc.settings?.ripple !== false;
  const sel = selected.map((id) => clipById(doc, id)).filter(Boolean);
  const first = sel[0] || null;
  const pictures = sel.filter((p) => p.type === 'video' || p.type === 'image');
  const hasClips = doc.patches.some((p) => p.timing);
  const under = clipsAt(doc, time);
  // What Trim Start and Trim End act on: a picked clip the playhead is in, else the main lane's clip there.
  const target = sel.find((p) => time > p.timing.start && time < p.timing.end) || under.find((p) => sectionOf(p) === 'v' && laneOf(p) === 0) || under[0] || null;
  // What Freeze Frame holds: a picked video clip under the playhead, else the topmost one there.
  const freezeTarget = sel.find((p) => p.type === 'video' && time >= p.timing.start && time < p.timing.end) || under.filter((p) => p.type === 'video').sort((a, b) => laneOf(b) - laneOf(a))[0] || null;

  const setPictures = (label, fn) => edit(label, (d) => ({ ...d, patches: d.patches.map((p) => (selected.includes(p.id) && (p.type === 'video' || p.type === 'image') ? { ...p, ...fn(p) } : p)) }));
  const soundsOfSelection = () => {
    const ids = new Set();
    for (const p of sel) {
      if (p.type === 'sound') ids.add(p.id);
      for (const q of partnersOf(doc, p.id)) if (q.type === 'sound') ids.add(q.id);
    }
    return ids;
  };
  const setSounds = (label, fn) => {
    const ids = soundsOfSelection();
    if (!ids.size) return;
    edit(label, (d) => ({ ...d, patches: d.patches.map((p) => (ids.has(p.id) ? { ...p, ...fn(p) } : p)) }));
  };
  const fitView = () => fitTo(duration);
  const titleNames = TITLE_NAMES();

  const cmds = {
    'file.open': { label: t('common.open'), icon: 'open', key: 'Mod+O', run: openFiles },
    'file.save': { label: t('common.save'), icon: 'save', key: 'Mod+S', run: save },
    'file.saveAs': { label: t('common.save-as'), icon: 'save', key: 'Mod+Shift+S', run: saveAs },
    'file.export': { label: t('common.export'), icon: 'export', key: 'Mod+E', disabled: !hasClips || Boolean(exporting), tip: t('video.write-video-file'), run: () => setExportOpen(true) },
    'insert.media': { label: t('video.add-media'), icon: 'plus', key: 'Mod+I', tip: t('video.videos-sound-pictures'), run: () => insertMedia('end') },
    'insert.mediaLayer': { label: t('video.add-new-track'), icon: 'layers', tip: t('video.videos-pictures-track'), run: () => insertMedia('layer') },
    'insert.mediaHere': { label: t('video.insert-at-playhead'), icon: 'move', tip: t('video.picked-track-playhead'), run: () => insertMedia('insert') },
    'clip.freeze': { label: t('video.freeze-frame'), icon: 'pause', disabled: !freezeTarget, tip: t('video.picture-playhead-held'), run: () => freezeFrame(freezeTarget) },
    'clip.reverse': { label: t('video.reverse'), icon: 'undo', disabled: !(first?.type === 'video') || Boolean(busy), pressed: Boolean(first?.reversed), tip: t('video.clip-sound-play'), run: () => reverseClip(first) },
    'captions.import': { label: t('video.import-captions'), icon: 'captions', tip: t('video.sub-rip-srt'), run: () => importCaptions() },
    'captions.export': { label: t('video.export-captions'), icon: 'export', disabled: !doc.patches.some(isCaption), tip: t('video.caption-track-srt'), run: exportCaptions },
    'intro.record': { label: currentScene?.take ? t('video.retake-scene') : t('video.record-scene'), icon: 'record', disabled: !currentScene || !RECORDED.has(currentScene.layout) || Boolean(exporting), tip: t('video.scene-picked-script'), run: () => { stop(); setSceneRecord(currentScene.id); } },
    'intro.up': { label: t('common.move-earlier'), icon: 'chevronUp', disabled: sceneIndex <= 0, run: () => edit(t('video.move-scene'), (d) => moveScene(d, currentScene.id, -1)) },
    'intro.down': { label: t('common.move-later'), icon: 'chevronDown', disabled: !intro || sceneIndex >= doc.intro.scenes.length - 1, run: () => edit(t('video.move-scene'), (d) => moveScene(d, currentScene.id, 1)) },
    'intro.remove': { label: t('common.remove-scene'), icon: 'trash', disabled: !intro || doc.intro.scenes.length < 2, tip: t('video.takes-stay-disk'), run: () => { edit(t('common.remove-scene'), (d) => removeScene(d, currentScene.id)); setSceneId(null); } },
    'intro.brand': { label: t('common.brand-kit'), icon: 'brand', tip: t('video.logo-colours-font'), run: () => setBrandOpen(true) },
    'intro.new': { label: t('video.new-introduction'), icon: 'scenes', tip: t('video.scenes-record-one'), run: () => appMenuNewIntro.current?.() },
    // No page of the online version asks for a camera, a microphone or the screen.
    'record.screen': { label: t('video.record'), when: () => !online, icon: 'record', disabled: Boolean(exporting) || Boolean(recordOpen), tip: t('video.screen-window-region'), run: () => { stop(); setRecordOpen('picture'); } },
    'insert.spoken': { label: t('common.text-to-speech'), when: () => worksHere('speech', 'say'), icon: 'volume', disabled: Boolean(exporting), tip: t('video.type-words-show'), run: () => { stop(); setSayAt(timeRef.current); } },
    'record.voice': { label: t('video.record-voice'), when: () => !online, icon: 'mic', disabled: Boolean(exporting) || Boolean(recordOpen), tip: t('video.voice-alone-sound'), run: () => { stop(); setRecordOpen('voice'); } },
    'edit.undo': { label: t('common.undo'), icon: 'undo', key: 'Mod+Z', disabled: !history.current.canUndo, run: undo },
    'edit.redo': { label: t('common.redo'), icon: 'redo', key: 'Mod+Y', disabled: !history.current.canRedo, run: redo },
    'edit.redo2': { label: t('common.redo'), key: 'Mod+Shift+Z', run: redo, hidden: true },
    'edit.cut': { label: t('common.cut'), icon: 'cut', key: 'Mod+X', disabled: !sel.length, run: () => { clipboard.current = copyClips(doc, selected); edit(t('common.cut'), (d) => removeClips(d, selected, { ripple })); setSelected([]); } },
    'edit.copy': { label: t('common.copy'), icon: 'copy', key: 'Mod+C', disabled: !sel.length, run: () => { clipboard.current = copyClips(doc, selected); toast(tn(clipboard.current.clips.length, 'video.count-clip-copied')); } },
    'edit.paste': { label: t('common.paste'), icon: 'paste', key: 'Mod+V', disabled: !clipboard.current, tip: t('video.at-the-playhead'), run: () => { let ids = []; edit(t('common.paste'), (d) => { const r = pasteClips(d, clipboard.current, timeRef.current); ids = r.ids; return r.doc; }); setSelected(ids.slice(0, 1)); } },
    'edit.duplicate': { label: t('common.duplicate'), icon: 'copy', key: 'Mod+D', disabled: !sel.length, run: () => { let ids = []; edit(t('common.duplicate'), (d) => { const r = duplicateClips(d, selected); ids = r.ids; return r.doc; }); setSelected(ids.slice(0, 1)); } },
    'edit.delete': { label: t('common.delete'), icon: 'trash', key: 'Delete', disabled: !sel.length, tip: ripple ? t('video.clips-after-close') : t('video.gap-stays'), run: () => { edit(t('common.delete'), (d) => removeClips(d, selected, { ripple })); setSelected([]); } },
    'edit.backspace': { label: t('common.delete'), key: 'Backspace', disabled: !sel.length, hidden: true, run: () => { edit(t('common.delete'), (d) => removeClips(d, selected, { ripple })); setSelected([]); } },
    'edit.rippleDelete': { label: t('video.ripple-delete'), icon: 'trash', key: 'Shift+Delete', disabled: !sel.length, tip: t('video.delete-close-follows'), run: () => { edit(t('video.ripple-delete'), (d) => removeClips(d, selected, { ripple: true })); setSelected([]); } },
    'edit.split': { label: t('common.split'), icon: 'scissors', key: 's', disabled: !hasClips, tip: t('video.cut-clip-playhead'), run: () => edit(t('common.split'), (d) => splitAt(d, timeRef.current, selectedRef.current).doc) },
    'edit.splitAll': { label: t('video.split-all-tracks'), icon: 'scissors', key: 'Shift+S', disabled: !hasClips, tip: t('video.cut-every-clip'), run: () => edit(t('video.split-all-tracks'), (d) => splitAll(d, timeRef.current).doc) },
    'edit.trimStart': { label: t('video.trim-start'), icon: 'crop', key: 'i', disabled: !target, tip: t('video.clip-starts-playhead'), run: () => target && edit(t('video.trim-start'), (d) => trimStart(d, target.id, timeRef.current, { ripple })) },
    'edit.trimEnd': { label: t('video.trim-end'), icon: 'crop', key: 'o', disabled: !target, tip: t('video.clip-ends-playhead'), run: () => target && edit(t('video.trim-end'), (d) => trimEnd(d, target.id, timeRef.current, { ripple })) },
    'edit.ripple': { label: t('video.ripple'), icon: 'link', pressed: ripple, tip: t('video.deleting-trimming-clip'), run: () => edit(t('video.ripple'), (d) => ({ ...d, settings: { ...d.settings, ripple: !ripple } })) },
    'lane.split': { label: t('video.split-track'), icon: 'trSplit', tip: t('video.clips-picked-track'), disabled: !first, run: () => edit(t('video.split-track'), (d) => splitLane(d, sectionOf(first), laneOf(first), timeRef.current), null, { lanes: true }) },
    'lane.insert': { label: t('video.insert-track'), icon: 'plus', tip: t('video.empty-track-above'), run: () => edit(t('video.insert-track'), (d) => insertLane(d, first ? sectionOf(first) : 'v', first ? laneOf(first) + 1 : laneCount(d).v), null, { lanes: true }) },
    'lane.up': { label: t('video.move-track-up'), icon: 'layerUp', tip: t('video.picked-track-moves-one'), disabled: !first, run: () => edit(t('video.move-track-up'), (d) => moveLane(d, sectionOf(first), laneOf(first), sectionOf(first) === 'v' ? laneOf(first) + 1 : laneOf(first) - 1), null, { lanes: true }) },
    'lane.down': { label: t('video.move-track-down'), icon: 'layerDown', tip: t('video.picked-track-moves'), disabled: !first, run: () => edit(t('video.move-track-down'), (d) => moveLane(d, sectionOf(first), laneOf(first), sectionOf(first) === 'v' ? laneOf(first) - 1 : laneOf(first) + 1), null, { lanes: true }) },
    'edit.closeGap': { label: t('video.close-gap'), icon: 'chevronLeft', tip: t('video.empty-stretch-playhead'), run: () => edit(t('video.close-gap'), (d) => closeGap(d, first ? sectionOf(first) : 'v', first ? laneOf(first) : 0, timeRef.current)) },
    'edit.detach': { label: t('video.detach-audio'), icon: 'volume', disabled: !sel.some((p) => p.group), tip: t('video.picture-sound-move'), run: () => edit(t('video.detach-audio'), (d) => unlinkClips(d, selected)) },
    'edit.link': { label: t('common.link'), icon: 'link', disabled: sel.length < 2, tip: t('video.picked-clips-move'), run: () => edit(t('common.link'), (d) => linkClips(d, selected)) },
    'range.in': { label: t('video.mark-in'), icon: 'chevronRight', key: 'Shift+I', run: () => edit(t('video.mark-in'), (d) => setRange(d, { in: timeRef.current })) },
    'range.out': { label: t('video.mark-out'), icon: 'chevronLeft', key: 'Shift+O', run: () => edit(t('video.mark-out'), (d) => setRange(d, { out: timeRef.current })) },
    'range.clear': { label: t('video.clear-out'), icon: 'close', key: 'Mod+Shift+X', disabled: !doc.range, run: () => edit(t('video.clear-out'), clearRange) },
    'marker.add': { label: t('video.add-marker'), icon: 'flag', key: 'm', run: () => edit(t('video.add-marker'), (d) => addMarker(d, timeRef.current, t('video.marker-n', { n: (d.markers || []).length + 1 }))) },
    'marker.prev': { label: t('video.previous-marker'), icon: 'chevronLeft', key: 'Shift+M', run: () => { const m = previousMarker(doc, timeRef.current); if (m) seek(m.t); } },
    'marker.next': { label: t('video.next-marker'), icon: 'chevronRight', key: 'Mod+Shift+M', run: () => { const m = nextMarker(doc, timeRef.current); if (m) seek(m.t); } },
    'play.toggle': { label: t('common.play'), icon: 'play', key: 'k', tip: t('video.space-bar-j'), run: toggle },
    'play.j': { label: t('video.play-backward'), key: 'j', hidden: true, run: () => shuttle(-1) },
    'play.l': { label: t('video.play-forward'), key: 'l', hidden: true, run: () => shuttle(1) },
    'play.start': { label: t('video.go-to-start'), icon: 'skipBack', key: 'Home', run: () => { stop(); seek(0); } },
    'play.end': { label: t('video.go-to-end'), icon: 'skipForward', key: 'End', hidden: true, run: () => { stop(); seek(duration); } },
    'play.prevFrame': { label: t('video.previous-frame'), icon: 'chevronLeft', key: ',', run: () => stepFrames(-1) },
    'play.nextFrame': { label: t('video.next-frame'), icon: 'chevronRight', key: '.', run: () => stepFrames(1) },
    'play.back': { label: t('video.back-a-second'), key: 'arrowleft', hidden: true, run: () => { stop(); seek(timeRef.current - 1); } },
    'play.fwd': { label: t('video.forward-a-second'), key: 'arrowright', hidden: true, run: () => { stop(); seek(timeRef.current + 1); } },
    'clip.fit.cover': { label: t('common.fill'), icon: 'grid', disabled: !pictures.length, pressed: pictures.length > 0 && pictures.every((p) => (p.fit || 'cover') === 'cover'), tip: t('video.picture-fills-frame'), run: () => setPictures(t('common.fill'), () => ({ fit: 'cover' })) },
    'clip.fit.contain': { label: t('common.fit'), icon: 'image', disabled: !pictures.length, pressed: pictures.length > 0 && pictures.every((p) => p.fit === 'contain'), tip: t('video.whole-picture-black'), run: () => setPictures(t('common.fit'), () => ({ fit: 'contain' })) },
    'clip.fit.blur': { label: t('video.blur-fill'), icon: 'contrast', disabled: !pictures.length, pressed: pictures.length > 0 && pictures.every((p) => p.fit === 'blur'), tip: t('video.whole-picture-over'), run: () => setPictures(t('video.blur-fill'), () => ({ fit: 'blur' })) },
    'clip.autoZoom': { label: t('video.zoom-on-clicks'), icon: 'zoomIn', disabled: !(first?.type === 'video' && pointerOf(doc, first.id)?.clicks?.length), tip: t('video.screen-zooms-recorded'), run: () => edit(t('video.zoom-on-clicks'), (d) => applyAutoZoom(d, first.id)) },
    'clip.replace': { label: t('video.replace-media'), icon: 'swap', disabled: !(first && ['video', 'image'].includes(first.type)), tip: t('video.another-picture-clip'), run: () => replaceClip(first) },
    'clip.rotateLeft': { label: t('common.rotate-left'), icon: 'rotate', disabled: !pictures.length, run: () => setPictures(t('common.rotate'), (p) => ({ turn: ((((p.turn || 0) - 90) % 360) + 360) % 360 })) },
    'clip.rotateRight': { label: t('common.rotate-right'), icon: 'rotate', disabled: !pictures.length, run: () => setPictures(t('common.rotate'), (p) => ({ turn: ((p.turn || 0) + 90) % 360 })) },
    'clip.flipX': { label: t('common.flip-horizontal'), icon: 'flip', disabled: !pictures.length, pressed: pictures.length > 0 && pictures.every((p) => p.flipX), run: () => setPictures(t('video.flip'), (p) => ({ flipX: !p.flipX })) },
    'clip.flipY': { label: t('common.flip'), icon: 'flip', disabled: !pictures.length, pressed: pictures.length > 0 && pictures.every((p) => p.flipY), run: () => setPictures(t('video.flip'), (p) => ({ flipY: !p.flipY })) },
    'clip.mute': { label: t('common.mute'), icon: 'volume', disabled: !soundsOfSelection().size, pressed: soundsOfSelection().size > 0 && [...soundsOfSelection()].every((id) => clipById(doc, id)?.muted), tip: t('video.picked-clips-make'), run: () => { const all = [...soundsOfSelection()].every((id) => clipById(doc, id)?.muted); setSounds(t('common.mute'), () => ({ muted: !all })); } },
    'clip.fadeIn': { label: t('video.fade-in'), icon: 'trFade', disabled: !soundsOfSelection().size, tip: t('video.sound-rises-over'), run: () => setSounds(t('video.fade-in'), (p) => ({ enter: { kind: 'fade', seconds: p.enter?.seconds ? 0 : 1 } })) },
    'clip.fadeOut': { label: t('video.fade-out'), icon: 'trFade', disabled: !soundsOfSelection().size, tip: t('video.sound-falls-away'), run: () => setSounds(t('video.fade-out'), (p) => ({ exit: { kind: 'fade', seconds: p.exit?.seconds ? 0 : 1 } })) },
    'view.monitor': { label: t('video.preview-another'), when: () => !online, icon: 'window', pressed: monitorOpen, tip: t('video.picture-alone-window'), run: toggleMonitor },
    'view.library': { label: t('video.library'), icon: 'grid', pressed: panels.library, tip: t('video.media-titles-shapes'), run: () => setPanel({ library: !panels.library }) },
    'view.properties': { label: t('common.properties'), icon: 'sliders', pressed: panels.properties, tip: t('video.settings-picked-clip'), run: () => setPanel({ properties: !panels.properties }) },
    'view.zoomIn': { label: t('common.zoom-in'), icon: 'zoomIn', key: '=', run: () => setPps((v) => Math.min(600, v * 1.5)) },
    'view.zoomOut': { label: t('common.zoom-out'), icon: 'zoomOut', key: '-', run: () => setPps((v) => Math.max(4, v / 1.5)) },
    'view.fit': { label: t('common.fit-to'), icon: 'maximize', key: 'Shift+Z', run: fitView },
    'view.snap': { label: t('video.snapping'), icon: 'grid', pressed: doc.settings?.snap !== false, tip: t('video.clips-snap-edges'), run: () => edit(t('video.snapping'), (d) => ({ ...d, settings: { ...d.settings, snap: d.settings?.snap === false } })) },
    'view.follow': { label: t('video.follow-playhead'), icon: 'eye', pressed: follow, run: () => setFollow((f) => !f) },
    'view.tall': { label: t('video.see-it-tall'), icon: 'video', pressed: tallShown, disabled: doc.options.aspect === 'vertical', tip: t('video.preview-tall-9'), run: () => setTallView((v) => !v) },
    'view.aspect.landscape': { label: t('common.landscape'), icon: 'video', pressed: doc.options.aspect === 'landscape', tip: '16:9', run: () => edit(t('common.frame'), (d) => composeIntro({ ...d, options: { ...d.options, aspect: 'landscape' } })) },
    'view.aspect.vertical': { label: t('common.vertical'), icon: 'video', pressed: doc.options.aspect === 'vertical', tip: '9:16', run: () => edit(t('common.frame'), (d) => composeIntro({ ...d, options: { ...d.options, aspect: 'vertical' } })) },
    'view.aspect.square': { label: t('common.square'), icon: 'video', pressed: doc.options.aspect === 'square', tip: '1:1', run: () => edit(t('common.frame'), (d) => composeIntro({ ...d, options: { ...d.options, aspect: 'square' } })) },
  };
  // A point of the picked clip's movement at the playhead: set there, or taken off when one is there.
  {
    const can = Boolean(first && motionProps(first).length && time >= first.timing.start - 1e-6 && time <= first.timing.end + 1e-6 && !laneLocked(first.id));
    const at = can ? motionPointAt(first, time - first.timing.start) : null;
    cmds['clip.point'] = at === null
      ? { label: t('video.set-a-movement-point-here'), icon: 'plus', disabled: !can, tip: t('video.picked-clip-held-playhead'), run: () => edit(t('video.set-movement-point'), (d) => addMotionPoint(d, first.id, time)) }
      : { label: t('video.remove-this-movement-point'), icon: 'trash', tip: t('video.picked-clip-no'), run: () => edit(t('video.remove-movement-point'), (d) => removeMotionPoint(d, first.id, at)) };
  }
  for (const kind of ['none', ...TRANSITIONS]) {
    const pick = pictures[0] || null;
    const can = Boolean(pick && previousOnLane(doc, pick.id));
    cmds[`transition.${kind}`] = {
      label: transitionName(kind),
      icon: transitionIcon(kind),
      disabled: !can,
      pressed: can && (pick.transition?.kind || 'none') === kind,
      tip: t('video.picked-clip-one'),
      run: () => edit(t('common.transition'), (d) => setTransition(d, pick.id, { kind, seconds: transitionSeconds })),
    };
  }
  const layoutNames = LAYOUT_NAMES();
  for (const l of LAYOUTS) {
    cmds[`intro.layout.${l}`] = {
      label: layoutNames[l],
      disabled: !currentScene,
      pressed: currentScene?.layout === l,
      tip: t('video.scene-picked-laid'),
      run: () => currentScene && currentScene.layout !== l && edit(t('common.layout'), (d) => setLayout(d, currentScene.id, l)),
    };
  }
  for (const preset of Object.keys(TITLE_PRESETS)) {
    cmds[`insert.title.${preset}`] = {
      label: titleNames[preset],
      tip: t('video.playhead-track-above'),
      run: () => {
        let ids = [];
        const words = { title: t('video.your-title-here'), lowerThird: t('video.name-and-role'), endCard: t('common.thanks-for-watching'), callout: t('video.look-here') }[preset];
        edit(titleNames[preset], (d) => { const r = addTitle(d, preset, { at: timeRef.current, text: words }); ids = r.ids; return r.doc; });
        setSelected(ids.slice(-1));
        setTab('clip');
      },
    };
  }
  // Record Screen, Record Voice and a scene of an introduction: the Recorder, in a mode (A7).
  const projectName = path ? basename(path) : t('video.untitled-video');
  useRecorderWindow(shell, recordOpen, { into: 'video', title: projectName, kind: recordOpen === 'voice' ? 'voice' : 'picture', onDone: landTakes, onCancel: recordClosed, onProgress: recordingCopy });
  useRecorderWindow(shell, sceneRecord && doc.intro && sceneById(doc, sceneRecord) ? sceneRecord : null, {
    into: 'intro',
    title: projectName,
    onDone: landScene,
    onCancel: () => setSceneRecord(null),
    onSpeed: (v) => edit(t('video.teleprompter-speed'), (d) => setPrompterSpeed(d, v)),
    prompter: () => ({
      title: t('video.scene-n-name', { n: doc.intro.scenes.findIndex((sc) => sc.id === sceneRecord) + 1, name: LAYOUT_NAMES()[sceneById(doc, sceneRecord).layout] }),
      script: sceneById(doc, sceneRecord).script || '',
      speed: doc.intro.prompter?.speed || 140,
    }),
  });

  useCommands(cmds, [doc, selected, time, path, dirty, clipboard.current, playing, exporting, transitionSeconds, follow, duration, recordOpen, sceneId]);

  // A clip's own menu, on a right-click: the clip is picked first, and the
  // menu opens once the window has drawn it picked, so every item acts on it.
  const contextMenu = useMenu();
  const pendingMenu = useRef(null);
  const CLIP_MENU = ['edit.cut', 'edit.copy', 'edit.paste', '-', 'edit.split', 'edit.trimStart', 'edit.trimEnd', '-', 'edit.detach', 'edit.link', 'edit.duplicate', '-', 'clip.point', '-', 'edit.delete', 'edit.rippleDelete'];
  const openClipMenu = (e, clip) => {
    e.preventDefault();
    e.stopPropagation();
    const at = { clientX: e.clientX, clientY: e.clientY, preventDefault() {}, stopPropagation() {} };
    if (selected.includes(clip.id)) contextMenu.open(at, menuItems(cmds, CLIP_MENU));
    else {
      pendingMenu.current = at;
      setSelected([clip.id]);
    }
  };
  useEffect(() => {
    const at = pendingMenu.current;
    if (!at) return;
    pendingMenu.current = null;
    contextMenu.open(at, menuItems(cmds, CLIP_MENU));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selected]);

  // The space bar plays and pauses, as in every player.
  useEffect(() => {
    const key = (e) => {
      if (e.key !== ' ' || e.ctrlKey || e.altKey || e.metaKey) return;
      const el = e.target;
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.tagName === 'SELECT' || el.tagName === 'BUTTON' || el.isContentEditable)) return;
      e.preventDefault();
      toggle();
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, [toggle]);

  /* ── the window ────────────────────────────────────────────────────── */

  const onLane = (section, lane, change) => edit(t('video.track'), (d) => ({ ...d, lanes: { ...d.lanes, [section]: { ...(d.lanes?.[section] || {}), [lane]: { ...((d.lanes?.[section] || {})[lane] || {}), ...change } } } }));
  const dragBase = useRef(null);
  // The playhead when a drag on the preview began: a clip that moves takes the drag into its point at that time.
  const dragTime = useRef(0);
  const kindName = (type) => kindNames()[type] || t('common.clip');
  const reason = useMemo(() => unsupportedReason(), []);
  const name = path ? basename(path) : t('video.untitled-video');

  // A divider between the stage and the timeline, dragged (or moved with the
  // arrow keys) to give either more room; the share is kept for next time,
  // and a double-click puts it back as it starts.
  const keepShare = (share) => shell.store.set({ key: 'video.timelineShare', value: Math.round(share * 1000) / 1000 }).catch(() => {});
  const shareFor = (height) => (editorH > 0 ? splitHeight(editorH, height / editorH) / editorH : TIMELINE_SHARE);
  const startSplit = (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const y0 = e.clientY;
    const h0 = timelineH;
    let share = timelineShare;
    const move = (ev) => { share = shareFor(h0 - (ev.clientY - y0)); setTimelineShare(share); };
    const up = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      keepShare(share);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };
  const splitKey = (e) => {
    const by = e.key === 'ArrowUp' ? 24 : e.key === 'ArrowDown' ? -24 : e.key === 'PageUp' ? 96 : e.key === 'PageDown' ? -96 : 0;
    if (!by && e.key !== 'Home') return;
    e.preventDefault();
    const share = e.key === 'Home' ? TIMELINE_SHARE : shareFor(timelineH + by);
    setTimelineShare(share);
    keepShare(share);
  };
  const resetSplit = () => { setTimelineShare(TIMELINE_SHARE); keepShare(TIMELINE_SHARE); };

  return (
    <AppFrame
      app={app}
      shell={shell}
      title={name}
      dirty={dirty}
      menu={appMenu}
      ribbon={
        <VideoRibbon tab={tab} setTab={setTab} cmds={cmds} playing={playing} transitionSeconds={transitionSeconds} setTransitionSeconds={setTransitionSeconds} selection={first?.type || null} intro={intro} />
      }
      status={
        <>
          <span>{path || t('common.not-saved-yet')}</span>
          <Spacer />
          {busy ? <span role="status" aria-live="polite"><Chip>{busy}</Chip></span> : null}
          {doc.range ? <Chip>{t('video.out', { from: timecode(doc.range.in), to: timecode(doc.range.out) })}</Chip> : null}
          <Chip>{tn(doc.patches.filter((p) => p.timing).length, 'video.count-clip')}</Chip>
          <Chip>{doc.options.aspect === 'vertical' ? '9:16' : doc.options.aspect === 'square' ? '1:1' : '16:9'}</Chip>
        </>
      }
    >
      <Content>
        <div className="vd-editor" ref={editorRef} data-duration={duration} data-clips={doc.patches.filter((p) => p.timing).length} data-dirty={dirty ? '1' : '0'} data-copy={copyKey.current} data-starts={playStarts.current} data-export-error={exportEnding ? JSON.stringify({ code: exportEnding.code, step: exportEnding.step, reason: exportEnding.reason }) : undefined} data-export={lastExport ? JSON.stringify({ seconds: Number(lastExport.seconds.toFixed(2)), length: Number(lastExport.total.toFixed(2)), size: lastExport.size, fast: lastExport.fast, hardware: Boolean(lastExport.hardware), codec: lastExport.codec || null, audio: lastExport.audio || null, spent: lastExport.spent || null, sources: lastExport.sources || null, fit: lastExport.fit || null, chapters: lastExport.chapters || null, figures: lastExport.figures || null, cover: lastExport.cover || null, cuts: lastExport.cuts || null }) : undefined}>
          <div className="vd-top">
            {intro ? (
              <Panel title={t('common.scenes')} width={272} resizable min={200} max={420}>
                <ScenesPanel
                  doc={doc}
                  current={currentScene?.id || null}
                  speed={doc.intro.prompter?.speed || 140}
                  onPick={pickScene}
                  onRecord={(id) => { stop(); setSceneId(id); setSceneRecord(id); }}
                  onLayout={(id, l) => sceneEdit(t('common.layout'), (d) => setLayout(d, id, l))}
                  onMove={(id, by) => sceneEdit(t('video.move-scene'), (d) => moveScene(d, id, by))}
                  onRemove={(id) => { sceneEdit(t('common.remove-scene'), (d) => removeScene(d, id)); setSceneId(null); }}
                  onAdd={(l) => { let made = null; sceneEdit(t('common.add-scene'), (d) => { const r = addScene(d, l, { after: currentScene?.id || null }); made = r.id; return r.doc; }); if (made) setSceneId(made); }}
                  onChange={(id, change, group) => sceneEdit(t('video.scene'), (d) => updateScene(d, id, change), group)}
                  onUseTake={(id, takeId) => sceneEdit(t('video.use-take'), (d) => useTake(d, id, takeId))}
                  onBrand={() => setBrandOpen(true)}
                />
              </Panel>
            ) : null}
            {intro ? null : panels.library ? (
              <Panel title={t('video.library')} name="video-library" width={260} resizable min={200} max={460} actions={<Button icon="chevronLeft" label="" title={t('video.fold-library-away')} className="vd-fold-library" onClick={() => setPanel({ library: false })} />}>
                <Library
                  doc={doc}
                  media={media}
                  tab={panels.tab}
                  setTab={(k) => setPanel({ tab: k })}
                  onAddSource={(url, where) => addFiles([url], { where })}
                  onAddFiles={() => insertMedia('end')}
                  onTitle={(p) => cmds[`insert.title.${p}`]?.run()}
                  onGraphic={addGraphicHere}
                  onQuick={addQuick}
                  onEffect={addEffect}
                  audio={{ list: audioList, fetching: audioFetching, onAddFiles: audioAddFiles, onAddAddress: audioAddAddress, onSound: audioSound, onAdd: audioAdd, onRemove: audioRemove, onCancel: audioCancel }}
                />
              </Panel>
            ) : (
              <div className="vd-panel-rail">
                <button type="button" className="vd-open-library" onClick={() => setPanel({ library: true })}><Icon name="chevronRight" size={14} />{t('video.library')}</button>
              </div>
            )}
            <div className="vd-monitor">
              {hasClips ? (
                <Stage
                  plan={plan}
                  time={time}
                  selected={selected}
                  onSelect={setSelected}
                  canvasRef={canvasRef}
                  paintTick={paintTick}
                  isLocked={tallShown ? () => true : laneLocked}
                  onBegin={(label) => { dragBase.current = docRef.current; dragTime.current = timeRef.current; beginLive(label); }}
                  onMove={(id, dx, dy) => {
                    const base = dragBase.current || docRef.current;
                    const at = dragTime.current;
                    const ids = new Set(withPartners(base, [id]));
                    // From where each stands at the playhead: a clip that moves is dragged from there, and its point is set there.
                    const moved = (p) => {
                      const local = at - p.timing.start;
                      return changedAt(p, at, { fx: Math.round((motionValue(p, 'fx', local) + dx) * 10000) / 10000, fy: Math.round((motionValue(p, 'fy', local) + dy) * 10000) / 10000 });
                    };
                    live({ ...base, patches: base.patches.map((p) => (ids.has(p.id) && standsInBox(p) ? moved(p) : p)) });
                  }}
                  onLive={(id, change) => {
                    const base = dragBase.current || docRef.current;
                    live({ ...base, patches: base.patches.map((p) => (p.id === id ? changedAt(p, dragTime.current, change) : p)) });
                  }}
                />
              ) : (
                <div className="vd-stage">
                  <Empty icon="video" title={t('video.start-a-video')}>
                    {reason || t('video.add-videos-sound')}
                    <span className="vd-start-actions">
                      <Button primary icon="plus" label={t('video.add-media')} onClick={insertMedia} />
                      {online ? null : <Button icon="record" label={t('video.record')} className="vd-start-record" onClick={() => setRecordOpen('picture')} />}
                      {online ? null : <Button icon="mic" label={t('video.record-voice')} className="vd-start-voice" onClick={() => setRecordOpen('voice')} />}
                    </span>
                    {intro ? null : (
                      <span className="vd-starters" role="group" aria-label={t('video.start-from')}>
                        <span className="vd-starters-head">{t('video.or-start-from')}</span>
                        {STARTERS.map((s) => (
                          <button key={s.key} type="button" className="vd-starter" data-key={s.key} data-tip={`${STARTER_NAMES()[s.key]}: ${STARTER_LINES()[s.key]}`} onClick={() => startStarter(s.key)}>
                            <Icon name={STARTER_ICONS[s.key]} size={18} />
                            <span>{STARTER_NAMES()[s.key]}</span>
                          </button>
                        ))}
                      </span>
                    )}
                    {intro ? null : <RecentFiles shell={shell} app="video" open={false} embedded />}
                  </Empty>
                </div>
              )}
              <div className="vd-transport">
                <Button icon="skipBack" title={t('video.go-to-start')} onClick={() => { stop(); seek(0); }} />
                <Button icon="chevronLeft" title={t('video.previous-frame')} onClick={() => stepFrames(-1)} />
                <Button className="vd-play" icon={playing ? 'pause' : 'play'} title={playing ? t('common.pause') : t('common.play')} disabled={!hasClips} onClick={toggle} />
                <Button icon="chevronRight" title={t('video.next-frame')} onClick={() => stepFrames(1)} />
                <Button icon="skipForward" title={t('video.go-to-end')} onClick={() => { stop(); seek(duration); }} />
                <span className="vd-time">{timecode(time)}</span>
                <PlayMeter playback={playback} playing={playing} />
                <span className="vd-scrub-wrap">
                  <input
                    className="vd-scrub"
                    type="range"
                    min={0}
                    max={duration || 0}
                    step={0.01}
                    value={Math.min(time, duration || 0)}
                    aria-label={t('video.playhead')}
                    onChange={(e) => { stop(); seek(Number(e.target.value)); }}
                  />
                  {doc.range && duration ? (
                    <ScrubRange
                      range={doc.range}
                      duration={duration}
                      onBegin={beginLive}
                      onMove={(edge, at, base) => live(setRange(base, edge === 'in' ? { in: Math.min(at, base.range.out - 0.1) } : { out: Math.max(at, base.range.in + 0.1) }))}
                      docRef={docRef}
                    />
                  ) : null}
                </span>
                <span className="vd-time total">{timecode(duration)}</span>
              </div>
            </div>
            {panels.properties ? (
              <Panel title={t('common.properties')} width={286} right resizable actions={<Button icon="chevronRight" label="" title={t('video.fold-properties-away')} className="vd-fold-properties" onClick={() => setPanel({ properties: false })} />}>
                <Inspector
                  doc={doc} selected={selected} edit={edit} onSeek={seek} missing={missing} kindName={kindName} time={time}
                  pickPicture={pickPicture} brandLogo={brand.logo?.url || doc.intro?.brand?.logo?.url || null}
                  toSource={pointOnPicture}
                  textOut={textOut}
                  renderSpoken={(clip, Row) => !worksHere('speech', 'say') ? null : <SpokenLines key={clip.id} shell={shell} doc={doc} clip={clip} edit={edit} madeFolder={madeFolder} media={media} toast={toast} Row={Row} />}
                />
              </Panel>
            ) : (
              <div className="vd-panel-rail right">
                <button type="button" className="vd-open-properties" onClick={() => setPanel({ properties: true })}><Icon name="chevronLeft" size={14} />{t('common.properties')}</button>
              </div>
            )}
          </div>
          <div
            className="vd-split"
            role="separator"
            aria-orientation="horizontal"
            aria-label={t('video.preview-and-timeline')}
            aria-valuemin={0}
            aria-valuemax={100}
            aria-valuenow={Math.round(timelineShare * 100)}
            tabIndex={0}
            data-tip={t('video.preview-timeline-drag')}
            onPointerDown={startSplit}
            onDoubleClick={resetSplit}
            onKeyDown={splitKey}
          />
          <div className="vd-timeline" style={{ height: timelineH }}>
            <Timeline
              doc={doc}
              time={time}
              pps={pps}
              setPps={setPps}
              selected={selected}
              onSelect={(ids) => setSelected(ids)}
              onSeek={(at) => { if (playback.current) restartRef.current?.(at); else seek(at); }}
              onBegin={beginLive}
              onLive={live}
              onLane={onLane}
              media={media}
              mediaVersion={mediaVersion}
              playing={playing}
              missing={missing}
              follow={follow}
              onContext={openClipMenu}
            />
          </div>
        </div>
      </Content>
      {contextMenu.node}
      {exportOpen ? <ExportDialog doc={doc} initialPreset={lastPreset} coverAt={time} onClose={() => setExportOpen(false)} onExport={runExport} /> : null}
      {sayAt !== null ? <SayDialog shell={shell} doc={doc} at={sayAt} edit={edit} madeFolder={madeFolder} media={media} toast={toast} onClose={() => setSayAt(null)} onPlaced={(ids) => { setSayAt(null); setSelected(ids.slice(0, 1)); setTab('clip'); }} /> : null}
      {brandOpen ? <BrandDialog shell={shell} brand={doc.intro?.brand || brand} onClose={() => setBrandOpen(false)} onSave={saveBrand} /> : null}
      {exporting ? <ExportProgress hidden={exporting.hidden} progress={exporting.progress} total={exporting.total} fast={exporting.fast} since={exporting.since} from={exporting.from} note={exporting.note} stalled={exporting.stalled} software={exporting.software} step={exporting.step} stepAt={exporting.stepAt} stepOf={exporting.stepOf} cut={exporting.cut || null} onCancel={() => exportAbort.current?.abort()} /> : null}
      <style>{CSS}</style>
      <style>{METER_CSS}</style>
      <style>{LIBRARY_CSS}</style>
      <style>{SPOKEN_CSS + VIDEO_SPOKEN_CSS}</style>
      {intro || brandOpen ? <style>{INTRO_CSS}</style> : null}
    </AppFrame>
  );
}
