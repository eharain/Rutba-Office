// Presentations (Presentation until 1.29).
//
// The slide you are looking at is drawn by the engine as SVG and sent here as
// one string. That sounds lazy and is the opposite: the same renderer produces
// the editor canvas, the sorter thumbnails and the printed page, so a slide
// cannot look one way while you edit it and another way when it is shown.
//
// Editing is direct: click a text box and type into it in place, drag it to
// move it. Each change is an operation on the deck in the backend, which
// rewrites one slide's XML and leaves every other part of the file alone.

import React, { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import { createReader } from '../read-aloud/reader.js';
import { offsetOfSelected } from '../read-aloud/start.js';
import { hasWords } from '@rutba/office-shell/speech-text';
import { ReadAloudBar } from '../read-aloud/bar.js';
import { Button, Icon, Spacer, Chip, Empty, Spinner, Panel, Content, Dialog, Field, Select, ZoomSlider, useToast, useMenu, useCommands, useWheelZoom, menuItems, t, tn, msg, language } from '@rutba/office-ui';
import { StartPage, START_PAGE_CSS, wantsStart } from '../start-page.js';
import { AppFrame, useAppMenu, pickOpen, pickSave, pickSaveTemplate, pickSaveOtherForm, otherFormLabel, useFileDrop, openInApp , useDirtyGuard, useWindowFile, askFileFree, arrangeWindows, openWindowMenu } from '../shell.js';
import { TemplateHelp } from '../template-help.js';
import { PrintDialog, defaultPrintOptions, paperToStartOn } from '../print.js';
import { usePasswordGate, openProtected, LockedAction, useProtection } from '../protect.js';
import { sayIfSetAside } from './set-aside.js';
import { SITE, APPS } from '@rutba/office-formats/registry';
import { frameHandles, frameBounds, rotateHandle, resizeTurned } from '@rutba/office-ui/turned-box';
import { RotationDialog } from '../rotation-dialog.js';
import Presenter, { nextShown } from './slides/presenter.js';
import SlidesRibbon from './slides/ribbon.js';
import { editInImage } from './edit-in-image.js';
import { ShowStage, TransitionPreview, AnimationPreview } from './slides/show.js';
import { describeTransition } from './slides/motion.js';
import { clickCount, pathPoints } from './slides/animate.js';
import { motionPath } from '@rutba/presentation/timing';
import { Markup } from '../markup.js';
import { RichEditor } from '../rich-editor.js';
import { withPlainText, resolveToggles } from '@rutba/ooxml/rich-runs';
import { DesignGallery, CustomColoursDialog, CustomFontsDialog, DESIGN_CSS } from '../design.js';
import { CommentsPane, markerSpots, personColour, COMMENTS_CSS, useCommentsRead } from './slides/comments.js';
import { SlideSizeDialog, SLIDE_SIZE_CSS, needsFitChoice } from './slides/slide-size.js';
import { useSlidesReview } from './slides/review.js';
import { EquationDialog, EQUATION_CSS } from '../equations.js';
import { SymbolDialog } from '../symbol-dialog.js';
import { SetUpShowDialog, SETUP_CSS } from './slides/setup.js';
import { LanguageDialog } from '@rutba/office-ui/proofing';
import { ActionDialog, ACTION_CSS } from './slides/action.js';
import { PhotoAlbumDialog, ALBUM_CSS } from './slides/album.js';
import { CustomShowsDialog, CUSTOM_SHOWS_CSS } from './slides/custom-shows.js';
import { HandoutSlots, HANDOUT_CSS } from './slides/handout.js';
import { StageMedia, MEDIA_CSS, MEDIA_FILES, posterFrame, fileSrc } from './slides/media.js';
import { useRecorderWindow } from '../recording/open-recorder.js';
import { placeTakes } from '@rutba/studio/recorder';
import { emptyProject } from '@rutba/studio/project';
import { writeRvid } from '@rutba/studio/rvid';
import { soundWav, soundFile } from './slides/sounds.js';
import { NarrationRecorder, RecordingBar, RecordAudioDialog, RECORD_CSS } from './slides/record.js';
import { ExportVideoDialog, EXPORT_VIDEO_CSS } from './slides/export-video.js';
import { ZoomDialog, ZOOM_CSS, zoomKind, slidePicture } from './slides/zoom.js';
import { withoutShapes } from './slides/svg-shapes.js';
import { copyAndSay } from '../copy-out.js';
import { worksHere } from '../place.js';
import { ObjectDialog, OBJECT_CSS, objectIcon, typeOfExt, appOfProgId } from '../object-insert.js';
import { SmartArtDialog, SMARTART_CSS } from '../smartart-dialog.js';
import { layoutSmartArt, itemsText } from '../smartart.js';
import { isNarration } from '@rutba/presentation/narration';
import { PATTERNS, patternDef } from '@rutba/presentation/patterns';
import { BEVELS, CAMERAS, DEPTHS } from '@rutba/presentation/shape3d';
import { InkSurface, RulerOverlay, INK_CSS, DEFAULT_PENS, PEN_COLOURS, PEN_WIDTHS, strokeLook, isInk, recognise, replayInk } from '../ink.js';
import { ScreenshotDialog } from '../screenshot.js';
import { IconsDialog, iconPng } from '../icons-insert.js';
import { QrDialog, qrOf } from '../qrcode.js';
import { PointsOverlay, POINTS_CSS } from './slides/points.js';
import { presetCommands, parsePath, fit as fitPath } from '@rutba/presentation/points';
import { CameoLayer, CameraRecorder, CAMEO_CSS } from './slides/cameo.js';
import { ChangesPane, CHANGES_CSS } from './slides/changes.js';
import { RevisionsPane, ReviewMarkers, REVISIONS_CSS } from './slides/revisions.js';
import { useShowInk } from './slides/show-ink.js';
import { useRedaction } from '../redact.js';
import { editItems } from '../edit-menu.js';
import { InspectDialog } from '../inspect.js';
import { compareFingerprints } from '@rutba/presentation/changes';
import { loadModelFile, modelDrawer, pngOf, urlOf, MODEL_PICTURE, DEFAULT_MODEL_VIEW } from '../model3d.js';

// The splits Move Split moves, marked while it is on — in shadows, so
// turning it on moves nothing by itself.
const SPLIT_CSS = `
.rw-panel:not(.right) { box-shadow: inset -2px 0 0 var(--accent); }
.sl-notes, .sl-notespage { box-shadow: inset 0 2px 0 var(--accent); }
`;

/**
 * One shape as it looks on its slide, cut out of the slide's drawing at twice
 * the size, as PNG bytes: what other programs paste for a copied shape.
 */
async function shapePicture(slide, size, shape) {
  const W = size?.width || 1280;
  const H = size?.height || 720;
  // Every other shape taken out; a group's own are drawn apart and say whose they are.
  const others = [...slide.svg.matchAll(/<g data-shape="([^"]*)"(?: data-groups="([^"]*)")?/g)]
    .filter(([, id, groups]) => id !== String(shape.id) && !(groups || '').split(' ').includes(String(shape.id)))
    .map(([, id]) => id);
  const g = shape.geometry || { x: 0, y: 0, w: W, h: H };
  const turn = ((g.rot || 0) * Math.PI) / 180;
  const w = Math.abs(g.w * Math.cos(turn)) + Math.abs(g.h * Math.sin(turn));
  const h = Math.abs(g.w * Math.sin(turn)) + Math.abs(g.h * Math.cos(turn));
  // A little room round it for its outline.
  const left = Math.max(0, g.x + g.w / 2 - w / 2 - 4);
  const top = Math.max(0, g.y + g.h / 2 - h / 2 - 4);
  const right = Math.min(W, g.x + g.w / 2 + w / 2 + 4);
  const bottom = Math.min(H, g.y + g.h / 2 + h / 2 + 4);
  const crop = { x: Math.round(left * 2), y: Math.round(top * 2), w: Math.max(1, Math.round((right - left) * 2)), h: Math.max(1, Math.round((bottom - top) * 2)) };
  return slidePicture(withoutShapes(slide.svg, others), W * 2, H * 2, { words: true, crop });
}

/** A rehearsal's time as a clock reads it: 0:07, 1:23, 1:02:05. */
function clockOf(ms) {
  const s = Math.max(0, Math.floor(ms / 1000));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const two = (n) => String(n).padStart(2, '0');
  return h ? `${h}:${two(m)}:${two(s % 60)}` : `${m}:${two(s % 60)}`;
}

const MONITOR_KEY = 'slides.monitor';
/** The Monitor button's words for a choice. */
function monitorLabel(choice, screens) {
  if (choice === 'primary') return t('slides.primary-monitor');
  const d = screens.find((s) => s.id === choice);
  return d ? d.name : t('common.automatic');
}

export default function Slides({ app, shell, boot }) {
  // A presenter window is the same app pointed at the same open document,
  // told to draw the speaker's side of it. It is a window rather than a panel
  // so it can live on the other screen, which is the whole point.
  const presenterFor = new URLSearchParams(location.search).get('presenter');
  const toast = useToast();
  const [doc, setDoc] = useState(null);
  const [model, setModel] = useState(null);
  const [index, setIndex] = useState(0);
  // Read Aloud (read-aloud/reader.js): this slide's words, its notes, or both.
  const readerRef = useRef(null);
  const [readState, setReadState] = useState(null);
  const reader = () => (readerRef.current ||= createReader({ shell, onState: setReadState }));
  useEffect(() => () => readerRef.current?.stop(), []);
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState(null);
  // A protected file whose Password dialog was cancelled: its name.
  const [lockedOut, setLockedOut] = useState(null);
  const gate = usePasswordGate();
  const [tab, setTab] = useState('home');
  /**
   * View → Slide Master: the master or layout on the stage (its part name),
   * or null in the ordinary views. Every edit made while it is set goes to
   * that part instead of a slide, and every slide on it follows.
   */
  const [masterPart, setMasterPart] = useState(null);
  const masterRef = useRef(null);
  masterRef.current = masterPart;
  /** Insert → Equation, or an equation double-clicked: { shape, initial, display } while the editor is open. */
  const [equationOpen, setEquationOpen] = useState(null);
  /** Review → the comment thread picked in the pane or on the stage, and a new one being written ({ shape }). */
  const [commentSel, setCommentSel] = useState(null);
  const [commentDraft, setCommentDraft] = useState(null);
  /** Slide Master → Rename: the part and the name it has now. */
  const [partRename, setPartRename] = useState(null);
  const [editing, setEditing] = useState(null);
  // Edit Points: the shape whose outline is being edited, the outline as it
  // stands (in the shape's box), whether it is filled, the point last moved.
  const [points, setPoints] = useState(null);
  // Where the caret last stood in a box's words. A ribbon press takes the
  // focus, which commits the edit and closes the editor before the press
  // lands; Insert → Symbol puts its character here and reopens the editor
  // with the caret just past it.
  const lastCaret = useRef(null);
  const caretAfterOpen = useRef(null);
  // The box editor (rich-editor.js), and the look of the words
  // chosen in it, which the ribbon shows while a box is being typed in.
  const richEditor = useRef(null);
  const [editFormat, setEditFormat] = useState(null);
  useEffect(() => {
    if (!editing) setEditFormat(null);
    caretAfterOpen.current = null;
  }, [editing]);
  const [symbolOpen, setSymbolOpen] = useState(false);
  const [actionOpen, setActionOpen] = useState(false);
  const [albumOpen, setAlbumOpen] = useState(false);
  const [customOpen, setCustomOpen] = useState(false);
  // Slide Show → Custom Slide Show, while one plays: its slides and where it is.
  const customRun = useRef(null);
  const [shotOpen, setShotOpen] = useState(false);
  // Draw: the tool in hand (null for Select), the pens, the Ruler, Ink to Shape, Draw with Touch, Hide Ink.
  const [ink, setInk] = useState({ tool: null, penId: 'pen', pens: DEFAULT_PENS, ruler: null, toShape: false, touch: true, hide: false });
  // Esc puts the pen down, as it does in PowerPoint.
  useEffect(() => {
    if (!ink.tool) return undefined;
    const onKey = (e) => { if (e.key === 'Escape') setInk((v) => ({ ...v, tool: null })); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [ink.tool]);
  // Record: the narration being recorded (the microphone, and the bar's clock), and Record Sound's box.
  const narrator = useRef(null);
  // Record pressed while the microphone is still opening is not a second
  // recording; and a window closed mid-recording turns the microphone off.
  const recordOpening = useRef(false);
  const slidesOpen = useRef(true);
  useEffect(() => () => {
    slidesOpen.current = false;
    narrator.current?.stop().catch(() => {});
    narrator.current = null;
  }, []);
  const [recording, setRecording] = useState(null);
  const [recordAudioOpen, setRecordAudioOpen] = useState(false);
  const [videoOpen, setVideoOpen] = useState(false);
  // Insert → Zoom: which box is open; in the show, the zoom to come back to and after which slide.
  const [zoomOpen, setZoomOpen] = useState(null);
  const [objectOpen, setObjectOpen] = useState(false);
  // Insert → SmartArt (or Convert to SmartArt, with the box it replaces): the box open.
  const [smartArt, setSmartArt] = useState(null);
  const zoomReturn = useRef(null);
  // The show's transition sound now playing — stopped by the next one, by Stop Previous Sound, or by the show ending.
  const showSound = useRef(null);
  // Screen Recording: choosing what to record, then recording it.
  const [recPick, setRecPick] = useState(false);
  // While Screen Recording runs, the take so far is kept as a recovery copy under this key.
  const recCopy = useRef(`slides-rec-${Date.now().toString(36)}`);
  // Insert > Screen Recording: the Recorder, for a slide (A7).
  useRecorderWindow(shell, recPick, {
    into: 'slide',
    onCancel: () => { setRecPick(false); shell.doc.dropCopy({ key: recCopy.current }).catch(() => {}); },
    onProgress: (takes) => {
            // A crash while recording leaves the take for the launcher to offer, in Video.
            const { doc: kept } = placeTakes(emptyProject(), takes.map((k) => ({ ...k, url: k.path, name: t('common.screen-recording') })), { unfinished: true });
            shell.doc.keepCopy({ key: recCopy.current, kind: 'video', name: t('common.screen-recording'), path: null, bytes: writeRvid(kept, {}) }).catch(() => {});
          },
    onDone: async ({ takes }) => {
            setRecPick(false);
            shell.doc.dropCopy({ key: recCopy.current }).catch(() => {});
            const clip = takes.find((k) => k.role === 'screen');
            if (clip) await placeMedia({ kind: 'video', path: clip.path, contentType: clip.contentType, name: `${t('slides.screen-recording-time', { time: new Date().toLocaleTimeString() })}.${clip.ext || 'webm'}` });
          },
  });

  const [iconsOpen, setIconsOpen] = useState(false);
  // Insert > QR Code: {} for a new one, { shape, initial } for one double-clicked.
  const [qrDialog, setQrDialog] = useState(null);
  // The slide the show was on before this one, for a "last slide viewed" action.
  const lastViewed = useRef(null);
  const [setupOpen, setSetupOpen] = useState(false);
  const [languageOpen, setLanguageOpen] = useState(null);
  /** The shape clipboard: one shape, copied in this window, pasted on any slide of it. */
  const [clip, setClip] = useState(null);
  /** The Format Painter, armed with a shape's look: its fill, its outline and its first run's font. */
  const [painter, setPainter] = useState(null);
  const [present, setPresent] = useState(false);
  // Read by the shortcuts: in a show Ctrl+P is the pen, as in PowerPoint, not Print.
  const presentRef = useRef(false);
  presentRef.current = present;
  // Slide Show → Rehearse Timings, while the rehearsal runs.
  const [rehearsing, setRehearsing] = useState(false);
  const [, setRehearseTick] = useState(0);
  const rehearse = useRef(null);
  // Slide Show → Monitor: the screen the show plays on — kept for this
  // computer, as PowerPoint keeps it, not in the file. 'automatic' takes
  // another screen than Presenter View's when it is open.
  const [monitor, setMonitor] = useState('automatic');
  const [monitorName, setMonitorName] = useState(t('common.automatic'));
  const monitorRef = useRef('automatic');
  monitorRef.current = monitor;
  const presenterOpen = useRef(false);
  const [notesOpen, setNotesOpen] = useState(false);
  /** The Header & Footer dialog, open with a box pre-ticked ('date' | 'number') or as it stands. */
  const [footerOpen, setFooterOpen] = useState(null);
  /** Home → Find (Ctrl+F) and Replace (Ctrl+H): the pane's own mode, or closed. */
  const [findOpen, setFindOpen] = useState(false);
  /** The shape the find pane's current hit is on, so the stage can mark it apart from a plain selection. */
  const [findHit, setFindHit] = useState(null);
  /** Insert → Link on the selected shape. */
  const [linkOpen, setLinkOpen] = useState(false);
  /** Design → Slide Size: the dialog, with the size it starts from ({ start }), or null. */
  const [sizeDialog, setSizeDialog] = useState(null);
  /** Arrange → Rotate → More Rotation Options…: the shape's angle as it was, or null. */
  const [rotationOpen, setRotationOpen] = useState(null);
  /** The chart data dialog: the id of the chart shape it is editing, or null. */
  const [chartDataOpen, setChartDataOpen] = useState(null);
  /** Home → Section → Rename: the section (by index) and the name it has now. */
  const [sectionRename, setSectionRename] = useState(null);
  /** A shape to select once the slide a match is on has been shown. */
  const pendingSelect = useRef(null);
  const [blank, setBlank] = useState(false);
  /** Transitions → Preview (and the preview a gallery pick plays): a fresh key per run, or null. */
  const [preview, setPreview] = useState(null);
  /** Where the show is on a slide: how many of its clicks have played. */
  const [showStep, setShowStep] = useState({ index: 0, value: 0 });
  /** The show at rest — transition over, the group that was playing done — which is when After starts counting. */
  const [settled, setSettled] = useState(null);
  /** The show's stage, for finishing whatever moves when a click comes mid-animation. */
  const showControl = useRef(null);
  /** The Animations tab's current effect (its index in the slide's list), when one was picked from the pane or a badge. */
  const [animSel, setAnimSel] = useState(null);
  // Record with the camera: the camera's recorder while a recording with a cameo runs.
  const cameraRec = useRef(null);
  // Review → Show Changes: what is different since the deck was last open here (`{ first }` the first time).
  const [deckChanges, setDeckChanges] = useState(null);
  // Insert → 3D Models: each model read and its pictures decoded once (by its slide and shape), and the turn under way by the handle.
  const drawersRef = useRef(new Map());
  const [turn, setTurn] = useState(null);
  /** The Animation Painter, armed with a shape's effects to put on the next shape clicked. */
  const [animPainter, setAnimPainter] = useState(null);
  // Set when a presenter window is driving, so this one follows rather than leads.
  const [led, setLed] = useState(false);
  /** Insert → Shapes: the shape chosen, waiting to be drawn on the slide by a drag (or put down by a click). */
  const [placing, setPlacing] = useState(null);
  /** The Design Idea last applied: its slide, the deck's version just after, and which idea. */
  const ideaRef = useRef(null);
  const ledRef = useRef(false);
  ledRef.current = led;
  /**
   * How the deck is shown. None of it is in the file: the view mode, the
   * rulers, gridlines and guides, whether the notes strip shows, a zoom
   * level (null fits the window), and the colour/greyscale tone.
   */
  const [view, setView] = useState({ mode: 'normal', ruler: false, gridlines: false, guides: false, notes: true, zoom: null, tone: 'colour', pane: null, railWidth: 196, notesHeight: null });
  const patchView = useCallback((patch) => setView((v) => ({ ...v, ...(typeof patch === 'function' ? patch(v) : patch) })), []);
  // View → Move Split: while on, the arrow keys move the splits — the slide
  // pane's edge and the top of the notes — and Enter or Esc puts it away.
  const [splitting, setSplitting] = useState(false);
  useEffect(() => {
    if (!splitting) return undefined;
    const onKey = (e) => {
      if (e.key === 'Enter' || e.key === 'Escape') setSplitting(false);
      else if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
        // From the width the pane has now — it may have been dragged since.
        const rail = document.querySelector('.rw-panel:not(.right)');
        const from = rail?.offsetWidth || view.railWidth || 196;
        patchView({ railWidth: Math.max(160, Math.min(640, from + (e.key === 'ArrowRight' ? 16 : -16))) });
      } else if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
        const notes = document.querySelector('.sl-notes, .sl-notespage');
        const from = notes?.offsetHeight || 110;
        patchView({ notesHeight: Math.max(48, Math.min(480, from + (e.key === 'ArrowUp' ? 16 : -16))) });
      } else return;
      e.preventDefault();
      e.stopPropagation();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [splitting, view.railWidth, patchView]);
  // The selection — Shift+click or Ctrl+click adds or removes a shape, a
  // click on empty stage clears it. `selectedIds[0]` is the primary — the
  // one the Font and Paragraph groups act on, and what a plain click always
  // replaces the whole selection with — so every existing read of a single
  // "selected" shape keeps working unchanged for a single selection.
  const [selectedIds, setSelectedIds] = useState([]);
  const selected = selectedIds[0] ?? null;
  // Table Design goes when the table it formats is no longer selected.
  const tableSelected = Boolean(model?.slide?.shapes?.find((s) => s.id === selected)?.kind === 'table');
  useEffect(() => { if (tab === 'tableDesign' && !tableSelected) setTab('home'); }, [tab, tableSelected]);
  const setSelected = useCallback((id) => setSelectedIds(id == null ? [] : [id]), []);
  const toggleSelected = useCallback(
    (id) => setSelectedIds((prev) => (prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id])),
    []
  );
  // A drag in progress on the stage: the shape, whether it is moved,
  // resized (and by which handle) or rotated, and the box it has been
  // dragged to, in slide units. The engine is told once, on release.
  const [drag, setDrag] = useState(null);
  // A multi-shape drag: every selected shape's id and the box it has been
  // dragged to, so the whole selection moves together as one gesture.
  const [groupDrag, setGroupDrag] = useState(null);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  /** Design → a gallery open under its button: { kind, anchor }, or null. */
  const [designOpen, setDesignOpen] = useState(null);
  /** Design → Colours → Customise Colours, and Fonts → Customise Fonts: open with the design as it stands. */
  const [customColours, setCustomColours] = useState(null);
  const [customFonts, setCustomFonts] = useState(null);
  /** The Design tab's own strips: a few themes and the four variants, drawn on this slide. */
  const [designStrip, setDesignStrip] = useState(null);
  const [printing, setPrinting] = useState(false);
  // Reading View: the show in this window, without going full screen.
  const [reading, setReading] = useState(false);
  const stageRef = useRef(null);
  const dragRef = useRef(null);
  // The box a drag left a shape at stays on the stage until the redrawn
  // slide comes back from the document thread. Cleared on release, it showed
  // the shape at its old place for a moment and then at the new one, a
  // flicker on every move, resize and turn. Each gesture takes a number, so
  // a drag started before the last one's slide returns is never cleared by it.
  const dragGen = useRef(0);
  const settleDrag = (clear, pending) => {
    const gen = dragGen.current;
    Promise.resolve(pending).finally(() => { if (dragGen.current === gen) clear(null); });
  };
  // A shape newly selected — Insert → Picture or Shapes selects what it put
  // in — gives the stage the keyboard, so Delete takes it out at once, as in
  // PowerPoint; unless someone is typing in a field, which keeps it.
  useEffect(() => {
    if (!selectedIds.length || !stageRef.current) return;
    const active = document.activeElement;
    if (active && active !== document.body && (/^(INPUT|TEXTAREA|SELECT)$/.test(active.tagName) || active.isContentEditable)) return;
    if (!stageRef.current.contains(active)) stageRef.current.focus({ preventScroll: true });
  }, [selectedIds]);
  const actRef = useRef(null);

  /**
   * A press on a shape or a handle starts a drag: the pointer's travel,
   * divided by the stage's scale, moves the box or resizes it — a corner
   * keeps a picture's proportions, Shift keeps any shape's. The box follows
   * the pointer as a dashed outline; the engine is told once, on release.
   */
  const startDrag = (e, shape, kind, handle = null) => {
    if (e.button !== 0 || !shape.geometry) return;
    e.preventDefault();
    e.stopPropagation();
    // The press is kept from moving the focus, so the stage takes it here:
    // Delete, the arrows and Escape then reach the shape just picked.
    stageRef.current?.focus({ preventScroll: true });
    const g0 = { ...shape.geometry };
    const s = dragRef.current?.scale ?? 1;
    const x0 = e.clientX;
    const y0 = e.clientY;
    let moved = false;
    let g = g0;
    dragGen.current += 1;
    setSelected(shape.id);
    const move = (ev) => {
      const dx = (ev.clientX - x0) / s;
      const dy = (ev.clientY - y0) / s;
      if (!moved && Math.abs(ev.clientX - x0) < 2 && Math.abs(ev.clientY - y0) < 2) return;
      moved = true;
      // A turned shape resizes along its own sides, the opposite handle staying put on the slide.
      g = kind === 'move' ? { ...g0, x: g0.x + dx, y: g0.y + dy } : { ...g0, ...resized(g0, handle, dx, dy, ev.shiftKey || shape.kind === 'picture') };
      setDrag({ id: shape.id, kind, handle, g });
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (moved) settleDrag(setDrag, actRef.current?.('dragEnd', { id: shape.id, g }));
      else setDrag(null);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  /**
   * A press on a shape that is one of several selected moves the whole
   * selection together; pressing one that is not (or when only one thing is
   * selected) falls back to the single-shape drag above, which is also what
   * selects it. Released, one `setGeometry` per shape goes in a single
   * `apply` call, so the redraw and the undo step are one.
   */
  const startGroupDrag = (e, shape) => {
    if (e.button !== 0 || !shape.geometry) return;
    const ids = selectedIds.includes(shape.id) && selectedIds.length > 1 ? selectedIds : null;
    if (!ids) {
      startDrag(e, shape, 'move');
      return;
    }
    e.preventDefault();
    e.stopPropagation();
    stageRef.current?.focus({ preventScroll: true });
    const g0s = new Map(ids.map((id) => [id, slide?.shapes?.find((s) => s.id === id)?.geometry]).filter(([, g]) => g).map(([id, g]) => [id, { ...g }]));
    const s = dragRef.current?.scale ?? 1;
    const x0 = e.clientX;
    const y0 = e.clientY;
    let moved = false;
    let boxes = g0s;
    dragGen.current += 1;
    const move = (ev) => {
      const dx = (ev.clientX - x0) / s;
      const dy = (ev.clientY - y0) / s;
      if (!moved && Math.abs(ev.clientX - x0) < 2 && Math.abs(ev.clientY - y0) < 2) return;
      moved = true;
      const next = new Map();
      for (const [id, g0] of g0s) next.set(id, { ...g0, x: g0.x + dx, y: g0.y + dy });
      boxes = next;
      setGroupDrag({ ids, boxes: next });
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (moved) settleDrag(setGroupDrag, actRef.current?.('groupDragEnd', { boxes }));
      else setGroupDrag(null);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  /**
   * The rotation handle above the selection: drag turns the shape about its
   * own centre, Shift snaps to 15° — the same step Alt+Left/Alt+Right nudge
   * by by from the keyboard. The handle itself orbits the shape as it turns
   * (see its own position below), so its on-screen position at the moment
   * of the press already stands for the shape's current angle; only the
   * *change* in the mouse's angle around the shape's true centre is added
   * to it, which is why the small mismatch between the pointer and the
   * handle's exact pixel does not throw the result off.
   */
  const startRotate = (e, shape) => {
    if (e.button !== 0 || !shape.geometry) return;
    e.preventDefault();
    e.stopPropagation();
    const g = shape.geometry;
    const scale = dragRef.current?.scale ?? 1;
    const offSlidePx = ROTATE_HANDLE_GAP + g.h / 2;
    const handleRect = e.currentTarget.getBoundingClientRect();
    const handleX = (handleRect.left + handleRect.right) / 2;
    const handleY = (handleRect.top + handleRect.bottom) / 2;
    const rad0 = ((g.rot || 0) * Math.PI) / 180;
    // The handle's own formula, inverted, recovers the shape's true centre
    // in screen pixels whatever the shape's current rotation already is.
    const cxScreen = handleX - offSlidePx * scale * Math.sin(rad0);
    const cyScreen = handleY + offSlidePx * scale * Math.cos(rad0);
    const startAngle = Math.atan2(e.clientY - cyScreen, e.clientX - cxScreen);
    const rot0 = g.rot || 0;
    let rot = rot0;
    dragGen.current += 1;
    const move = (ev) => {
      const angle = Math.atan2(ev.clientY - cyScreen, ev.clientX - cxScreen);
      let deg = rot0 + ((angle - startAngle) * 180) / Math.PI;
      if (ev.shiftKey) deg = Math.round(deg / 15) * 15;
      rot = ((deg % 360) + 360) % 360;
      setDrag({ id: shape.id, kind: 'rotate', g: { ...g, rot } });
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      settleDrag(setDrag, actRef.current?.('rotateEnd', { id: shape.id, rot }));
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  // The slide is drawn at its own size and scaled to fit the stage, the way
  // PowerPoint's "Fit to Window" does — a 1280-px slide in a 1000-px stage
  // used to run off the right edge, logo and all. Re-measured on resize.
  const [fit, setFit] = useState(1);
  useEffect(() => {
    const el = stageRef.current;
    if (!el || !model?.size) return undefined;
    const measure = () => {
      // A stage taken off the page (the show replaces the editor) measures
      // nothing: keep the fit it had rather than jump to 100%.
      if (!el.isConnected || !el.clientWidth) return;
      const w = el.clientWidth - 44;
      const h = el.clientHeight - 44;
      const scale = Math.min(1, w / model.size.width, h / model.size.height);
      setFit(Number.isFinite(scale) && scale > 0 ? Math.round(scale * 1000) / 1000 : 1);
    };
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, [model?.size?.width, model?.size?.height, busy, present]);
  const menu = useMenu();
  const openFileRef = useRef(null);
  // File → Info: the Protect Presentation card and Encrypt with Password.
  // File → Info → Check for Issues: Inspect Presentation (inspect.js) and Check Accessibility.
  const [inspecting, setInspecting] = useState(false);
  const reviewRef = useRef(null);
  const protection = useProtection({
    app: 'slides', shell, doc, setDoc, toast,
    issues: [
      { id: 'inspect', icon: 'find', label: t('common.inspect-presentation'), detail: t('slides.check-presentation'), run: () => setInspecting(true) },
      { id: 'a11y', icon: 'shield', label: t('common.check-accessibility'), detail: t('slides.check-presentation-content'), run: () => reviewRef.current?.openAccessibility?.() },
    ],
  });
  // File → Save as Template, from the menu made before `save` is.
  const saveRef = useRef(null);
  const appMenu = useAppMenu({ shell, appKey: 'slides', onNew: () => shell.win.create({ app: 'slides' }), onOpen: () => openFileRef.current?.(), saveAs: doc && !presenterFor ? [{ label: t('common.save-as-4'), icon: 'save', key: 'Ctrl+Shift+S', run: () => saveRef.current?.(true) }, { label: otherFormLabel('slides', doc), icon: 'save', run: async () => { const picked = await pickSaveOtherForm(shell, 'slides', doc); if (picked) saveRef.current?.(true, picked.target, picked.conformance); } }, { label: t('common.save-as-template'), icon: 'save', run: async () => { const target = await pickSaveTemplate(shell, 'slides', doc?.name); if (target) saveRef.current?.(true, target); } }] : null, own: doc && !presenterFor ? [protection.menuItem].filter(Boolean) : [] });

  const load = useCallback(
    async (next = index) => {
      if (!doc) return;
      const m = await shell.doc.model({ id: doc.id, slide: next, width: 1280, master: masterRef.current });
      setModel(m);
    },
    [doc, index, shell, masterPart]
  );

  // The thumbnails the model left out arrive after the first paint, a few at
  // a time: a nineteen-slide deck shows its slide before its sidebar is
  // complete rather than after. A slide whose thumbnail is missing shows its
  // title until then.
  const missingThumbs = model?.outline ? model.outline.filter((o) => o.thumbnail == null).length : 0;
  useEffect(() => {
    if (!doc || !missingThumbs) return undefined;
    let alive = true;
    (async () => {
      const missing = (model?.outline || []).filter((o) => o.thumbnail == null).map((o) => o.index);
      for (let at = 0; at < missing.length && alive; at += 4) {
        let got = {};
        try {
          got = await shell.doc.thumbnails({ id: doc.id, indexes: missing.slice(at, at + 4) });
        } catch {
          return;
        }
        if (!alive) return;
        setModel((m) => {
          if (!m?.outline) return m;
          let changed = false;
          const outline = m.outline.map((o) => {
            if (o.thumbnail == null && got[o.index]) {
              changed = true;
              return { ...o, thumbnail: got[o.index] };
            }
            return o;
          });
          return changed ? { ...m, outline } : m;
        });
      }
    })();
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [doc?.id, missingThumbs, shell]);


  const apply = useCallback(
    async (...ops) => {
      if (!doc) return;
      try {
        // Slide Master view: an edit meant for "this slide" goes to the
        // master or layout on the stage; what only a slide can take is refused.
        const target = masterRef.current;
        if (target) {
          const refused = ops.find((op) => MASTER_REFUSED.has(op.op));
          if (refused) {
            toast(t('slides.works-slides-close'), { ms: 3200 });
            return null;
          }
          ops = ops.map((op) => (typeof op.slide === 'number' ? { ...op, slide: target } : op));
        }
        const next = await shell.doc.apply({ id: doc.id, ops, slide: index, width: 1280, master: target });
        setDoc(next);
        setModel(next.model);
        // Returned, not swallowed: adding a slide needs to know which one it
        // got so it can select it.
        return next;
      } catch (err) {
        toast(err.message, { tone: 'bad' });
        return null;
      }
    },
    [doc, index, shell, toast]
  );

  /**
   * A video's or a sound's bytes on the current slide, in the middle — a
   * video at its own shape (six tenths of the slide at most) with its
   * poster frame, a sound as a speaker — and selected.
   */
  const placeMedia = useCallback(async ({ kind, bytes, path, contentType, name }) => {
    const W = model?.size?.width || 1280;
    const H = model?.size?.height || 720;
    let poster;
    let w = 48;
    let h = 48;
    if (kind === 'video') {
      // A recording in a scratch file is drawn from the file; the deck takes the file whole.
      const frame = await posterFrame(path ? fileSrc(path) : bytes, contentType);
      poster = frame.png;
      const scale = Math.min((W * 0.6) / frame.width, (H * 0.6) / frame.height, 1);
      w = Math.max(32, Math.round(frame.width * scale));
      h = Math.max(18, Math.round(frame.height * scale));
      if (!frame.decoded) toast(t('slides.video-plays-power'), { ms: 4500 });
    } else {
      poster = await iconPng('volume', '#3b3f46', 192);
    }
    const next = await apply({ op: 'addMedia', slide: index, kind, ...(path ? { path } : { data: bytes }), contentType, poster, name, x: Math.round((W - w) / 2), y: Math.round((H - h) / 2), w, h });
    const added = next?.model?.slide?.shapes?.slice(-1)[0];
    if (added) setSelected(added.id);
  }, [apply, index, model?.size?.width, model?.size?.height, toast]);

  /** Insert → Video → This Device and Audio → Audio on My PC: a file from this computer, placed as above. */
  const insertMedia = useCallback(async (kind) => {
    const types = MEDIA_FILES[kind];
    const [file] = await shell.dialog.open({
      title: kind === 'video' ? t('slides.insert-video') : t('slides.insert-audio'),
      filters: [{ name: kind === 'video' ? t('common.videos') : t('common.audio'), extensions: Object.keys(types) }],
    });
    if (!file) return;
    const { bytes, stat } = await shell.fs.read({ path: file });
    const ext = String(stat?.ext || file.split('.').pop()).replace('.', '').toLowerCase();
    const contentType = types[ext];
    if (!contentType) { toast(kind === 'video' ? t('slides.ext-file-not-video', { ext }) : t('slides.ext-file-not', { ext }), { ms: 3500 }); return; }
    await placeMedia({ kind, bytes, contentType, name: stat?.name || file.split(/[\\/]/).pop() });
  }, [shell, toast, placeMedia]);

  /**
   * A picture from this device onto the current slide. The service reads the
   * size out of the picture's own header and fits it to the slide; what comes
   * back is selected, so Arrange and Delete act on it at once.
   */

  /** A 3D model's drawer: its .glb fetched from the document once, read and its pictures decoded. */
  const drawerFor = useCallback(async (shape) => {
    const key = `${index}:${shape.id}`;
    if (drawersRef.current.has(key)) return drawersRef.current.get(key);
    const next = await shell.doc.apply({ id: doc.id, ops: [{ op: 'model3dSource', slide: index, shape: shape.id }], slide: index, width: 1280 });
    const src = JSON.parse(next.opResult || 'null');
    if (!src?.data) throw new Error(t('common.not-3d-model'));
    const bin = atob(src.data);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const drawer = await modelDrawer(bytes);
    drawersRef.current.set(key, drawer);
    return drawer;
  }, [doc?.id, index, shell]);

  /**
   * The 3D model's turn handle: a drag across it turns the model about its
   * upright, a drag up or down tips it, drawn small while the pointer moves
   * and drawn properly where it is let go.
   */
  const startTurn = useCallback(async (e, shape) => {
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX;
    const y0 = e.clientY;
    const was = shape.model3d?.view || {};
    let view = { yaw: was.yaw || 0, pitch: was.pitch || 0, roll: was.roll || 0 };
    let drawer = null;
    try { drawer = await drawerFor(shape); } catch (err) { toast(String(err?.message || err), { tone: 'warn' }); return; }
    const g = shape.geometry;
    const k = Math.min(1, 360 / Math.max(g.w, g.h));
    let frame = 0;
    const paint = () => {
      frame = 0;
      setTurn({ id: shape.id, view, url: urlOf(drawer.draw({ view, width: Math.max(1, Math.round(g.w * k)), height: Math.max(1, Math.round(g.h * k)), samples: 1 })) });
    };
    const move = (ev) => {
      const yaw = (was.yaw || 0) + (ev.clientX - x0) * 0.5;
      const pitch = Math.max(-90, Math.min(90, (was.pitch || 0) + (ev.clientY - y0) * 0.5));
      view = { yaw: Math.round((((yaw % 360) + 540) % 360 - 180) * 10) / 10, pitch: Math.round(pitch * 10) / 10, roll: was.roll || 0 };
      if (!frame) frame = requestAnimationFrame(paint);
    };
    const up = async () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (frame) cancelAnimationFrame(frame);
      if (view.yaw !== (was.yaw || 0) || view.pitch !== (was.pitch || 0)) await actRef.current?.('model3dView', { shape: shape.id, view });
      setTurn(null);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    paint();
  }, [drawerFor, toast]);

  const insertPicture = useCallback(async () => {
    const [file] = await shell.dialog.open({
      title: t('common.insert-picture'),
      filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp'] }],
    });
    if (!file) return;
    const { bytes, stat } = await shell.fs.read({ path: file });
    const ext = String(stat?.ext || file.split('.').pop()).replace('.', '').toLowerCase();
    const contentType = { png: 'image/png', gif: 'image/gif', bmp: 'image/bmp' }[ext] || 'image/jpeg';
    const next = await apply({ op: 'addPicture', slide: index, name: stat?.name || file.split(/[\/]/).pop(), contentType, data: bytes });
    const added = next?.model?.slide?.shapes?.slice(-1)[0];
    if (added) setSelected(added.id);
  }, [shell, apply, index]);


  // The entry page: New, the starter templates and this app's recent files.
  const [startPage] = useState(wantsStart);
  useEffect(() => {
    // Opened as the app with nothing asked of it: the entry page, and no document yet.
    if (startPage) return undefined;
    const template = new URLSearchParams(location.search).get('template');
    // A template of one's own from File → New: a new deck made from it.
    const templateFile = new URLSearchParams(location.search).get('templateFile');
    const run = async () => {
      setBusy(true);
      try {
        const recover = new URLSearchParams(location.search).get('recover');
        // Insert → Photo Album: the album is a session already, made for
        // this window to take over.
        const adopt = new URLSearchParams(location.search).get('session');
        // A password-protected file (or the encrypted copy of one) asks
        // for its password in this window before anything opens.
        const opened = adopt
          ? await shell.doc.adopt({ id: adopt })
          : recover
          ? await openProtected((password) => shell.doc.recover({ file: recover, password }), gate)
          : boot.file
            ? await openProtected((password) => shell.doc.open({ path: boot.file, kind: 'deck', width: 1280, password }), gate)
            : templateFile
              ? await shell.doc.new({ kind: 'slides', templateFile })
            : await shell.doc.new({ kind: 'slides', template: template && template !== 'blank' ? template : 'deck' });
        if (recover) toast(t('common.recovered-unsaved-work'), { ms: 6000 });
        sayIfSetAside(opened, toast);
        setDoc(opened);
        setModel(opened.model);
        if (opened.path) shell.app.addRecent({ path: opened.path, app: 'slides' }).catch(() => {});
        // Review → Show Changes: compared with how this computer last saw the file.
        if (opened.path) noteSeen(opened, opened.path, { compare: true }).catch(() => {});
        // What saving will actually do, which is not one answer: a .md
        // opened here saves as .md, and an .rtf cannot be saved at all
        // until it is given a new name. Both used to be promised a .pptx.
        if (opened.converted?.from) {
          const was = opened.converted.from.toUpperCase();
          toast(
            opened.converted.writesBack
              ? t('common.opened-saving-writes', { was })
              : t('slides.opened-build-cannot', { was }),
            { ms: 5200 }
          );
        }
      } catch (err) {
        setError(err.message);
        if (err.locked) setLockedOut(err.locked);
      } finally {
        setBusy(false);
      }
    };
    run();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    load(index);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index, doc, masterPart]);

  // The Design tab's strips: this slide drawn in a few themes and in the
  // four variants — fetched while the tab is up, again after each change.
  useEffect(() => {
    if (tab !== 'design' || !doc?.id || !model?.count) return undefined;
    let alive = true;
    const timer = setTimeout(async () => {
      try {
        const [themes, variants] = await Promise.all([
          shell.doc.deckDesign({ id: doc.id, slide: index, kind: 'themes', width: 80 }),
          shell.doc.deckDesign({ id: doc.id, slide: index, kind: 'variants', width: 80 }),
        ]);
        if (alive) setDesignStrip({ themes: themes?.items || [], variants: variants?.items || [] });
      } catch {
        /* the strip stays as it was */
      }
    }, 120);
    return () => { alive = false; clearTimeout(timer); };
  }, [tab, doc?.id, doc?.version, index, model?.count, shell]);

  // When a presenter window is driving, this one follows: the position lives
  // in the main process precisely so the two cannot disagree about it.
  useEffect(() => {
    const off = shell.on('present:state', (s) => {
      setLed(true);
      setBlank(Boolean(s.blank));
      if (typeof s.index === 'number') setIndex(s.index);
      // The click within the slide travels with it: the presenter's Next plays the next animation here.
      setShowStep((cur) => ({ index: typeof s.index === 'number' ? s.index : cur.index, value: typeof s.step === 'number' ? s.step : 0 }));
      if (s.running === false) setPresent(false);
      else if (s.running === true) setPresent(true);
    });
    return () => off?.();
  }, [shell]);

  /**
   * Review → Show Changes: the deck's fingerprint kept on this computer, by
   * its path — on opening, compared with the one kept last time first.
   */
  const noteSeen = useCallback(async (session, path, { compare = false } = {}) => {
    if (!session?.id || !path) return;
    const next = await shell.doc.apply({ id: session.id, ops: [{ op: 'deckFingerprint' }], slide: 0, width: 1280 });
    const fp = JSON.parse(next.opResult || 'null');
    if (!fp) return;
    const all = (await shell.store.get({ key: 'slides.seen', fallback: {} }).catch(() => ({}))) || {};
    const key = String(path).toLowerCase();
    if (compare) {
      const before = all[key]?.fp || null;
      if (!before) setDeckChanges({ first: true });
      else {
        const list = compareFingerprints(before, fp);
        setDeckChanges({ list, savedBy: fp.savedBy, saved: fp.saved });
        if (list.length) toast(fp.savedBy
          ? tn(list.length, 'slides.count-slide-different-since', { person: fp.savedBy })
          : tn(list.length, 'slides.count-slide-different'), { ms: 7000 });
      }
    }
    // The hundred decks seen most lately are remembered.
    all[key] = { fp, at: Date.now() };
    const kept = Object.entries(all).sort((a, b) => (b[1]?.at || 0) - (a[1]?.at || 0)).slice(0, 100);
    await shell.store.set({ key: 'slides.seen', value: Object.fromEntries(kept) }).catch(() => {});
  }, [shell, toast]);

  // The words of a box, a cell or the notes still being typed: a save takes them too, and the box
  // stays open under the caret, as PowerPoint leaves it (B220).
  const openWords = useRef(null);
  const notesBox = useRef(null);
  const [typingWords, setTypingWords] = useState(false);
  const [typingNotes, setTypingNotes] = useState(false);
  // The same words handed to the document service a moment after they are typed, for the recovery copy (B246).
  const held = useRef(false);
  const holdTimer = useRef(0);
  const holdNow = useRef(null);
  const holdSoon = useCallback(() => {
    if (!holdTimer.current) holdTimer.current = setTimeout(() => { holdTimer.current = 0; holdNow.current?.(); }, 200);
  }, []);
  // A box closed, or another one opened: its words are in the presentation, or given up.
  useEffect(() => holdSoon(), [editing, holdSoon]);
  const exportRef = useRef(null);
  const save = useCallback(
    async (as = false, given = null, conformance = null) => {
      if (!doc) return false;
      // Words the document would not take are not in the file: this is not a save.
      if ((await openWords.current?.()) === false) return false;
      let target = given || doc.path;
      if (!given && (as || !target)) {
        target = await pickSave(shell, 'slides', doc.path || doc.name, doc.conformance);
        // A cancelled Save As is not a save; the caller must know.
        if (!target) return false;
      }
      // A PDF chosen in Save As is made as File, Export makes one, and is a copy: the work stays unsaved (B214).
      if (/\.pdf$/i.test(target)) {
        await exportRef.current('pdf', null, target);
        return false;
      }
      try {
        if (target !== doc.path) await askFileFree(shell, target);
        // `conformance` is a Save As's choice of form; left out, the file keeps its own.
        const saved = await shell.doc.save({ id: doc.id, path: target, ...(conformance ? { conformance } : {}) });
        // Only a save that leaves the document in its file answers with the document: a PDF is a
        // copy made, and the window keeps its own file and its unsaved mark. The mark is the
        // service's own, so words typed while a slow save ran stay marked unsaved.
        if (saved.id) setDoc((d) => ({ ...d, ...saved }));
        shell.app.addRecent({ path: saved.path, app: 'slides' }).catch(() => {});
        // What was saved is what this computer has now seen.
        noteSeen(doc, saved.path).catch(() => {});
        toast(t('common.saved-name', { name: saved.path.split(/[\\/]/).pop() }), { tone: 'good' });
        // Once, as the window moves to a file that is not in Office's own format.
        if (saved.converted?.from && saved.path !== doc.path) toast(t('common.format-cannot-hold', { format: saved.converted.from.toUpperCase() }), { ms: 5200 });
        // The document has a password and the file just written holds none (B208).
        if (saved.noPassword) toast(t('common.format-cannot-hold-password', { format: saved.noPassword }), { ms: 6000 });
        // The question on closing shuts the window on true: after a copy alone the work is still unsaved (B211).
        // Changed while it was being written, it asks once more (B228).
        return saved.id ? (saved.dirty ? 'changed' : true) : false;
      } catch (err) {
        toast(err.message, { tone: 'bad' });
        return false;
      }
    },
    [doc, shell, toast, noteSeen]
  );
  saveRef.current = save;

  // Closing a window with unsaved work must ask, not discard.
  useWindowFile(shell, doc?.path);
  useDirtyGuard({ shell, dirty: doc?.dirty || (editing && typingWords) || typingNotes, name: doc?.name, onSave: () => save(false) });
  const openFile = useCallback(async () => {
    const file = await pickOpen(shell, 'slides');
    if (file) openInApp(shell, file, 'slides');
  }, [shell]);
  openFileRef.current = openFile;

  useFileDrop(useCallback((files) => files.forEach((f) => openInApp(shell, f, 'slides')), [shell]));

  /**
   * The Format Painter's second click: the armed look onto this shape — the
   * fill and outline into its own properties, the font onto every run of
   * its words — and the painter is put down, as PowerPoint's is after one.
   */
  const paintShape = useCallback(
    async (target) => {
      if (!painter) return;
      setPainter(null);
      if (!target || target.id === painter.from) return;
      const fill = painter.fill?.type === 'none' ? 'none' : painter.fill?.color ? painter.fill.color : null;
      const line = painter.line?.type === 'none' ? 'none' : painter.line?.color ? { color: painter.line.color, width: painter.line.width ?? 1, dash: painter.line.dash || null } : null;
      if (fill || line) await apply({ op: 'setShapeStyle', slide: index, shape: target.id, fill, line });
      if (painter.run && target.text) {
        const paragraphs = (target.text.paragraphs || []).map((p) => {
          const { runs, plain, ...props } = p;
          return { ...props, runs: (runs || []).map((r) => ({ ...r, ...painter.run, text: r.text })) };
        });
        await apply({ op: 'setText', slide: index, shape: target.id, paragraphs });
      }
      toast(t('slides.painted'), { ms: 1500 });
    },
    [apply, index, painter],
  );

  /**
   * A table cell's words, committed the same way a text box's are: each
   * line keeps the cell's own look, only the words change.
   */
  const commitTableCell = useCallback(
    async (shapeId, row, col, text) => {
      const shape = model?.slide?.shapes?.find((s) => s.id === shapeId);
      const before = shape?.table?.cells?.[row]?.[col]?.paragraphs || [];
      const paragraphs = (typeof text === 'string' ? withPlainText(before, text) : text).map(({ plain, ...p }) => p);
      const next = await apply({ op: 'setTableCell', slide: index, shape: shapeId, row, col, paragraphs });
      setEditing(null);
      return next;
    },
    [apply, index, model]
  );

  /** The operation that puts the open box's words, or the open table cell's, in the presentation. */
  const boxOp = (words) => {
    const paragraphs = words.map(({ plain, ...p }) => p);
    return editing.row != null ? { op: 'setTableCell', slide: index, shape: editing.id, row: editing.row, col: editing.col, paragraphs } : { op: 'setText', slide: index, shape: editing.id, paragraphs };
  };

  holdNow.current = () => {
    if (!doc) return;
    const box = editing ? richEditor.current : null;
    const words = box?.changed ? boxOp(box.paragraphs) : notesBox.current?.typed?.() ?? null;
    if (!words && !held.current) return;
    held.current = Boolean(words);
    // In the Slide Master view the box is on the master or layout on the stage.
    const slide = masterRef.current || index;
    shell.doc.apply({ id: doc.id, ops: [{ op: 'holdEntry', words: words && { ...words, slide } }] }).catch(() => {});
  };

  openWords.current = async () => {
    if ((await notesBox.current?.flush()) === null) return false;
    const box = editing ? richEditor.current : null;
    const words = box?.handOver();
    if (!words) return true;
    if (!(await apply(boxOp(words)))) { box.handBack(); return false; }
    // Words typed while it was taken are still only in the box.
    setTypingWords(Boolean(richEditor.current?.changed));
    holdNow.current?.();
    return true;
  };

  const rememberCaret = (el) => {
    if (!editing || !el) return;
    lastCaret.current = { id: editing.id, row: editing.row ?? null, col: editing.col ?? null, slide: index, start: el.selectionStart, end: el.selectionEnd, text: el.value };
  };

  const commitText = useCallback(
    async (shapeId, text) => {
      // The words as the box editor leaves them: paragraphs of runs, each
      // run in its own look (owner, 2026-10-21: "the entire text box has
      // single formatting and does not allow formatting selected text
      // separately"). Plain text, from Insert Symbol or the thesaurus, goes
      // in where it differs from the words there, so every run round the
      // change keeps its look: until now each line came back in the look of
      // its first run, and a bold word in a sentence lost its bold.
      const before = model?.slide?.shapes?.find((s) => s.id === shapeId)?.text?.paragraphs || [];
      const paragraphs = (typeof text === 'string' ? withPlainText(before, text) : text).map(({ plain, ...p }) => p);
      await apply({ op: 'setText', slide: index, shape: shapeId, paragraphs });
      setEditing(null);
    },
    [apply, index, model]
  );

  /**
   * A slide that did not exist before, after the one on screen, and selected.
   *
   * Selecting it matters: a new slide you then have to go and find is a new
   * slide you did not want yet.
   */
  const addSlide = useCallback(
    async (layout = 'obj') => {
      const next = await apply({
        op: 'insertSlide',
        after: index,
        layout,
        ...(layout === 'blank' ? {} : { title: t('slides.new-slide'), body: layout === 'title' ? '' : [t('slides.point-one')] }),
      });
      if (next) setIndex(Math.min(index + 1, (next.model?.count || index + 2) - 1));
      return next;
    },
    [apply, index]
  );
  const addSlideRef = useRef(null);
  addSlideRef.current = addSlide;

  /**
   * Start the show with a presenter window beside it.
   *
   * The second window opens on the same document — the session lives in the
   * main process, so both windows are looking at one deck rather than at two
   * copies of it — and this window goes full screen showing only the slide.
   */
  const presentWithNotes = useCallback(async () => {
    if (!doc) return;
    // The presenter's window first, so the show — which starts as soon as
    // the shared position says it is running — takes a screen knowing
    // where the presenter is.
    presenterOpen.current = true;
    await shell.win.create({ app: 'slides', query: { presenter: doc.id } });
    await shell.present.set({ id: doc.id, index, step: 0, running: true, blank: false });
    setPresent(true);
    // With one screen the show covers the presenter's window: said once, with the way between them.
    const screens = await Promise.resolve(shell.win.displays?.()).catch(() => null);
    if (Array.isArray(screens) && screens.length === 1) toast(t('slides.one-screen-show'), { ms: 6000 });
  }, [shell, doc, index, toast]);

  const exportAs = useCallback(
    async (format, options = null, given = null) => {
      if (!doc) return;
      const target = given || await shell.dialog.save({
        title: t('common.export-as-format', { format: format.toUpperCase() }),
        defaultPath: (doc.path || doc.name).replace(/\.[^.]+$/, `.${format}`),
        filters: [{ name: format.toUpperCase(), extensions: [format] }],
      });
      if (!target) return;
      try {
        // A PDF is a print job: the page setup decides where the pages fall,
        // and a workbook or a deck must be laid out before it is one.
        // With no choices handed on (File, Export), on the paper a print here starts on.
        let made = null;
        if (format === 'pdf') await shell.print.pdf({ id: doc.id, path: target, options: options || { ...defaultPrintOptions('deck'), paper: await paperToStartOn(shell).catch(() => 'A4') } });
        else made = await shell.doc.export({ id: doc.id, format, path: target });
        toast(t('common.exported-name', { name: target.split(/[\\/]/).pop() }), { tone: 'good' });
        // The document has a password and the copy holds none (B215).
        const plain = format === 'pdf' ? doc.holdsPassword && 'PDF' : made?.noPassword;
        if (plain) toast(t('common.format-cannot-hold-password', { format: plain }), { ms: 6000 });
      } catch (err) {
        toast(err.message, { tone: 'bad' });
      }
    },
    [doc, shell, toast]
  );
  exportRef.current = exportAs;

  const commands = useMemo(
    () => ({
      'file.new': { label: t('common.new'), icon: 'new', key: 'Mod+N', run: () => shell.win.create({ app: 'slides' }) },
      'file.open': { label: t('common.open-2'), icon: 'open', key: 'Mod+O', run: openFile },
      'file.save': { label: t('common.save'), icon: 'save', key: 'Mod+S', global: true, run: () => save(false) },
      // Save As, as Documents and Worksheets have it: a copy under a new name, Strict kept when the file is.
      'file.saveAs': { label: t('common.save-as-4'), icon: 'save', key: 'Mod+Shift+S', global: true, run: () => save(true) },
      'file.print': { label: t('common.print-2'), icon: 'print', key: 'Mod+P', global: true, when: () => !presentRef.current, run: () => setPrinting(true) },
      'edit.undo': { label: t('common.undo'), icon: 'undo', key: 'Mod+Z', run: () => actRef.current?.('undo') },
      'edit.redo': { label: t('common.redo'), icon: 'redo', key: 'Mod+Y', run: () => actRef.current?.('redo') },
      'edit.find': { label: t('common.find-2'), icon: 'find', key: 'Mod+F', global: true, run: () => setFindOpen('find') },
      'edit.replace': { label: t('common.replace-2'), icon: 'find', key: 'Mod+H', global: true, run: () => setFindOpen('replace') },
      'insert.link': { label: t('common.link-2'), icon: 'link', key: 'Mod+K', run: () => act('link') },
      'slide.next': { label: t('slides.next-slide'), icon: 'chevronRight', key: 'arrowdown', run: () => setIndex((i) => Math.min(i + 1, (model?.count || 1) - 1)) },
      'slide.prev': { label: t('slides.previous-slide'), icon: 'chevronLeft', key: 'arrowup', run: () => setIndex((i) => Math.max(0, i - 1)) },
      'slide.new': { label: t('slides.duplicate-slide'), icon: 'plus', run: () => apply({ op: 'duplicateSlide', slide: index }) },
      'slide.delete': { label: t('slides.delete-slide'), icon: 'trash', run: () => apply({ op: 'removeSlide', slide: index }) },
      'slide.textbox': { label: t('common.text-box-2'), icon: 'textbox', run: () => apply({ op: 'addTextBox', slide: index, x: 120, y: 120, w: 420, h: 90, paragraphs: [{ runs: [{ text: t('slides.new-text') }] }] }) },
      'slide.picture': { label: t('common.picture-3'), icon: 'picture', run: insertPicture },

      'view.present': { label: t('slides.present'), icon: 'play', key: 'F5', run: () => setPresent(true) },
      'slide.add': { label: t('slides.new-slide'), icon: 'plus', key: 'Mod+M', run: () => addSlideRef.current?.('obj') },
    }),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [doc, model, index, apply, save, openFile, shell, insertPicture]

  );

  useCommands(commands, [doc, model, index]);
  // Ctrl and the wheel over the slide, Ctrl+Plus, Ctrl+Minus and Ctrl+0: the
  // stage's own zoom, as the slider sets it (from fit, when it is fitting),
  // the point under the pointer kept.
  useWheelZoom({ shell, zoom: view.zoom ?? fit, setZoom: (z) => patchView({ zoom: z }), min: 0.25, max: 3, area: '.sl-stage', target: '.sl-fit' });

  // The Monitor choice this computer keeps, named from the screens there are.
  useEffect(() => {
    if (presenterFor) return;
    (async () => {
      const choice = await Promise.resolve(shell.store.get({ key: MONITOR_KEY, fallback: 'automatic' })).catch(() => 'automatic');
      const screens = await Promise.resolve(shell.win.displays?.()).catch(() => []);
      const known = typeof choice === 'string' && (choice === 'automatic' || choice === 'primary' || (screens || []).some((d) => d.id === choice));
      setMonitor(known ? choice : 'automatic');
      setMonitorName(monitorLabel(known ? choice : 'automatic', screens || []));
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell]);
  useEffect(() => {
    if (!present) { presenterOpen.current = false; customRun.current = null; zoomReturn.current = null; }
  }, [present]);

  // Transitions → Sound in the show: a slide's sound plays as it comes in,
  // looping until the next sound when it says so; Stop Previous Sound, or
  // the show ending, stops it.
  // Only once the model is the slide the show is on: a show started elsewhere must not play the slide it left.
  const soundCue = present && model?.slide && model.index === index ? `${model.index}:${model.slide.transitionSound?.url || ''}:${model.slide.transitionSound?.stop ? 'stop' : ''}` : null;
  useEffect(() => {
    const s = soundCue ? model?.slide?.transitionSound : null;
    if (!soundCue || s?.stop) { showSound.current?.pause(); showSound.current = null; return; }
    if (!s?.url) return;
    showSound.current?.pause();
    const a = new Audio(s.url);
    a.loop = Boolean(s.loop);
    a.play().catch(() => {});
    showSound.current = a;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [soundCue]);

  useEffect(() => {
    if (!present) return undefined;
    const onKey = (e) => {
      if (e.key === 'Escape') {
        // A show with Presenter View ends for both windows: the shared position says so, or the
        // presenter's next word would start it again.
        if (ledRef.current || presenterOpen.current) shell.present.set({ running: false }).catch(() => {});
        setPresent(false);
      }
      // The show steps over a hidden slide rather than landing on it, and
      // through a slide's animations a click at a time before leaving it.
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown' || e.key === 'Enter') showKeys.current.next();
      if (e.key === 'ArrowLeft' || e.key === 'PageUp' || e.key === 'Backspace') showKeys.current.prev();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [present, model, shell]);

  // Full screen for the whole show, apart from the keys: the deck's model is
  // new on every slide, and full screen left and taken again with it showed
  // the taskbar between two slides.
  useEffect(() => {
    if (!present) return undefined;
    if (!reading) shell.win.fullscreen({ on: true, display: monitorRef.current, presenter: presenterOpen.current });
    return () => {
      if (!reading) shell.win.fullscreen({ on: false });
      setReading(false);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [present, shell]);

  /**
   * Where the show is: a slide and how many of its clicks have played —
   * through the presenter window's shared position when it leads, so the
   * two windows never disagree about where the show is.
   */
  const goShow = (i, value) => {
    if (led) {
      shell.present.set({ index: i, step: value }).catch(() => {});
      return;
    }
    setShowStep({ index: i, value });
    setIndex(i);
  };
  // Set Up Slide Show, as the deck keeps it: which slides, looping, whether
  // the animations play and the timings count, and a kiosk that takes no
  // clicks.
  const showSet = model?.showSettings || {};
  const queuedNext = useRef(0);
  const inShow = (i) => !showSet.range || (i >= showSet.range.from - 1 && i <= showSet.range.to - 1);
  /** The next shown slide in the show's range, or `from` at its end (the first again when it loops). */
  const nextInShow = (from, delta) => {
    // A zoom's slide (or section) over, the show goes back to the zoom.
    const z = zoomReturn.current;
    if (z && present && delta > 0 && from === z.after) { zoomReturn.current = null; return z.to; }
    // A custom show plays its own slides in its own order.
    const run = customRun.current;
    if (run && present) {
      const to = run.at + delta;
      if (to >= 0 && to < run.slides.length) { run.at = to; return run.slides[to]; }
      if (showSet.loop && run.slides.length) { run.at = delta > 0 ? 0 : run.slides.length - 1; return run.slides[run.at]; }
      return from;
    }
    let i = nextShown(model, from, delta);
    if (i !== from && inShow(i)) return i;
    if (!showSet.loop) return from;
    i = delta > 0 ? nextShown(model, (showSet.range?.from ?? 1) - 2, 1) : nextShown(model, (showSet.range?.to ?? model?.count ?? 1), -1);
    return inShow(i) ? i : from;
  };
  const clicksHere = () => (showSet.animation === false ? 0 : model?.slide?.index === index ? clickCount(model.slide.animations) : 0);
  const stepHere = () => (showStep.index === index ? Math.min(showStep.value, clicksHere()) : 0);
  /** A click, a space or an arrow: the next animation on this slide, or the next slide. A press while something moves finishes it. */
  const showNext = () => {
    if (showControl.current?.finish()) return;
    // The slide not here yet: the press is kept, and carried out when it
    // arrives (below), so pressing quickly through a show loses nothing.
    if (model?.slide?.index !== index) { queuedNext.current += 1; return; }
    if (stepHere() < clicksHere()) return goShow(index, stepHere() + 1);
    const next = nextInShow(index, 1);
    // Without animation, each slide arrives fully built.
    if (next !== index) goShow(next, showSet.animation === false ? 9999 : 0);
  };
  /** Back: one click undone on this slide, or the slide before, shown as it ends. */
  const showPrev = () => {
    showControl.current?.finish();
    if (stepHere() > 0) return goShow(index, stepHere() - 1);
    const prev = nextInShow(index, -1);
    if (prev !== index) goShow(prev, 9999);
  };
  // A press kept for a slide that had not arrived, one carried out as each does.
  useEffect(() => {
    if (!present) { queuedNext.current = 0; return; }
    if (!queuedNext.current || model?.slide?.index !== index) return;
    queuedNext.current -= 1;
    showNext();
  }, [present, model, index]); // eslint-disable-line react-hooks/exhaustive-deps
  const showKeys = useRef({ next: () => {}, prev: () => {}, auto: () => {} });
  // A kiosk is advanced by its timings only: a click or a key does nothing
  // but Escape, so a visitor cannot walk the show off its loop.
  const kiosk = showSet.type === 'kiosk';
  showKeys.current = { next: () => (kiosk ? undefined : showNext()), prev: () => (kiosk ? undefined : showPrev()), auto: showNext };
  // A show starts at the first click of its first slide.
  useEffect(() => { if (present) setShowStep({ index, value: 0 }); else setSettled(null); }, [present]); // eslint-disable-line react-hooks/exhaustive-deps

  // Advance Slide → After: once a slide is fully on screen and fully built
  // (its transition over, its animations played), the show moves on by
  // itself after that many seconds. The presenter window never runs this
  // clock; the audience window does.
  // "Advance slides: Manually" in Set Up Slide Show turns the clock off.
  // The slide the show was on before this one, for a "last slide viewed" action.
  const shownIndex = useRef(null);
  useEffect(() => {
    if (!present) { shownIndex.current = null; lastViewed.current = null; return; }
    if (shownIndex.current != null && shownIndex.current !== index) lastViewed.current = shownIndex.current;
    shownIndex.current = index;
  }, [present, index]);

  // A rehearsal is the speaker's own pace: the old timings do not move it.
  // Rehearsing or recording, the show moves only when it is moved.
  const advanceAfter = showSet.useTimings === false || rehearsing || recording ? null : model?.slide?.transition?.advanceAfter;

  // Rehearse Timings: the time on each slide, as the show leaves it — a
  // slide gone back to is timed again — and, when the show ends, the offer
  // to keep them: each slide then moves on by itself after its time, and
  // Use Timings is turned on, as PowerPoint asks and does.
  useEffect(() => {
    const r = rehearse.current;
    if (!rehearsing || !r || !present) return;
    r.shown = true;
    if (r.at === index) return;
    const now = Date.now();
    r.times[r.at] = now - r.slideAt;
    r.at = index;
    r.slideAt = now;
  }, [rehearsing, present, index]);
  useEffect(() => {
    if (!rehearsing) return undefined;
    const tick = setInterval(() => setRehearseTick((n) => n + 1), 500);
    return () => clearInterval(tick);
  }, [rehearsing]);
  // Recording: each slide shown closes the voice so far for the one before.
  useEffect(() => {
    const rec = narrator.current;
    if (!present || !recording || !rec || rec.current?.slide === index) return;
    rec.mark(index);
    cameraRec.current?.mark(index);
    setRecording((r) => (r ? { ...r, slideAt: Date.now() } : r));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index, present]);
  // The show over: each slide's voice put on it as its narration, its time as its timing.
  useEffect(() => {
    const rec = narrator.current;
    if (present || !recording || !rec) return;
    narrator.current = null;
    setRecording(null);
    (async () => {
      const parts = (await rec.stop()).filter((p) => p.ms >= 300);
      // The camera's recordings, each in its slide's cameo.
      const cam = cameraRec.current;
      cameraRec.current = null;
      const clips = cam ? (await cam.stop()).filter((c) => c.ms >= 300 && c.data.length) : [];
      if (clips.length) {
        const shots = await Promise.all(clips.map((c) => posterFrame(c.data, c.type).catch(() => null)));
        const fallback = shots.every(Boolean) ? null : await iconPng('video', '#3b3f46', 192);
        await apply(...clips.map((c, i) => ({ op: 'addCameoRecording', slide: c.slide, data: c.data, contentType: c.type, poster: shots[i] || fallback })));
      }
      if (!parts.length) return;
      const poster = await iconPng('volume', '#3b3f46', 192);
      const ops = parts.flatMap((p) => [
        { op: 'addNarration', slide: p.slide, data: p.wav, contentType: 'audio/wav', durationMs: p.ms, poster },
        { op: 'setTransition', slide: p.slide, spec: { advanceAfter: Math.round(p.ms / 10) / 100 } },
      ]);
      await apply(...ops, { op: 'setShowSettings', settings: { useTimings: true, narration: true } });
      toast(tn(parts.length, 'slides.narration-recorded-count'), { tone: 'good' });
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [present, recording]);
  useEffect(() => {
    const r = rehearse.current;
    if (present || !rehearsing || !r || !r.shown) return;
    rehearse.current = null;
    setRehearsing(false);
    const now = Date.now();
    r.times[r.at] = now - r.slideAt;
    const total = now - r.startedAt;
    (async () => {
      const answer = await shell.dialog.message({
        type: 'question',
        message: t('slides.show-took-time', { time: clockOf(total) }),
        detail: t('slides.each-slide-moves'),
        buttons: [t('common.yes'), t('common.no')],
        defaultId: 0,
        cancelId: 1,
      }).catch(() => null);
      if (answer?.response !== 0) return;
      const ops = Object.entries(r.times).map(([slide, ms]) => ({ op: 'setTransition', slide: Number(slide), spec: { advanceAfter: Math.round(ms / 10) / 100 } }));
      await apply(...ops, { op: 'setShowSettings', settings: { useTimings: true } });
      toast(tn(ops.length, 'slides.timings-kept-count'), { tone: 'good' });
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [present, rehearsing]);
  useEffect(() => {
    if (!present || presenterFor || blank || advanceAfter == null) return undefined;
    if (!settled || settled.index !== model?.slide?.index || settled.step < settled.clicks) return undefined;
    const timer = setTimeout(() => showKeys.current.auto(), Math.max(0, advanceAfter * 1000));
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [present, blank, advanceAfter, settled, model?.slide?.index]);

  // A new slide means a new selection: the shape ids belong to the slide.
  useEffect(() => { setSelected(pendingSelect.current ?? null); pendingSelect.current = null; setPainter(null); setPreview(null); setAnimSel(null); setAnimPainter(null); }, [index, masterPart]);


  const slide = model?.slide;
  // Review → this slide's comment threads, and each slide's count for the strip.
  const slideComments = useMemo(() => (model?.comments || []).filter((c) => c.slide === index), [model?.comments, index]);
  const commentCount = useMemo(() => {
    const m = new Map();
    for (const c of model?.comments || []) m.set(c.slide, (m.get(c.slide) || 0) + 1);
    return m;
  }, [model?.comments]);
  // Review → Mark All as Read: the threads with words not yet read here; a thread opened is read.
  const commentsRead = useCommentsRead(shell, doc, model?.comments, model?.me);
  const markThreadsRead = commentsRead.mark;
  useEffect(() => {
    if (!commentSel || !commentsRead.unread.has(String(commentSel))) return;
    markThreadsRead((model?.comments || []).filter((c) => String(c.id) === String(commentSel)));
  }, [commentSel, commentsRead.unread, markThreadsRead, model?.comments]);
  // The strip's and the sorter's cards take the slides' own shape: wide, 4:3 or portrait.
  const slideShape = useMemo(() => {
    const s = model?.slideSize || model?.size;
    if (!s?.width || !s?.height) return undefined;
    return { style: { '--sl-ratio': `${Math.round(s.width)} / ${Math.round(s.height)}` }, portrait: s.height > s.width };
  }, [model?.slideSize?.width, model?.slideSize?.height, model?.size?.width, model?.size?.height]);
  const selectedShape = selected ? slide?.shapes?.find((s) => s.id === selected) || null : null;
  // Animations: the slide's sequence, and the effect the Animations tab
  // acts on — the one picked in the pane (while its shape stays
  // selected), else the selected shape's first.
  const animations = slide?.animations || [];
  const currentAnim = (() => {
    const picked = animSel != null ? animations[animSel] : null;
    if (picked && (selected == null || String(picked.shapeId) === String(selected))) return picked;
    return selected != null ? animations.find((a) => String(a.shapeId) === String(selected)) || null : null;
  })();
  const scale = view.zoom ?? fit;
  dragRef.current = { scale };

  /** Edit Points on a shape: its own path, or its preset's outline, as points. */
  const canEditPoints = (s) => Boolean(s && s.kind === 'shape' && s.geometry && !s.hidden && (s.path || s.preset !== 'custom'));
  const editPoints = (s) => {
    if (!canEditPoints(s)) return;
    const { w, h } = s.geometry;
    const commands = s.path ? parsePath(s.path.d, { w: s.path.w, h: s.path.h, width: w, height: h }) : presetCommands(s.preset, w, h);
    setSelected(s.id);
    setPoints({ id: s.id, commands, filled: s.path ? s.path.filled !== false : !['line', 'straightConnector1'].includes(s.preset), picked: null });
  };
  // Edit Points ends with Escape, or when another shape or slide is chosen.
  useEffect(() => {
    if (!points) return undefined;
    if (selected !== points.id) {
      setPoints(null);
      return undefined;
    }
    const onKey = (e) => { if (e.key === 'Escape') setPoints(null); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [points, selected]);
  useEffect(() => setPoints(null), [index]);
  /** A change of points, kept: the box fitted to the outline, one undo step. */
  const commitPoints = async (commands) => {
    const s = slide?.shapes?.find((x) => x.id === points?.id);
    if (!s) return;
    const f = fitPath(commands);
    const g = s.geometry;
    setPoints((p) => (p ? { ...p, commands: f.commands } : p));
    await apply({ op: 'setShapePath', slide: index, shape: s.id, commands: f.commands, w: f.w, h: f.h, filled: points.filled, geometry: { x: g.x + f.dx, y: g.y + f.dy, w: f.w, h: f.h } });
  };
  // What the ribbon shows for the selected shape: its first run's look and
  // its first paragraph's alignment — the granularity the writer edits at.
  const boxFormat = useMemo(() => {
    const p = selectedShape?.text?.paragraphs?.[0];
    const r = p?.runs?.[0] || {};
    return {
      bold: Boolean(r.bold), italic: Boolean(r.italic), underline: Boolean(r.underline), size: r.size || selectedShape?.textDefaults?.size || 18, color: r.color || null, font: r.font || '', themeFont: selectedShape?.textDefaults?.font || null, align: p?.align || selectedShape?.textDefaults?.align || 'left',
      strike: Boolean(r.strike), spacing: r.spacing || 0, highlight: r.highlight || null,
      // The box's own: where the words sit, which way they run, how many columns.
      anchor: selectedShape?.text?.anchor || 'top', vert: selectedShape?.text?.vert || 'horz', columns: selectedShape?.text?.columns || 1,
      // The first paragraph's own list look: the bullet kind, its level and its line spacing.
      bullet: p?.bullet?.type || null, level: p?.level || 0, lineHeight: p?.lineHeight || null,
      // Which way the first paragraph reads: its own, or its style's.
      rtl: Boolean(p?.rtl ?? selectedShape?.textDefaults?.rtl),
    };
  }, [selectedShape]);
  // While a box is typed in: the look of the words chosen in it.
  const format = useMemo(() => (editing && editFormat
    ? { ...boxFormat, ...editFormat, size: editFormat.size || boxFormat.size, font: editFormat.font ?? boxFormat.font, color: editFormat.color ?? boxFormat.color }
    : boxFormat), [boxFormat, editing, editFormat]);

  /**
   * The ribbon's verbs beyond one engine operation: the show, the view
   * modes and overlays, zoom and tone, windows, help — and the formatting
   * of the selected shape, applied to every run in it, which is the
   * granularity the deck writer edits at.
   */
  const act = async (name, arg) => {
    switch (name) {
      case 'present':
        // A hidden slide never opens the show — PowerPoint starts on the
        // first shown one, and on the first of the range Set Up gave it.
        if (arg === 'start') {
          const first = nextShown(model, (showSet.range?.from ?? 1) - 2, 1);
          setIndex(inShow(first) ? first : nextShown(model, -1, 1));
        }
        // "Browsed by an individual" is a show in its window, not full screen.
        if (arg === 'reading' || showSet.type === 'browse') setReading(true);
        setPresent(true);
        return;
      // Slide Show → Rehearse Timings: the show from its start with a clock,
      // each slide's time kept, and the timings offered when it ends.
      case 'rehearse': {
        const first = nextShown(model, (showSet.range?.from ?? 1) - 2, 1);
        const start = inShow(first) ? first : nextShown(model, -1, 1);
        const now = Date.now();
        rehearse.current = { startedAt: now, slideAt: now, at: start, times: {} };
        setRehearsing(true);
        setIndex(start);
        setReading(false);
        setPresent(true);
        return;
      }
      // Slide Show → Use Timings and Play Narrations: one flag of the show's settings each.
      case 'showFlag':
        await apply({ op: 'setShowSettings', settings: arg });
        return;
      case 'mode': patchView({ mode: arg }); return;
      case 'toggle': patchView((v) => ({ [arg]: arg === 'notes' ? v.notes === false : !v[arg] })); return;
      case 'zoom': patchView({ zoom: arg }); return;
      case 'tone': patchView({ tone: arg }); return;
      // View → Move Split: the arrow keys move the splits between the panes.
      case 'moveSplit':
        setSplitting(true);
        toast(t('slides.move-split-move'), { ms: 6000 });
        return;
      // The right-hand pane: Layers (the slide's shapes, in drawing order)
      // or Designs (the deck's layouts). Asking for the one that is open closes it.
      case 'pane': patchView((v) => ({ pane: v.pane === arg ? null : arg })); return;
      // Design → Design Ideas: one of the layouts the pane drew, applied to the slide.
      case 'designIdea': {
        // Another idea tried straight after one, nothing else changed: the
        // first is taken back, so the ideas are tried in turn on the slide as
        // it was and do not pile up on each other (one undo step each).
        const last = ideaRef.current;
        // Busy while it is tried: the ideas pane keeps the slide's ideas as they were.
        ideaRef.current = { slide: index, version: null, idea: arg, busy: true };
        if (last && !last.busy && last.slide === index && last.version === doc?.version && doc?.canUndo) {
          const back = await shell.doc.undo({ id: doc.id, slide: index, width: 1280, master: masterPart });
          setDoc(back);
          setModel(back.model);
        }
        const next = await apply({ op: 'applyDesignIdea', slide: index, idea: arg });
        ideaRef.current = next ? { slide: index, version: next.version, idea: arg } : null;
        return;
      }
      // The Format pane opens (and stays open) from Shape Fill and Shape Outline.
      case 'formatPane': patchView({ pane: 'format' }); return;
      case 'editPoints': editPoints(selectedShape); return;
      case 'dragEnd':
        // The box the pointer left the shape at.
        await apply({ op: 'setGeometry', slide: index, shape: arg.id, x: Math.round(arg.g.x), y: Math.round(arg.g.y), w: Math.round(arg.g.w), h: Math.round(arg.g.h) });
        return;
      case 'groupDragEnd': {
        // The whole selection, dragged together: one setGeometry per shape,
        // all in the same apply — one redraw, one undo step.
        const ops = [...arg.boxes.entries()].map(([id, g]) => ({ op: 'setGeometry', slide: index, shape: id, x: Math.round(g.x), y: Math.round(g.y), w: Math.round(g.w), h: Math.round(g.h) }));
        if (ops.length) await apply(...ops);
        return;
      }
      case 'rotateEnd':
        await apply({ op: 'rotateShapes', slide: index, ids: [arg.id], delta: arg.rot - (slide?.shapes?.find((s) => s.id === arg.id)?.geometry?.rot || 0) });
        return;
      // Home → Arrange → Align/Distribute/Rotate/Flip/Group/Ungroup — every
      // one an op on the whole selection (a group counts as one shape).
      case 'align': {
        const ids = selectedIds.length ? selectedIds : (selectedShape ? [selectedShape.id] : []);
        if (!ids.length) return toast(t('slides.select-shape-first'), { ms: 3000 });
        await apply({ op: 'alignShapes', slide: index, ids, edge: arg.edge, to: arg.to });
        return;
      }
      case 'distribute': {
        if (selectedIds.length < 3) return toast(t('slides.select-three-more'), { ms: 3000 });
        await apply({ op: 'distributeShapes', slide: index, ids: selectedIds, axis: arg.axis, to: arg.to });
        return;
      }
      case 'rotateBy': {
        const ids = selectedIds.length ? selectedIds : (selectedShape ? [selectedShape.id] : []);
        if (!ids.length) return;
        await apply({ op: 'rotateShapes', slide: index, ids, delta: arg });
        return;
      }
      case 'rotationDialog': {
        // One angle for the selection: the first shape's, as PowerPoint's Size box shows it.
        const ids = selectedIds.length ? selectedIds : (selectedShape ? [selectedShape.id] : []);
        if (!ids.length) return;
        const first = slide?.shapes?.find((s) => s.id === ids[0]);
        setRotationOpen({ ids, rot: first?.geometry?.rot || 0 });
        return;
      }
      case 'flipShape': {
        const ids = selectedIds.length ? selectedIds : (selectedShape ? [selectedShape.id] : []);
        if (!ids.length) return;
        await apply({ op: 'flipShapes', slide: index, ids, axis: arg });
        return;
      }
      case 'group': {
        if (selectedIds.length < 2) return toast(t('slides.select-two-more-shapes'), { ms: 3000 });
        const next = await apply({ op: 'groupShapes', slide: index, ids: selectedIds });
        // Shape ids are strings on the scene; `groupShapes` hands back the
        // number it minted the id from, so the newly-drawn group's own
        // (string) id is looked up rather than trusted to match `===`.
        const gid = next?.model?.slide?.shapes?.find((s) => String(s.id) === String(next?.opResult))?.id;
        if (gid != null) setSelected(gid);
        return;
      }
      case 'ungroup': {
        if (!selectedShape || selectedShape.kind !== 'group') return toast(t('common.select-group-ungroup'), { ms: 3000 });
        const next = await apply({ op: 'ungroupShape', slide: index, shape: selectedShape.id });
        const members = typeof next?.opResult === 'string' ? next.opResult.split(',').filter(Boolean) : [];
        if (members.length) setSelectedIds(members);
        return;
      }
      case 'shapeFill':
        if (!selectedShape) return;
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, fill: arg });
        return;
      // Format Shape → 3-D Format and 3-D Rotation: `arg` names what changes —
      // the bevel, the depth, its colour, the camera — and the rest rides along.
      case 'shape3d': {
        if (!selectedShape) return;
        // Only what changed: the deck keeps the rest as it has them (documents.js).
        await apply({ op: 'setShape3d', slide: index, shape: selectedShape.id, patch: arg });
        return;
      }
      case 'shapeLine': {
        // A change to one of colour, weight or dashes keeps the other two.
        if (!selectedShape) return;
        const cur = selectedShape.line && selectedShape.line.type !== 'none' ? selectedShape.line : null;
        const line = arg === 'none'
          ? 'none'
          : { color: arg.color ?? cur?.color ?? (slide?.theme?.colors?.accent1 || '#4472C4'), width: arg.width ?? cur?.width ?? 1, dash: arg.dash ?? cur?.dash ?? null };
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, line });
        return;
      }
      case 'shapeShadow': {
        // Merged with whatever effects the shape already has — a shadow
        // preset turns the shadow on or off without disturbing a glow, a
        // reflection or soft edges the shape also carries, the same way
        // 'shapeEffects' (below) merges the others in. The shape's current
        // effects come back from the scene in its own read units, so they
        // go through effectsToWriteSpec first — merging them in as read
        // silently drops whatever setShapeStyle's writer names differently.
        if (!selectedShape || !(arg in SHADOW_PRESETS)) return;
        const effects = { ...effectsToWriteSpec(selectedShape.effects), shadow: SHADOW_PRESETS[arg] };
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, effects });
        return;
      }
      // Shape Effects → Glow / Soft Edges / Reflection: `arg` names the one
      // key to change (`{ glow: {...} | null }`, and so on); everything
      // else the shape's effects already carry rides along unchanged, via
      // effectsToWriteSpec — see its own comment.
      case 'shapeEffects': {
        if (!selectedShape) return;
        const effects = { ...effectsToWriteSpec(selectedShape.effects), ...arg };
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, effects });
        return;
      }
      // The Format pane's Picture fill: a picture from this device, the
      // same dialog Insert → Pictures uses, filling the selected shape and
      // clipped to its outline.
      case 'pickPictureFill': {
        if (!selectedShape) return;
        const [file] = await shell.dialog.open({
          title: t('common.choose-a-picture'),
          filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp'] }],
        });
        if (!file) return;
        const { bytes, stat } = await shell.fs.read({ path: file });
        const ext = String(stat?.ext || file.split('.').pop()).replace('.', '').toLowerCase();
        const contentType = { png: 'image/png', gif: 'image/gif', bmp: 'image/bmp' }[ext] || 'image/jpeg';
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, fill: { picture: { data: bytes, contentType, name: stat?.name || file.split(/[\/]/).pop() } } });
        return;
      }
      case 'quickStyle':
        // Filled in an accent, outlined in the same accent darkened — the theme's own look.
        if (!selectedShape) return;
        await apply({ op: 'setShapeStyle', slide: index, shape: selectedShape.id, fill: { scheme: `accent${arg}` }, line: { color: { scheme: `accent${arg}`, lumMod: 50 }, width: 1 } });
        return;
      case 'order':
        if (!selectedShape) return;
        await apply({ op: 'reorderShape', slide: index, shape: selectedShape.id, to: arg });
        return;
      case 'hideShape':
        await apply({ op: 'setShapeHidden', slide: index, shape: arg.id, hidden: arg.hidden });
        return;
      // Slide Show → Hide Slide: left out of the show; everything else still draws it.
      case 'hideSlide':
        await apply({ op: 'setSlideHidden', slide: index, hidden: !model?.slide?.hidden });
        return;
      case 'renameShape':
        await apply({ op: 'renameShape', slide: index, shape: arg.id, name: arg.name });
        return;
      case 'resetSlide':
        await apply({ op: 'resetSlide', slide: index });
        return;
      case 'body': {
        if (!selectedShape?.text) return toast(t('slides.click-text-box'), { ms: 3500 });
        await apply({ op: 'setBodyProps', slide: index, shape: selectedShape.id, ...arg });
        return;
      }
      case 'applyLayout':
        await apply({ op: 'applyLayout', slide: index, layout: arg });
        return;
      // Design → Background Styles: this slide's own background, or every slide's.
      case 'background':
        await apply({ op: 'setBackground', slide: index, spec: arg.spec ?? null, all: Boolean(arg.all) });
        return;
      // Design → Themes, Variants, Colours, Fonts, Effects: a gallery under
      // its button, and a pick from it — one op on the deck, one undo step.
      case 'designGallery': setDesignOpen(arg); return;
      case 'applyTheme': {
        setDesignOpen(null);
        const next = await apply({ op: 'applyTheme', theme: arg.id ?? arg, variant: arg.variant ?? 0 });
        if (next) toast(arg.name ? t('slides.name-applied-every', { name: arg.name }) : t('slides.theme-applied-every'), { ms: 2200 });
        return;
      }
      case 'applyVariant':
        setDesignOpen(null);
        await apply({ op: 'applyVariant', variant: arg, slide: index });
        return;
      case 'themeColors':
        setDesignOpen(null);
        await apply({ op: 'setThemeColors', palette: arg });
        return;
      case 'themeFonts':
        setDesignOpen(null);
        await apply({ op: 'setThemeFonts', pair: arg });
        return;
      case 'themeEffects':
        setDesignOpen(null);
        await apply({ op: 'setThemeEffects', effects: arg });
        return;
      case 'customColours': setDesignOpen(null); setCustomColours(arg || model?.design || {}); return;
      case 'customFonts': setDesignOpen(null); setCustomFonts(arg || model?.design || {}); return;
      // Insert → Equation: Word's equation editor, over the slide.
      case 'equation':
        if (masterPart) return toast(t('slides.equations-go-slides'), { ms: 3200 });
        setEquationOpen({ shape: null, initial: '', display: true });
        return;
      case 'putEquation': {
        const open = equationOpen || {};
        try {
          const next = await shell.doc.deckEquation({ id: doc.id, slide: index, shape: open.shape ?? null, linear: arg.linear, display: arg.display, width: 1280 });
          setDoc(next);
          setModel(next.model);
          setEquationOpen(null);
          if (next.opResult != null) setSelected(String(next.opResult));
        } catch (err) {
          toast(err.message, { tone: 'bad' });
        }
        return;
      }
      // Review → Comments: a new thread, a post, a reply, Resolve, Delete,
      // Previous and Next across the deck, and the pane.
      case 'newComment':
        if (masterPart) return toast(t('slides.comments-slides-close'), { ms: 3200 });
        setCommentDraft({ shape: selected ?? null });
        setCommentSel(null);
        patchView({ pane: 'comments' });
        return;
      case 'postComment': {
        const draft = commentDraft || { shape: null };
        const next = await apply({ op: 'addComment', slide: index, text: arg, shape: draft.shape ?? null });
        if (next) {
          setCommentDraft(null);
          if (typeof next.opResult === 'string') setCommentSel(next.opResult);
        }
        return;
      }
      case 'replyComment':
        await apply({ op: 'replyComment', slide: arg.thread.slide, id: arg.thread.id, text: arg.text });
        return;
      case 'resolveComment':
        await apply({ op: 'resolveComment', slide: arg.thread.slide, id: arg.thread.id, resolved: arg.resolved });
        return;
      case 'editComment':
        await apply({ op: 'editComment', slide: arg.thread.slide, id: arg.thread.id, reply: arg.reply?.id || null, text: arg.text });
        return;
      case 'deleteComment': {
        const thread = arg || (model?.comments || []).find((c) => c.id === commentSel);
        if (!thread) return toast(t('slides.pick-comment-first'), { ms: 3000 });
        const next = await apply({ op: 'removeComment', slide: thread.slide, id: thread.id });
        if (next && commentSel === thread.id) setCommentSel(null);
        return;
      }
      case 'deleteReply':
        await apply({ op: 'removeComment', slide: arg.thread.slide, id: arg.thread.id, reply: arg.reply.id });
        return;
      case 'deleteComments': {
        const next = await apply({ op: 'removeAllComments', slide: index, all: arg === 'all' });
        if (next) { setCommentSel(null); toast(arg === 'all' ? t('slides.every-comment') : t('slides.every-comment-slide'), { ms: 2400 }); }
        return;
      }
      case 'commentStep': {
        const list = model?.comments || [];
        if (!list.length) return toast(t('slides.no-comments-presentation'), { ms: 2600 });
        const at = list.findIndex((c) => c.id === commentSel);
        const target = at >= 0
          ? list[(at + arg + list.length) % list.length]
          : arg > 0 ? list.find((c) => c.slide >= index) || list[0] : [...list].reverse().find((c) => c.slide <= index) || list[list.length - 1];
        setCommentSel(target.id);
        setCommentDraft(null);
        if (target.slide !== index) setIndex(target.slide);
        patchView({ pane: 'comments' });
        return;
      }
      case 'selectComment':
        setCommentSel(arg);
        patchView({ pane: 'comments' });
        return;
      // View → Slide Master, and the Slide Master tab's verbs.
      case 'masterView': {
        const layout = model?.slide?.layout || null;
        setSelected(null);
        setEditing(null);
        // From the Notes or Handout Master, the slides' own master; from a slide, its layout.
        const own = model?.masterView?.kind === 'notes' || model?.masterView?.kind === 'handout' ? null : layout || model?.slide?.master;
        setMasterPart(own || 'ppt/slideMasters/slideMaster1.xml');
        setTab('master');
        return;
      }
      case 'closeMaster':
        setMasterPart(null);
        setSelected(null);
        setEditing(null);
        setTab('home');
        return;
      case 'masterSelect': setMasterPart(arg); return;
      // View → Notes Master and Handout Master: the master on the stage, made as PowerPoint makes one if the deck has none.
      case 'notesMasterView':
      case 'handoutMasterView': {
        const kind = name === 'notesMasterView' ? 'notes' : 'handout';
        setSelected(null);
        setEditing(null);
        const next = await apply({ op: 'ensureMaster', kind });
        if (next && typeof next.opResult === 'string') {
          setMasterPart(next.opResult);
          setTab(kind === 'notes' ? 'notesMaster' : 'handoutMaster');
        }
        return;
      }
      // The Notes Master and Handout Master tabs: a placeholder off or on, the page turned.
      case 'masterPlaceholder':
        if (masterPart) await apply({ op: 'setMasterPlaceholder', part: masterPart, type: arg.type, on: arg.on });
        return;
      case 'notesOrientation': await apply({ op: 'setNotesOrientation', portrait: arg === 'portrait' }); return;
      case 'handoutPer': patchView({ handoutPer: arg }); return;
      // Slide Master → Insert Slide Master: a copy of this master, its layouts and theme, to restyle on its own.
      case 'insertMaster': {
        const from = model?.masterView?.items?.find((it) => it.part === masterPart)?.master || (masterPart && masterPart.includes('slideMasters/') ? masterPart : null) || model?.slide?.master || null;
        const next = await apply({ op: 'insertMaster', from, name: t('slides.custom-design') });
        if (next && typeof next.opResult === 'string') setMasterPart(next.opResult);
        return;
      }
      case 'insertLayout': {
        const master = model?.masterView?.items?.find((it) => it.part === masterPart)?.master || model?.slide?.master || null;
        const next = await apply({ op: 'insertLayout', master, name: t('slides.custom-layout') });
        if (next && typeof next.opResult === 'string') setMasterPart(next.opResult);
        return;
      }
      case 'renameLayout': {
        const item = model?.masterView?.items?.find((it) => it.part === masterPart);
        if (item) setPartRename({ part: item.part, name: item.name, kind: item.kind });
        return;
      }
      case 'deleteLayout': {
        const item = model?.masterView?.items?.find((it) => it.part === masterPart);
        if (!item || item.kind !== 'layout') return;
        const next = await apply({ op: 'removeLayout', part: item.part });
        if (next) { setMasterPart(item.master); toast(t('slides.layout-name-deleted', { name: item.name }), { ms: 2200 }); }
        return;
      }
      case 'masterPlaceholders':
        await apply({ op: 'setMasterPlaceholders', part: masterPart, ...arg });
        return;
      case 'hideBackgroundGraphics':
        await apply({ op: 'setHideBackgroundGraphics', part: masterPart, hide: Boolean(arg) });
        return;
      case 'preserve': {
        const item = model?.masterView?.items?.find((it) => it.part === masterPart);
        const master = item?.kind === 'master' ? item.part : item?.master;
        const on = !model?.masterView?.items?.find((it) => it.part === master)?.preserve;
        if (master) await apply({ op: 'setMasterPreserve', part: master, on });
        return;
      }
      case 'insertPlaceholder': {
        const next = await apply({ op: 'insertPlaceholder', part: masterPart, kind: arg });
        if (next?.opResult != null) setSelected(String(next.opResult));
        return;
      }
      case 'undo': {
        if (!doc?.canUndo) return;
        const n = await shell.doc.undo({ id: doc.id, slide: index, width: 1280, master: masterPart });
        setDoc(n);
        setModel(n.model);
        return;
      }
      case 'redo': {
        if (!doc?.canRedo) return;
        const n = await shell.doc.redo({ id: doc.id, slide: index, width: 1280, master: masterPart });
        setDoc(n);
        setModel(n.model);
        return;
      }
      case 'newSlideFrom': {
        // A slide after this one on the chosen layout, with the words a new
        // slide of that kind starts with.
        const kind = arg.type === 'title' ? 'title' : arg.type === 'blank' || !arg.placeholders?.length ? 'blank' : 'obj';
        const next = await apply({ op: 'insertSlide', after: index, layout: kind, layoutPart: arg.part, fromLayout: true, ...(kind === 'blank' ? {} : { title: t('slides.new-slide'), body: kind === 'title' ? '' : [t('slides.point-one')] }) });
        if (next) setIndex(Math.min(index + 1, (next.model?.count || index + 2) - 1));
        return;
      }
      // View → Window: Arrange All puts this app's windows side by side,
      // Cascade steps them, and Switch Windows lists them.
      case 'arrange':
        await arrangeWindows(shell, toast, arg);
        return;
      case 'switchWindows':
        await openWindowMenu(arg, menu, shell, { toast });
        return;
      case 'newWindow':
        if (!doc?.path) return toast(t('slides.save-presentation-first'), { ms: 5000 });
        shell.win.create({ app: 'slides', file: doc.path });
        return;
      // Record → Save as Show: a copy as a .ppsx, which PowerPoint opens
      // straight into the show. The deck being edited keeps its own name.
      case 'saveAsShow': {
        if (!doc) return;
        const base = doc.path ? doc.path.replace(/\.[^.\\/]+$/, '') : (doc.name || t('common.presentation')).replace(/\.[^.]+$/, '');
        const target = await shell.dialog.save({ title: t('slides.save-as-show'), filters: [{ name: t('slides.power-point'), extensions: ['ppsx'] }], defaultPath: `${base}.ppsx` });
        if (!target) return;
        try {
          await shell.doc.export({ id: doc.id, format: 'ppsx', path: target });
          toast(t('slides.saved-name-opens', { name: target.split(/[\\/]/).pop() }), { tone: 'good' });
        } catch (err) {
          toast(err.message, { tone: 'bad' });
        }
        return;
      }
      case 'setupShow': setSetupOpen(true); return;
      // Review → Mark All as Read: every thread in the deck read, on this computer.
      case 'markAllRead': {
        const n = markThreadsRead(model?.comments || []);
        toast(n ? tn(n, 'slides.count-comment-thread') : t('slides.every-comment-already'), { ms: 2600 });
        return;
      }
      // Design → Slide Size: Standard or Widescreen at once when the content
      // still fits, else the dialog asks Maximize or Ensure Fit; null opens it.
      case 'slideSize': {
        if (!model?.size) return;
        if (masterPart) return toast(t('slides.close-master-view'), { ms: 3200 });
        if (!arg || needsFitChoice(model.size, arg.cx, arg.cy)) { setSizeDialog({ start: arg || null }); return; }
        if (arg.cx === model.size.cx && arg.cy === model.size.cy) return;
        await apply({ op: 'setSlideSize', cx: arg.cx, cy: arg.cy, fit: 'ensure' });
        return;
      }
      // Insert → Photo Album: a new presentation of pictures, in its own window.
      // Where it cannot be made, the call says so now and not once the pictures are chosen.
      case 'photoAlbum': if (!worksHere('doc', 'photoAlbum')) { await shell.doc.photoAlbum(); return; } setAlbumOpen(true); return;
      // Slide Show → Custom Slide Show: play one of the deck's named shows, or manage them.
      case 'customShowMenu':
        menu.open(arg, [
          ...(model?.customShows || []).map((s) => ({ label: s.name, icon: 'play', disabled: !s.slides.length, run: () => act('playCustom', s) })),
          ...((model?.customShows || []).length ? ['-'] : []),
          { label: t('slides.custom-shows'), icon: 'list', run: () => setCustomOpen(true) },
        ]);
        return;
      case 'playCustom': {
        if (!arg?.slides?.length) return toast(t('slides.custom-show-no'), { ms: 3000 });
        customRun.current = { slides: [...arg.slides], at: 0 };
        setIndex(arg.slides[0]);
        setReading(false);
        setPresent(true);
        return;
      }
      // Insert → Screenshot: a window or a screen, taken as a picture on this slide.
      case 'screenshot': setShotOpen(true); return;
      case 'screenRecording': setRecPick(true); return;
      // Record → From Beginning / From Current Slide: the show, with the microphone on; each slide's voice and time kept.
      case 'recordShow': {
        if (narrator.current || recordOpening.current) return;
        recordOpening.current = true;
        let rec;
        try { rec = await NarrationRecorder.open(); } catch (err) { toast(t('slides.microphone-could-not', { reason: err.message || err }), { ms: 4500 }); return; } finally { recordOpening.current = false; }
        if (!slidesOpen.current) { rec.stop().catch(() => {}); return; }
        const first = nextShown(model, (showSet.range?.from ?? 1) - 2, 1);
        const start = arg === 'here' ? index : inShow(first) ? first : nextShown(model, -1, 1);
        narrator.current = rec;
        rec.mark(start);
        // The camera too, for the slides that have a cameo: each slide's recording goes in its cameo's place.
        try {
          const got = await shell.doc.apply({ id: doc.id, ops: [{ op: 'cameoSlides' }], slide: index, width: 1280 });
          const withCameo = JSON.parse(got.opResult || '[]');
          if (withCameo.length) { cameraRec.current = await CameraRecorder.open(withCameo); cameraRec.current.mark(start); }
        } catch (err) {
          cameraRec.current = null;
          toast(t('slides.camera-could-not', { reason: err.message || err }), { ms: 4500 });
        }
        const now = Date.now();
        setRecording({ startedAt: now, slideAt: now, paused: false });
        setIndex(start);
        setReading(false);
        setPresent(true);
        return;
      }
      case 'recordPause': {
        const rec = narrator.current;
        if (!rec) return;
        if (rec.paused) rec.resume(); else rec.pause();
        if (rec.paused) cameraRec.current?.pause(); else cameraRec.current?.resume();
        setRecording((r) => (r ? { ...r, paused: rec.paused } : r));
        return;
      }
      case 'recordAudio': setRecordAudioOpen(true); return;
      // Shape Format → Transform: the selected shape's words along a preset's path.
      case 'textWarp': if (selected != null) await apply({ op: 'setTextWarp', slide: index, shape: selected, preset: arg === 'textNoShape' ? null : arg }); return;
      // Record → Reset to Cameo: the camera's recording off this slide, the live cameo back.
      case 'resetCameo': {
        const next = await apply({ op: 'resetCameo', slide: index });
        toast(Number(next?.opResult) ? t('slides.cameo-live-again') : t('slides.no-recording-cameo'), { ms: 3000 });
        return;
      }
      case 'exportVideo': if (!worksHere('fs', 'write')) { await shell.fs.write(); return; } setVideoOpen(true); return;
      case 'insertZoom': setZoomOpen(arg); return;
      case 'insertObject': setObjectOpen(true); return;
      case 'insertSmartArt': setSmartArt({ initial: '' }); return;
      // Home → Convert to SmartArt: the box's lines, a level a tab in, to start the diagram with.
      case 'convertSmartArt': {
        const paras = (selectedShape?.text?.paragraphs || []).filter((p) => (p.plain || '').trim());
        if (!selectedShape || !paras.length) { toast(t('slides.select-box-words'), { ms: 3000 }); return; }
        setSmartArt({ initial: itemsText(paras.map((p) => ({ text: p.plain.trim(), level: p.level || 0 }))), replace: selectedShape.id, box: selectedShape.geometry });
        return;
      }
      // SmartArt, OK: the layout's shapes in the middle of the slide (or where the converted box was), one group, selected.
      case 'placeSmartArt': {
        const W = model?.size?.width || 1280;
        const H = model?.size?.height || 720;
        const g = arg.box;
        const box = g && g.w > 80 && g.h > 60 ? { x: g.x, y: g.y, w: g.w, h: g.h } : { x: Math.round(W * 0.2), y: Math.round(H * 0.17), w: Math.round(W * 0.6), h: Math.round(H * 0.667) };
        const shapes = layoutSmartArt(arg.layout, arg.items, box);
        const ops = [...(arg.replace != null ? [{ op: 'removeShape', slide: index, shape: arg.replace }] : []), { op: 'addDiagram', slide: index, name: arg.name, shapes }];
        const next = await apply(...ops);
        const gid = next?.model?.slide?.shapes?.find((s) => String(s.id) === String(next?.opResult))?.id;
        if (gid != null) setSelected(gid);
        return;
      }
      // Insert → Object, OK: the document (or a blank one) embedded as its icon, in the middle of the slide.
      case 'placeObject': {
        const type = typeOfExt(arg.ext);
        if (!type) { toast(t('common.only-word-excel'), { ms: 3000 }); return; }
        const data = arg.file ? (await shell.fs.read({ path: arg.file })).bytes : null;
        const icon = await objectIcon(type, arg.name);
        const W = model?.size?.width || 1280;
        const H = model?.size?.height || 720;
        const next = await apply({ op: 'addObject', slide: index, ext: type.ext, name: arg.name, data, icon, x: Math.round((W - 128) / 2), y: Math.round((H - 120) / 2), w: 128, h: 120 });
        const added = next?.model?.slide?.shapes?.slice(-1)[0];
        if (added) setSelected(added.id);
        return;
      }
      // An embedded document, double-clicked: a copy of it opened in its own app.
      case 'openObject': {
        const app = appOfProgId(arg.object?.progId);
        if (!app || !arg.object?.part) { toast(t('slides.object-kept-deck'), { ms: 3000 }); return; }
        const out = await shell.doc.objectFile({ id: doc.id, part: arg.object.part });
        await shell.win.create({ app, file: out.path });
        return;
      }
      // The zooms picked: a picture of each target, linked to it, in a grid — on this slide, or on a new Summary slide before the first.
      case 'placeZoom': {
        const { kind, targets: picked } = arg;
        const W = model?.size?.width || 1280;
        const H = model?.size?.height || 720;
        let at = index;
        let targets = picked;
        if (kind === 'summary') {
          const after = Math.max(-1, targets[0] - 1);
          await apply({ op: 'insertSlide', after, layout: 'obj', title: t('slides.summary'), body: '' });
          at = after + 1;
          targets = targets.map((t) => (t >= at ? t + 1 : t));
        }
        const cols = Math.min(targets.length, kind === 'summary' ? 3 : 4);
        const rows = Math.ceil(targets.length / cols);
        const gap = 24;
        const w = Math.round(Math.min(kind === 'summary' ? 300 : 280, (W * 0.84 - (cols - 1) * gap) / cols));
        const h = Math.round((w * H) / W);
        const x0 = Math.round((W - (cols * w + (cols - 1) * gap)) / 2);
        const y0 = Math.round(kind === 'summary' ? H * 0.3 : (H - (rows * h + (rows - 1) * gap)) / 2);
        const label = { summary: 'Summary Zoom', section: 'Section Zoom', slide: 'Slide Zoom' }[kind];
        for (let i = 0; i < targets.length; i++) {
          const t = targets[i];
          const m = await shell.doc.model({ id: doc.id, slide: t, width: 640 });
          if (!m?.slide?.svg) continue;
          const png = await slidePicture(m.slide.svg, 640, Math.round((640 * H) / W));
          await apply({ op: 'addPicture', slide: at, name: `${label} ${i + 1}`, contentType: 'image/png', data: png, x: x0 + (i % cols) * (w + gap), y: y0 + Math.floor(i / cols) * (h + gap), w, h });
          const shapes = (await shell.doc.model({ id: doc.id, slide: at }))?.slide?.shapes || [];
          const added = shapes[shapes.length - 1];
          if (added) await apply({ op: 'setAction', slide: at, shape: added.id, action: { kind: 'slide', slide: t } });
        }
        setIndex(at);
        return;
      }
      // Record → Preview: this slide's narration, heard.
      case 'previewNarration': {
        const n = (model?.slide?.shapes || []).find((s) => isNarration(s) && s.media?.url);
        if (!n) { toast(t('slides.slide-no-narration'), { ms: 2500 }); return; }
        new Audio(n.media.url).play().catch(() => {});
        return;
      }
      // Record → Clear: narration or timings, on this slide or all of them.
      case 'clearRecording': {
        const slides = arg.endsWith('All') ? (model?.outline || []).map((o) => o.index) : [index];
        if (!slides.length) return;
        if (arg.startsWith('narration')) {
          // A narration goes with the timing it gave its slide; said only when there was one.
          const next = await apply({ op: 'clearNarration', slides });
          if (!next) return;
          const went = Number(next.opResult) || 0;
          toast(went ? tn(went, 'slides.narration-cleared-timing') : (arg.endsWith('All') ? t('slides.no-slide-narration') : t('slides.slide-no-narration-clear')), { ms: 2500 });
          return;
        }
        await apply(...slides.map((slide) => ({ op: 'setTransition', slide, spec: { advanceAfter: null } })));
        toast(t('slides.timings-cleared'), { ms: 2000 });
        return;
      }
      // Draw: which tool is in hand — null for Select, 'eraser', 'lasso', or a pen by its id.
      case 'inkTool':
        setSelected(null);
        setEditing(null);
        setInk((v) => (arg == null ? { ...v, tool: null } : arg === 'eraser' || arg === 'lasso' ? { ...v, tool: arg } : { ...v, tool: 'pen', penId: arg }));
        return;
      case 'inkPen': setInk((v) => ({ ...v, pens: v.pens.map((p) => (p.id === arg.id ? { ...p, ...arg } : p)) })); return;
      // Draw → Add: another pen in the gallery, in the next colour.
      case 'inkAdd': setInk((v) => {
        const used = new Set(v.pens.map((p) => p.color));
        const pen = { id: `${arg}-${v.pens.length + 1}`, tool: arg, color: PEN_COLOURS.find((c) => !used.has(c)) || PEN_COLOURS[3], width: PEN_WIDTHS[arg][1] };
        return { ...v, pens: [...v.pens, pen], tool: 'pen', penId: pen.id };
      }); return;
      case 'inkRuler': setInk((v) => ({ ...v, ruler: v.ruler ? null : { x: (model?.size?.width || 1280) / 2, y: (model?.size?.height || 720) / 2, angle: 0, depth: 64 } })); return;
      case 'inkToShape': setInk((v) => ({ ...v, toShape: !v.toShape })); return;
      case 'inkTouch': setInk((v) => ({ ...v, touch: !v.touch })); return;
      case 'hideInk': setInk((v) => ({ ...v, hide: !v.hide })); return;
      // Review → Compare (slides/revisions.js): a reviewed copy merged in as changes, accepted and rejected.
      case 'compare': {
        if (!doc) return;
        const [file] = await shell.dialog.open({ title: t('slides.choose-file-merge'), filters: [{ name: t('common.presentations'), extensions: ['pptx', 'pptm', 'potx', 'ppsx'] }] });
        if (!file) return;
        try {
          await shell.doc.deckReview({ id: doc.id, action: 'compare', path: file });
        } catch (err) {
          toast(err.message, { tone: 'bad' });
          return;
        }
        await load(index);
        patchView({ pane: 'revisions' });
        return;
      }
      case 'reviewDecide': {
        const list = model?.review?.changes || [];
        const accept = arg.accept !== false;
        const ids = arg.ids
          || (arg.scope === 'all' ? list.map((c) => c.id)
            : arg.scope === 'slide' ? list.filter((c) => c.scope === 'shape' && c.slide === index).map((c) => c.id)
              : [(list.find((c) => c.slide === index && Boolean(c.accepted) !== accept) || list.find((c) => Boolean(c.accepted) !== accept))?.id].filter(Boolean));
        if (!ids.length || !doc) return;
        try {
          await shell.doc.deckReview({ id: doc.id, action: accept ? 'accept' : 'reject', ids });
        } catch (err) {
          toast(err.message, { tone: 'bad' });
          return;
        }
        setDoc(await shell.doc.meta({ id: doc.id }));
        await load(index);
        return;
      }
      case 'reviewStep': {
        const slides = [...new Set((model?.review?.changes || []).map((c) => c.slide).filter((i) => i >= 0))].sort((a, b) => a - b);
        if (!slides.length) return;
        const next = arg > 0 ? slides.find((i) => i > index) ?? slides[0] : [...slides].reverse().find((i) => i < index) ?? slides[slides.length - 1];
        setIndex(next);
        patchView({ pane: 'revisions' });
        return;
      }
      case 'reviewEnd': {
        if (!doc) return;
        await shell.doc.deckReview({ id: doc.id, action: 'end' });
        await load(index);
        patchView((v) => ({ pane: v.pane === 'revisions' ? null : v.pane }));
        return;
      }
      // A finished stroke: a shape when Ink to Shape knows it, ink otherwise.
      case 'inkStroke': {
        const pen = ink.pens.find((p) => p.id === ink.penId) || ink.pens[0];
        const shape = ink.toShape && !arg.straight && pen.tool !== 'highlighter' ? recognise(arg.points) : null;
        if (shape) {
          await apply({ op: 'addShape', slide: index, preset: shape.preset, x: Math.round(shape.x), y: Math.round(shape.y), w: Math.round(shape.w), h: Math.round(shape.h), fill: 'none', line: { color: pen.color, width: pen.width } });
          return;
        }
        await apply({ op: 'addInk', slide: index, strokes: [{ points: arg.points.map(([x, y]) => [Math.round(x * 10) / 10, Math.round(y * 10) / 10]), ...strokeLook(pen) }] });
        return;
      }
      // Draw → Ink Replay: the strokes drawn again in the order they were made.
      case 'inkReplay': {
        const ids = (model?.slide?.shapes || []).filter(isInk).map((s) => s.id);
        if (!ids.length) { toast(t('slides.no-ink-slide'), { ms: 2500 }); return; }
        const stage = document.querySelector('.sl-slide .sl-svg');
        if (stage) await replayInk(stage, ids);
        return;
      }
      // Transitions → Sound: none, stop the last, one of the suite's, a WAV of your own, or loop the one there.
      case 'transitionSound': {
        if (arg?.builtin) {
          const data = soundWav(arg.builtin);
          if (!data) return;
          await apply({ op: 'setTransitionSound', slide: index, sound: { data, name: soundFile(arg.builtin) } });
          // Heard once as it is picked, as PowerPoint plays it.
          const url = URL.createObjectURL(new Blob([data], { type: 'audio/wav' }));
          const a = new Audio(url);
          a.onended = () => URL.revokeObjectURL(url);
          a.play().catch(() => URL.revokeObjectURL(url));
          return;
        }
        if (arg?.other) {
          const [file] = await shell.dialog.open({ title: t('slides.add-audio'), filters: [{ name: t('slides.wave-sound'), extensions: ['wav'] }] });
          if (!file) return;
          const { bytes, stat } = await shell.fs.read({ path: file });
          await apply({ op: 'setTransitionSound', slide: index, sound: { data: bytes, name: stat?.name || file.split(/[\\/]/).pop() } });
          return;
        }
        if (arg?.stop) { await apply({ op: 'setTransitionSound', slide: index, sound: { stop: true } }); return; }
        if (arg?.none) { await apply({ op: 'setTransitionSound', slide: index, sound: null }); return; }
        if (arg && 'loop' in arg) await apply({ op: 'setTransitionSound', slide: index, sound: { loop: Boolean(arg.loop) } });
        return;
      }
      // Insert → Icons: one of the suite's own icons, as a picture on this slide.
      case 'icons': setIconsOpen(true); return;
      // Insert > QR Code: a new code in the middle of the slide.
      case 'qrcode': setQrDialog({}); return;
      case 'insertMedia': await insertMedia(arg); return;
      // Insert → Action: what a click on the selected shape does in the show.
      case 'action':
        if (!selectedShape) return toast(t('slides.click-shape-first-choose'), { ms: 3500 });
        setActionOpen(true);
        return;
      // Slide Show → Monitor: Automatic, the primary screen, or one by name.
      case 'monitorMenu': {
        const at = { clientX: arg?.clientX ?? 0, clientY: arg?.clientY ?? 0, preventDefault() {}, stopPropagation() {} };
        const screens = (await Promise.resolve(shell.win.displays?.()).catch(() => [])) || [];
        const pick = (choice) => {
          setMonitor(choice);
          setMonitorName(monitorLabel(choice, screens));
          Promise.resolve(shell.store.set({ key: MONITOR_KEY, value: choice })).catch(() => {});
        };
        menu.open(at, [
          { label: t('common.automatic'), icon: monitor === 'automatic' ? 'check' : undefined, run: () => pick('automatic') },
          { label: t('slides.primary-monitor'), icon: monitor === 'primary' ? 'check' : undefined, run: () => pick('primary') },
          ...screens.map((d) => ({ label: d.primary ? t('slides.name-width-height', { name: d.name, width: d.width, height: d.height }) : `${d.name} \u2014 ${d.width} × ${d.height}`, icon: monitor === d.id ? 'check' : undefined, run: () => pick(d.id) })),
        ]);
        return;
      }
      // Review → Language: the selected box's words, marked as a language
      // or as not to be checked — opened on the language they are in.
      // Review → Read Aloud: the slide's text boxes in their order, its notes, or both (C8).
      case 'readAloud': {
        if (view.readingAloud || arg === 'stop') {
          reader().stop();
          patchView({ readingAloud: false });
          return;
        }
        const langOf = (paragraphs) => (paragraphs || []).flatMap((p) => p.runs || []).find((r) => r.lang)?.lang || null;
        // Its menu is opened: an added voice is loaded while the person picks (B181).
        if (arg === 'open') {
          reader().warm((slide?.shapes || []).map((s) => langOf(s.text?.paragraphs)).find(Boolean) || null).catch(() => {});
          return;
        }
        const boxes = arg === 'notes' ? [] : (slide?.shapes || []).filter((s) => s.text?.paragraphs?.length).map((s) => ({
          text: s.text.paragraphs.map((p) => p.plain || (p.runs || []).map((r) => r.text).join('')).join('\n'),
          source: { shape: s.id },
          language: langOf(s.text.paragraphs),
          lines: true, // each a paragraph of the box
        }));
        const notes = arg === 'slide' || !slide?.notes ? [] : [{ text: slide.notes, source: { notes: true }, language: null }];
        const pieces = [...boxes, ...notes].filter((p) => hasWords(p.text));
        if (!pieces.length) return toast(arg === 'notes' ? t('slides.slide-no-notes') : t('slides.nothing-read-slide'));
        // With words selected in the box picked on this slide, from the first selected word on (S25).
        const caret = lastCaret.current;
        let from = null;
        if (caret && caret.slide === index && caret.row == null && caret.end > caret.start && selectedShape?.id === caret.id) {
          const k = pieces.findIndex((p) => p.source.shape === caret.id);
          const at = k >= 0 ? offsetOfSelected(pieces[k].text, String(caret.text || '').slice(caret.start, caret.end), caret.start) : -1;
          if (at >= 0) from = { piece: k, offset: at };
        }
        patchView({ readingAloud: true });
        reader().read(pieces, {
          from,
          onSentence: (it) => { if (it.source.shape) setSelected(it.source.shape); },
          onEnd: () => patchView({ readingAloud: false }),
        });
        return;
      }
      case 'language': {
        if (!selectedShape?.text) return toast(t('slides.click-text-box-first'), { ms: 3500 });
        const info = await Promise.resolve(shell.doc.proof?.({ id: doc.id, action: 'language' })).catch(() => null);
        const runs = selectedShape.text.paragraphs.flatMap((p) => p.runs || []).filter((r) => r.text && r.text !== '\n');
        setLanguageOpen({
          current: runs.find((r) => r.lang)?.lang || null,
          noProof: runs.length > 0 && runs.every((r) => r.noProof),
          documentLang: info?.document || null,
        });
        return;
      }
      // Insert → Symbol: into the box being edited, where its caret was.
      case 'symbol': {
        const at = lastCaret.current;
        const shape = at && at.slide === index ? slide?.shapes?.find((x) => x.id === at.id) : null;
        if (!shape) return toast(t('slides.click-text-box-first-symbol'), { ms: 4500 });
        setSymbolOpen(true);
        return;
      }
      case 'insertSymbol': {
        if (richEditor.current && arg) {
          richEditor.current.insert(arg);
          return;
        }
        const at = lastCaret.current;
        if (!at || at.slide !== index || !arg) return;
        const text = at.text.slice(0, at.start) + arg + at.text.slice(at.end);
        if (at.row != null) await commitTableCell(at.id, at.row, at.col, text);
        else await commitText(at.id, text);
        const caret = at.start + arg.length;
        lastCaret.current = { ...at, start: caret, end: caret, text };
        caretAfterOpen.current = caret;
        const rev = (editing?.rev ?? 0) + 1;
        setEditing(at.row != null ? { id: at.id, row: at.row, col: at.col, text, rev } : { id: at.id, text, rev });
        return;
      }
      case 'help': shell.shell.openExternal({ url: SITE.help }); return;
      case 'feedback': shell.shell.openExternal({ url: SITE.contact }); return;
      case 'releases': shell.shell.openExternal({ url: SITE.releases }); return;
      case 'shortcuts': setShortcutsOpen(true); return;
      case 'addShape': {
        // Chosen from Shapes: drawn on the slide next, by a drag, as PowerPoint
        // draws one (ShapeDraw below). Drawn: the box it was drawn in, or at a
        // hand's size round the point clicked; then selected so Arrange and
        // the font controls act on it at once.
        if (typeof arg === 'string') {
          setPlacing(arg);
          toast(t('slides.drag-slide-draw'), { ms: 3500 });
          return;
        }
        setPlacing(null);
        const { preset, box, at, flip } = arg;
        const W = model?.size?.width || 1280;
        const H = model?.size?.height || 720;
        let g = box;
        if (!g) {
          const w = preset === 'line' ? 320 : 240;
          const h = preset === 'line' ? 0 : 160;
          const cx = at ? at.x : W / 2;
          const cy = at ? at.y : H / 2;
          g = { x: Math.max(0, Math.min(W - w, cx - w / 2)), y: Math.max(0, Math.min(H - h, cy - h / 2)), w, h };
        }
        const next = await apply({ op: 'addShape', slide: index, preset, x: Math.round(g.x), y: Math.round(g.y), w: Math.round(g.w), h: Math.round(g.h) });
        const added = next?.model?.slide?.shapes?.slice(-1)[0];
        // A line drawn up from where it began slopes the other way.
        if (added && flip) await apply({ op: 'flipShapes', slide: index, ids: [added.id], axis: 'vertical' });
        if (added) setSelected(added.id);
        return;
      }
      case 'wordArt': {
        // Insert → WordArt: PowerPoint's own words, big and in the chosen
        // style, in a box of their own in the middle of the slide; selected,
        // so the words can be typed over and the font controls act on them.
        const W = model?.size?.width || 1280;
        const H = model?.size?.height || 720;
        const w = Math.round(W * 0.62);
        const h = 96;
        const next = await apply({ op: 'addTextBox', slide: index, name: 'WordArt', x: Math.round((W - w) / 2), y: Math.round((H - h) / 2), w, h, paragraphs: [{ align: 'center', runs: [{ text: t('common.your-text-here'), size: 54, ...(arg?.run || {}) }] }] });
        const added = next?.model?.slide?.shapes?.slice(-1)[0];
        if (added) setSelected(added.id);
        return;
      }
      case 'addTable': {
        // Centred, PowerPoint's own default size and style; selected, so
        // Arrange and Delete act on it at once.
        const next = await apply({ op: 'addTable', slide: index, rows: arg.rows, cols: arg.cols });
        const added = next?.model?.slide?.shapes?.slice(-1)[0];
        if (added) setSelected(added.id);
        return;
      }
      case 'addChart': {
        // A sample chart — Q1..Q4, Sales and Costs — centred at the engine's
        // own default size; selected, so Arrange and Delete act on it at
        // once. A pie takes only the first series: two slices of the same
        // pie are one measure, not two.
        const categories = ['Q1', 'Q2', 'Q3', 'Q4'];
        const series = arg.type === 'pie'
          ? [{ name: t('slides.sales'), values: [12, 18, 15, 22] }]
          : [{ name: t('slides.sales'), values: [12, 18, 15, 22] }, { name: t('slides.costs'), values: [8, 9, 10, 11] }];
        const next = await apply({ op: 'addChart', slide: index, type: arg.type, categories, series });
        const added = next?.model?.slide?.shapes?.slice(-1)[0];
        if (added) setSelected(added.id);
        return;
      }
      // Right-click a cell: a row or column added or taken away.
      case 'tableRow':
        await apply({ op: arg.remove ? 'removeTableRow' : 'insertTableRow', slide: index, shape: arg.shape, at: arg.at });
        return;
      // Table Design: the selected table's style options, and the shading of the cell last typed in (or every cell).
      case 'tableLook':
        if (selected) await apply({ op: 'setTableLook', slide: index, shape: selected, flags: arg });
        return;
      case 'tableShading': {
        if (!selected) return;
        const caret = lastCaret.current;
        const cells = caret && caret.id === selected && caret.slide === index && caret.row != null ? [{ row: caret.row, col: caret.col }] : null;
        await apply({ op: 'setTableCellFill', slide: index, shape: selected, cells, fill: arg?.fill ?? null });
        return;
      }
      case 'tableColumn':
        await apply({ op: arg.remove ? 'removeTableColumn' : 'insertTableColumn', slide: index, shape: arg.shape, at: arg.at });
        return;
      case 'footer': {
        setFooterOpen(arg || 'open');
        return;
      }
      case 'find': {
        setFindOpen('find');
        return;
      }
      case 'replace': {
        setFindOpen('replace');
        return;
      }
      case 'link': {
        if (!selectedShape?.text) return toast(t('slides.click-text-box'), { ms: 3000 });
        setLinkOpen(true);
        return;
      }
      // Sections: PowerPoint's Home → Section menu. A new one starts at this
      // slide and is named at once; Rename and Remove act on this slide's.
      case 'addSection': {
        const next = await apply({ op: 'addSection', slide: index, name: t('slides.untitled-section') });
        const at = (next?.model?.sections || []).findIndex((s) => s.slides.includes(index));
        if (at >= 0) setSectionRename({ section: at, name: next.model.sections[at].name });
        return;
      }
      case 'renameSection': {
        const own = (model?.sections || []).find((s) => s.slides.includes(index));
        if (!own) return toast(t('slides.slide-no-section-add'), { ms: 3500 });
        setSectionRename({ section: own.index, name: own.name });
        return;
      }
      case 'removeSection': {
        const own = (model?.sections || []).find((s) => s.slides.includes(index));
        if (!own) return toast(t('slides.slide-no-section'), { ms: 3000 });
        await apply({ op: 'removeSection', section: own.index });
        return;
      }
      case 'removeAllSections':
        await apply({ op: 'removeAllSections' });
        return;
      case 'clearFormat': {
        if (!selectedShape?.text) return toast(t('slides.click-text-box'), { ms: 3000 });
        await apply({ op: 'clearTextFormat', slide: index, shape: selectedShape.id });
        return;
      }
      case 'painter': {
        if (painter) { setPainter(null); toast(t('slides.format-painter-put'), { ms: 2000 }); return; }
        if (!selectedShape) return toast(t('slides.click-shape-first'), { ms: 3000 });
        const look = (selectedShape.text?.paragraphs || []).flatMap((p) => p.runs || []).find((r) => r.text && r.text !== '\n') || null;
        const { text: _text, field: _field, break: _break, link: _link, ...runProps } = look || {};
        setPainter({ from: selectedShape.id, fill: selectedShape.fill ?? null, line: selectedShape.line ?? null, run: look ? runProps : null });
        toast(t('slides.format-painter-click'), { ms: 4000 });
        return;
      }
      case 'copyShape': {
        if (!selectedShape) return toast(t('slides.click-shape-first'), { ms: 3000 });
        // In Slide Master view the shape is the master's or the layout's own.
        const got = await shell.doc.shapeClip({ id: doc.id, slide: masterRef.current || index, shape: selectedShape.id });
        if (!got) return;
        setClip({ ...got, geometry: selectedShape.geometry });
        await copyAndSay(toast, async () => shell.clipboard.writeImage({ bytes: await shapePicture(slide, model.size, selectedShape) }), t('slides.copied-paste-puts'), { ms: 3000 });
        return;
      }
      case 'cutShape': {
        if (!selectedShape) return;
        const got = await shell.doc.shapeClip({ id: doc.id, slide: masterRef.current || index, shape: selectedShape.id });
        if (!got) return;
        setClip({ ...got, geometry: selectedShape.geometry });
        // Taken out only once the computer's clipboard has its picture too.
        if (!await copyAndSay(toast, async () => shell.clipboard.writeImage({ bytes: await shapePicture(slide, model.size, selectedShape) }), '')) return;
        await apply({ op: 'removeShape', slide: index, shape: selectedShape.id });
        setSelected(null);
        return;
      }
      case 'pasteShape': {
        if (!clip) return toast(t('slides.nothing-copied-yet'), { ms: 3500 });
        const g = clip.geometry || { x: 100, y: 100, w: 300, h: 80 };
        await apply({ op: 'pasteShape', slide: index, clip: { xml: clip.xml, tag: clip.tag, rels: clip.rels }, geometry: { x: g.x + 20, y: g.y + 20, w: g.w, h: g.h, rot: g.rot } });
        // The pasted shape is the last in the drawing order: select it, so a
        // second paste or a nudge acts on it.
        const fresh = await shell.doc.model({ id: doc.id, slide: index }).catch(() => null);
        const shapes = fresh?.slide?.shapes || [];
        if (shapes.length) setSelected(shapes[shapes.length - 1].id);
        return;
      }
      case 'deleteShape':
        if (!selectedIds.length) return;
        // Every selected shape (a group among them counts as one), in one
        // apply, so the deletion is a single undo step.
        await apply(...selectedIds.map((id) => ({ op: 'removeShape', slide: index, shape: id })));
        setSelected(null);
        return;
      case 'nudge': {
        const ids = selectedIds.length ? selectedIds : (selectedShape ? [selectedShape.id] : []);
        const ops = ids
          .map((id) => slide?.shapes?.find((s) => s.id === id))
          .filter((s) => s?.geometry)
          .map((s) => ({ op: 'setGeometry', slide: index, shape: s.id, x: s.geometry.x + (arg.dx || 0), y: s.geometry.y + (arg.dy || 0), w: s.geometry.w, h: s.geometry.h }));
        if (ops.length) await apply(...ops);
        return;
      }
      case 'format': {
        // Words being typed in a box or a table cell: the look goes to the words chosen there.
        if (richEditor.current) {
          richEditor.current.format(arg);
          return;
        }
        if (!selectedShape?.text) return toast(t('slides.click-text-box'), { ms: 3500 });
        // Slide Master view: a placeholder's look is a text style — the
        // master's title or body style, or the placeholder's own list style —
        // which every slide on it inherits; its prompt words are not touched.
        if (masterPart && selectedShape.placeholder) {
          const d = selectedShape.textDefaults || {};
          const props = {};
          if ('size' in arg && arg.size != null) props.size = arg.size;
          if ('color' in arg && arg.color) props.color = arg.color;
          if ('font' in arg) props.font = arg.font || null;
          if ('align' in arg && arg.align) props.align = arg.align;
          if ('bold' in arg) props.bold = arg.bold === 'toggle' ? !d.bold : Boolean(arg.bold);
          if ('italic' in arg) props.italic = arg.italic === 'toggle' ? !d.italic : Boolean(arg.italic);
          if ('underline' in arg) props.underline = arg.underline === 'toggle' ? !d.underline : Boolean(arg.underline);
          if (Object.keys(props).length) {
            await apply({ op: 'setTextStyle', slide: index, shape: selectedShape.id, props });
            return;
          }
          return toast(t('slides.slide-master-view'), { ms: 4200 });
        }
        // Change case rewrites the letters, as PowerPoint's does: sentence
        // case from the paragraph's first run, the rest per run.
        const recase = (s, mode, first) => mode === 'upper' ? s.toUpperCase()
          : mode === 'lower' ? s.toLowerCase()
          : mode === 'title' ? s.replace(/(^|\s)(\S)/g, (m, sp, ch) => sp + ch.toUpperCase())
          : mode === 'sentence' ? (first ? s.charAt(0).toUpperCase() + s.slice(1).toLowerCase() : s.toLowerCase())
          : s;
        // Bold on a box whose words are partly bold makes all of them bold, as
        // PowerPoint does, rather than turning each run the other way.
        const toggled = resolveToggles(arg, selectedShape.text.paragraphs.flatMap((p) => p.runs || []).filter((r) => r.text && r.text !== '\n'));
        const paragraphs = selectedShape.text.paragraphs.map((p) => {
          const { plain, ...rest } = p;
          // Bullets, numbering, the list level (a step from the paragraph's
          // own) and line spacing ride on the paragraph; the rest is as read.
          const level = 'level' in arg ? Math.max(0, Math.min(8, (p.level || 0) + Number(arg.level || 0))) : p.level;
          const bullet = arg.bullet === 'char' ? { type: 'char', char: '•' }
            : arg.bullet === 'number' ? { type: 'number', scheme: 'arabicPeriod', start: 1 }
            : arg.bullet === 'none' ? { type: 'none' }
            : p.bullet;
          return {
            ...rest,
            level: level || undefined,
            bullet,
            lineHeight: 'lineHeight' in arg ? arg.lineHeight : p.lineHeight,
            // Right to left or left to right, as PowerPoint's buttons: the
            // paragraph turned and its alignment with it, left for right.
            rtl: 'rtl' in arg ? Boolean(arg.rtl) : p.rtl,
            align: arg.align ?? ('rtl' in arg && Boolean(arg.rtl) !== Boolean(p.rtl)
              ? (arg.rtl ? (!p.align || p.align === 'left' ? 'right' : p.align) : (p.align === 'right' ? 'left' : p.align))
              : p.align),
            runs: (p.runs || []).map((r, ri) => ({
              ...r,
              text: arg.case && r.text && r.text !== '\n' ? recase(r.text, arg.case, ri === 0) : r.text,
              bold: toggled.bold ?? r.bold,
              italic: toggled.italic ?? r.italic,
              underline: toggled.underline ?? r.underline,
              strike: toggled.strike ?? r.strike,
              spacing: 'spacing' in arg ? (arg.spacing || undefined) : r.spacing,
              highlight: 'highlight' in arg ? (arg.highlight || undefined) : r.highlight,
              size: arg.size ?? r.size,
              color: arg.color ?? r.color,
              font: 'font' in arg ? (arg.font || undefined) : r.font,
              lang: arg.lang ?? r.lang,
              noProof: 'noProof' in arg ? (arg.noProof || undefined) : r.noProof,
            })),
          };
        });
        await apply({ op: 'setText', slide: index, shape: selectedShape.id, paragraphs });
        return;
      }
      // Transitions → the gallery, Effect Options, Duration and Advance
      // Slide: one op merging what changed over this slide's transition. A
      // pick from the gallery or its options plays itself on the stage, the
      // way PowerPoint previews an effect as it is chosen.
      case 'transition': {
        const next = await apply({ op: 'setTransition', slide: index, spec: arg });
        if (next && (arg.type !== undefined || arg.direction !== undefined) && arg.type !== 'none') setPreview({ kind: 'transition', key: Date.now() });
        return;
      }
      case 'transitionAll': {
        const next = await apply({ op: 'applyTransitionToAll', slide: index });
        if (next) toast(next.opResult ? t('slides.slides-transition-now') : t('slides.every-slide-already'), { tone: 'good' });
        return;
      }
      case 'preview':
        setPreview({ kind: arg || 'transition', key: Date.now(), only: null });
        return;
      // Animations → the gallery: the selected shape's current effect
      // becomes this one (or, for a shape with none, gains it); None takes
      // every effect off the selected shapes. Each selected shape gets the
      // same, in one apply; the effect made previews itself on the stage.
      case 'animate':
      case 'addAnimation': {
        const ids = selectedIds.length ? selectedIds : selected ? [selected] : [];
        if (!ids.length) return toast(t('slides.click-shape-first'), { ms: 3500 });
        if (arg.effect === 'none') {
          await apply(...ids.map((id) => ({ op: 'removeShapeAnimations', slide: index, shape: id })));
          setAnimSel(null);
          return;
        }
        // A motion path from the gallery, drawn for this slide's shape (a circle round on it).
        const look = arg.kind === 'path'
          ? { kind: 'path', path: motionPath(arg.effect, (model?.size?.height || 720) / (model?.size?.width || 1280)) }
          : { kind: arg.kind, effect: arg.effect };
        const ops = ids.map((id) => {
          const own = name === 'animate' ? (String(id) === String(selected) && currentAnim ? currentAnim : animations.find((a) => String(a.shapeId) === String(id))) : null;
          return own
            ? { op: 'setAnimation', slide: index, index: own.index, patch: look }
            : { op: 'addAnimation', slide: index, shape: id, spec: look };
        });
        const next = await apply(...ops);
        if (!next) return;
        const last = ops[ops.length - 1];
        const at = last.op === 'addAnimation' ? next.opResult : last.index;
        if (typeof at === 'number') {
          setAnimSel(at);
          setPreview({ kind: 'animation', key: Date.now(), only: at });
        }
        return;
      }
      // Insert → 3D Models: a model from a file, drawn by the suite's own renderer, put on the slide as its picture.
      case 'model3d': {
        const [file] = await shell.dialog.open({ title: t('common.insert-3d-model'), filters: [{ name: t('common.3d-models-gl'), extensions: ['glb', 'gltf'] }] });
        if (!file) return;
        try {
          const glb = await loadModelFile(shell, file);
          const drawer = await modelDrawer(glb);
          const view = DEFAULT_MODEL_VIEW;
          const size = drawer.size(view, MODEL_PICTURE);
          const png = await pngOf(drawer.draw({ view, ...size }));
          const W = model?.size?.width || 1280;
          const H = model?.size?.height || 720;
          const k = Math.min((W * 0.5) / size.width, (H * 0.6) / size.height);
          const w = Math.round(size.width * k);
          const h = Math.round(size.height * k);
          const name = String(file).split(/[\\/]/).pop().replace(/\.[^.]+$/, '') || t('common.3d-model');
          const next = await apply({ op: 'addModel3d', slide: index, model: glb, png, view, name, w, h, x: Math.round((W - w) / 2), y: Math.round((H - h) / 2) });
          if (typeof next?.opResult === 'number') {
            // Picked by the id the slide gives it, which is a string where the engine answers a number.
            const added = next.model?.slide?.shapes?.find((s) => String(s.id) === String(next.opResult));
            drawersRef.current.set(`${index}:${added?.id ?? next.opResult}`, drawer);
            setSelected(added?.id ?? next.opResult);
            setTab('model3d');
          }
        } catch (err) {
          toast(String(err?.message || err), { tone: 'warn', ms: 5000 });
        }
        return;
      }
      // 3D Model Views, Turn and Reset: the picked model drawn again at the new view, at its frame's size.
      // Picture Format → Edit in Image: the picture opened in Image, and put
      // back where it was, as wide, when Image saves it.
      case 'editInImage': {
        const shape = slide?.shapes?.find((s) => String(s.id) === String(arg?.shape ?? selected));
        if (!shape || shape.kind !== 'picture' || shape.media || shape.model3d || shape.object || shape.cameo || !doc) return;
        const at = index;
        await editInImage({
          shell,
          docId: doc.id,
          sourceOp: { op: 'pictureSource', slide: at, shape: shape.id },
          extra: { slide: at, width: 1280 },
          name: doc.name,
          toast,
          onBack: (back) => actRef.current?.('pictureBack', { slide: at, shape: shape.id, ...back }),
        }).catch((err) => toast(String(err?.message || err), { tone: 'bad' }));
        return;
      }
      case 'pictureBack': {
        const next = await apply({ op: 'replacePicture', slide: arg.slide, shape: arg.shape, data: arg.bytes, contentType: arg.contentType, aspect: arg.width > 0 && arg.height > 0 ? arg.height / arg.width : null });
        if (next) toast(t('common.picture-edited-image'), { tone: 'good' });
        return;
      }
      case 'model3dView': {
        const shape = slide?.shapes?.find((s) => String(s.id) === String(arg?.shape ?? selected));
        if (!shape?.model3d) return;
        const was = shape.model3d.view || {};
        const spec = arg?.view ?? arg;
        const wrap = (deg) => Math.round((((deg % 360) + 540) % 360 - 180) * 10) / 10;
        const view = spec === 'reset' ? DEFAULT_MODEL_VIEW
          : spec?.turn ? { yaw: wrap((was.yaw || 0) + spec.turn.yaw), pitch: Math.max(-90, Math.min(90, (was.pitch || 0) + spec.turn.pitch)), roll: was.roll || 0 }
          : { yaw: wrap(spec.yaw || 0), pitch: Math.max(-90, Math.min(90, spec.pitch || 0)), roll: spec.roll || 0 };
        try {
          const drawer = await drawerFor(shape);
          const g = shape.geometry;
          const k = Math.min(2, 1400 / Math.max(g.w, g.h));
          const png = await pngOf(drawer.draw({ view, width: Math.max(1, Math.round(g.w * k)), height: Math.max(1, Math.round(g.h * k)) }));
          await apply({ op: 'setModel3dView', slide: index, shape: shape.id, png, view });
        } catch (err) {
          toast(String(err?.message || err), { tone: 'warn', ms: 5000 });
        }
        return;
      }
      // Insert → Cameo: a shape the show fills with the camera, picked, on Camera Format.
      case 'cameo': {
        const next = await apply({ op: 'addCameo', slide: index });
        const added = next?.model?.slide?.shapes?.find((s) => String(s.id) === String(next.opResult));
        if (added) { setSelected(added.id); setTab('cameraFormat'); }
        return;
      }
      // Camera Format → Preview: the camera, live, in the slide's cameos here.
      case 'cameoPreview': patchView((v) => ({ cameoPreview: !v.cameoPreview })); return;
      // Camera Format → Camera Styles: the picked cameo's outline.
      case 'cameoShape': {
        const shape = slide?.shapes?.find((s) => String(s.id) === String(selected));
        if (shape?.cameo) await apply({ op: 'setCameoShape', slide: index, shape: shape.id, preset: arg });
        return;
      }
      // Effect Options, Start, Duration and Delay: the current effect changed.
      case 'animPatch': {
        if (!currentAnim) return;
        await apply({ op: 'setAnimation', slide: index, index: currentAnim.index, patch: arg });
        if (arg.direction !== undefined) setPreview({ kind: 'animation', key: Date.now(), only: currentAnim.index });
        return;
      }
      // Effect Options → Sequence: the words as one object, all at once, or paragraph by paragraph.
      case 'animSequence': {
        if (!currentAnim) return;
        const next = await apply({ op: 'setAnimationSequence', slide: index, index: currentAnim.index, how: arg });
        if (typeof next?.opResult === 'number') {
          setAnimSel(next.opResult);
          setPreview({ kind: 'animation', key: Date.now() });
        }
        return;
      }
      // Move Earlier / Move Later, or a row dropped elsewhere in the pane.
      case 'animMove': {
        const from = arg?.from ?? currentAnim?.index;
        if (from == null) return;
        const next = await apply({ op: 'moveAnimation', slide: index, index: from, to: arg?.to ?? arg });
        if (typeof next?.opResult === 'number') setAnimSel(next.opResult);
        return;
      }
      case 'animRemove': {
        const at = arg ?? currentAnim?.index;
        if (at == null) return;
        await apply({ op: 'removeAnimation', slide: index, index: at });
        setAnimSel(null);
        return;
      }
      // A row in the Animation Pane or a number on the stage: that effect, and its shape selected.
      case 'animSelect': {
        const e = animations[arg];
        if (!e) return;
        setAnimSel(arg);
        if (e.shapeId != null) setSelected(e.shapeId);
        return;
      }
      // A row's own menu in the Animation Pane: its start, or out.
      case 'animMenu': {
        const e = animations[arg.index];
        if (!e) return;
        menu.open(arg.ev, [
          ...[['onClick', t('slides.start-on-click')], ['withPrevious', t('slides.start-with-previous')], ['afterPrevious', t('slides.start-after-previous')]].map(([trigger, label]) => ({
            label,
            icon: e.trigger === trigger ? 'check' : undefined,
            run: () => apply({ op: 'setAnimation', slide: index, index: arg.index, patch: { trigger } }),
          })),
          '-',
          { label: t('common.remove'), icon: 'trash', run: () => act('animRemove', arg.index) },
        ]);
        return;
      }
      // The Animation Painter: armed with the selected shape's effects, put
      // on the next shape clicked in place of its own.
      case 'animPainter': {
        if (animPainter) { setAnimPainter(null); return; }
        const own = animations.filter((a) => String(a.shapeId) === String(selected) && a.known);
        if (!own.length) return toast(t('slides.shape-no-animation'), { ms: 3500 });
        setAnimPainter(own.map(({ kind, effect, direction, trigger, duration, delay }) => ({ kind, effect, direction, trigger, duration, delay })));
        return;
      }
      case 'animPaint': {
        const specs = animPainter;
        setAnimPainter(null);
        if (!specs || !arg) return;
        await apply(
          { op: 'removeShapeAnimations', slide: index, shape: arg.id },
          ...specs.map((spec) => ({ op: 'addAnimation', slide: index, shape: arg.id, spec })),
        );
        setSelected(arg.id);
        setAnimSel(null);
        return;
      }
      default:
        toast(t('common.name-not-wired', { name }), { ms: 3000 });
    }
  };

  actRef.current = act;
  // Review → Check Accessibility and Spelling (slides/review.js).
  const review = useSlidesReview({ shell, doc, model, apply, toast, index, setIndex, setSelected, patchView, caret: lastCaret, commitText });
  reviewRef.current = review;
  // Review → Redact (redact.js): the slide's words and pictures as the marks find them.
  const redactAdapter = useMemo(() => ({
    pageRoot: () => document.querySelector('.sl-stage .sl-slide'),
    selectionText: () => window.getSelection()?.toString() || (selectedShape?.text?.paragraphs || []).map((p) => p.plain).join('\n'),
    pictureSelector: '.sl-slide [data-shape]',
    pictureEls: () => [...document.querySelectorAll('.sl-stage .sl-slide svg g[data-shape]')].filter((g) => g.querySelector('image')),
    pictureAt: (el) => {
      // Pressed on the shape's hit box or on its drawing: the picture is the image drawn for that shape.
      const id = el.closest?.('[data-shape]')?.getAttribute('data-shape');
      const shape = id != null && (slide?.shapes || []).find((s) => String(s.id) === id && s.picture);
      const image = shape ? [...document.querySelectorAll('.sl-stage .sl-slide svg g[data-shape]')].find((g) => g.getAttribute('data-shape') === id)?.querySelector('image') : null;
      const href = image?.getAttribute('href');
      if (!shape || !href) return null;
      const ext = shape.picture.part.split('.').pop().toLowerCase();
      return { part: shape.picture.part, href, el: image, type: ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg', name: shape.name || shape.picture.part.split('/').pop() };
    },
    version: model,
  }), [model, slide, selectedShape]);
  const redaction = useRedaction({ app: 'slides', shell, doc, toast, adapter: redactAdapter });
  // The show's pen (slides/show-ink.js): what was drawn kept on its slides as ink, if the person says so.
  const showInk = useShowInk({
    present,
    index,
    size: model?.size,
    onKeep: async (list) => {
      for (const { slide: at, strokes } of list) await apply({ op: 'addInk', slide: at, strokes: strokes.map((s) => ({ points: s.points, color: s.color, width: s.width, alpha: s.alpha, cap: s.cap })) });
      toast(t('slides.ink-annotations-kept'), { tone: 'good', ms: 3200 });
    },
  });

  // Every hook above, every early return below. This return sat above the
  // formatting memo, so a file the engine refused made React throw
  // "rendered fewer hooks than expected" and the person got a blank window
  // instead of the reason — for a truncated deck, twenty seconds of nothing.
  if (startPage) {
    return (
      <AppFrame app={app} shell={shell} title={APPS.slides.short} menu={appMenu}>
        <StartPage shell={shell} app="slides" />
        <style>{START_PAGE_CSS}</style>
      </AppFrame>
    );
  }

  if (error) {
    return (
      <AppFrame app={app} shell={shell} title={APPS.slides.short} menu={appMenu}>
        <Empty icon={lockedOut ? 'lock' : 'slides'} title={lockedOut ? t('slides.presentation-password') : t('common.file-could-not')} action={lockedOut ? <LockedAction /> : null}>{error}</Empty>
      </AppFrame>
    );
  }

  // A presenter window draws only the speaker's side. It shares the document
  // session, so nothing is opened twice and nothing can drift.
  if (presenterFor) {

    return (
      <AppFrame app={app} shell={shell} title={t('slides.presenter-view')} menu={appMenu}>
        <Presenter shell={shell} docId={presenterFor} />
      </AppFrame>
    );
  }

  if (present && slide) {
    // Insert → Action: a click on a shape that has one does what it says —
    // in a kiosk too, where it is how a visitor finds the way — instead of
    // moving the show on. Its own shape first, then the groups it is in.
    const actioned = (slide.shapes || []).filter((s) => s.action && s.action.kind !== 'other');
    const runAction = (e) => {
      const hit = e.target?.closest?.('[data-shape]');
      if (!hit || !actioned.length) return false;
      const ids = [hit.getAttribute('data-shape'), ...(hit.getAttribute('data-groups') || '').split(' ').filter(Boolean)];
      const shape = ids.map((id) => actioned.find((s) => String(s.id) === id)).find(Boolean);
      if (!shape) return false;
      const a = shape.action;
      const go = (i) => { if (i != null && i >= 0 && i < (model?.count || 0) && i !== index) goShow(i, 0); };
      if (a.kind === 'next') go(nextInShow(index, 1));
      else if (a.kind === 'previous') go(nextInShow(index, -1));
      else if (a.kind === 'first') go(nextShown(model, (showSet.range?.from ?? 1) - 2, 1));
      else if (a.kind === 'last') go(nextShown(model, showSet.range?.to ?? model.count, -1));
      else if (a.kind === 'lastViewed') go(lastViewed.current);
      else if (a.kind === 'slide') {
        // A zoom: back here at the end of its slide, or of its section for a Section or Summary Zoom.
        const zk = zoomKind(shape);
        if (zk) {
          const section = zk !== 'slide' ? (model?.sections || []).find((s) => s.slides.includes(a.slide)) : null;
          zoomReturn.current = { to: index, after: section ? section.slides[section.slides.length - 1] : a.slide };
        }
        go(a.slide);
      }
      else if (a.kind === 'end') setPresent(false);
      else if (a.kind === 'url') shell.shell.openExternal({ url: a.url }).catch(() => {});
      return true;
    };
    return (
      <div
        className="sl-present"
        onClick={(e) => {
          // Animations → Trigger: a click on a trigger shape plays its effects, not the next step.
          const hit = e.target?.closest?.('[data-shape]');
          if (hit && [hit.getAttribute('data-shape'), ...(hit.getAttribute('data-groups') || '').split(' ').filter(Boolean)].some((id) => showControl.current?.trigger?.(id))) return;
          if (runAction(e)) return;
          // Advance Slide → On Mouse Click off: a click still plays this
          // slide's animations but does not move the show off it (the keys
          // still do), as in PowerPoint.
          if (slide.transition?.advanceOnClick === false && stepHere() >= clicksHere()) return;
          showKeys.current.next();
        }}
      >
        <style>{CSS + MEDIA_CSS}</style>
        {actioned.length ? <style>{`${actioned.map((s) => `.sl-present [data-shape="${String(s.id).replace(/[^\w-]/g, '')}"]`).join(', ')} { cursor: pointer; }`}</style> : null}
        {/* A black screen is a thing speakers ask for by name: attention back on them. It hides the stage rather than dropping it, so coming back does not replay the transition. */}
        <ShowStage slide={slide} size={model.size} step={showStep} hidden={blank} onSettled={setSettled} control={showControl} mediaControls={model?.showSettings?.mediaControls !== false} narration={!recording && model?.showSettings?.narration !== false} />
        {showInk.overlay}
        {recording ? <><style>{RECORD_CSS}</style><RecordingBar startedAt={recording.startedAt} slideAt={recording.slideAt} paused={recording.paused} onPause={() => act('recordPause')} onStop={() => setPresent(false)} /></> : null}
        <div className="sl-present-bar">
          {led ? t('slides.total-driven-presenter', { at: index + 1, total: model.count }) : t('slides.total-press-esc', { at: index + 1, total: model.count })}
        </div>
        {rehearsing && rehearse.current ? (
          <div className="sl-rehearse" role="timer" aria-label={t('slides.rehearsal')}>
            <span>{t('common.recording')}</span>
            <b className="sl-rehearse-slide">{clockOf(Date.now() - rehearse.current.slideAt)}</b>
            <span>{t('slides.this-slide')}</span>
            <b className="sl-rehearse-total">{clockOf(Date.now() - rehearse.current.startedAt)}</b>
            <span>{t('slides.in-all')}</span>
          </div>
        ) : null}
      </div>
    );
  }

  return (
    <AppFrame
      app={app}
      shell={shell}
      title={doc?.name || APPS.slides.short}
      subtitle={doc?.converted ? t('common.from-format', { format: doc.converted.from.toUpperCase() }) : null}
      dirty={doc?.dirty}
      menu={appMenu}
      ribbon={
        <SlidesRibbon
          ink={ink}
          tab={tab}
          setTab={setTab}
          model={model}
          doc={doc}
          commands={commands}
          shell={shell}
          menu={menu}
          save={save}
          openFile={openFile}
          exportAs={exportAs}
          act={act}
          view={{ ...view, ...(deckChanges?.list?.length ? { changes: deckChanges.list.length } : {}), unread: commentsRead.unread.size }}
          index={index}
          selected={selected}
          selectedIds={selectedIds}
          format={format}
          canPaste={Boolean(clip)}
          painter={Boolean(painter)}
          animation={currentAnim}
          animPainter={Boolean(animPainter)}
          addSlide={addSlide}
          insertPicture={insertPicture}
          presentWithNotes={presentWithNotes}
          redaction={redaction}
          monitorName={monitorName}

          setPresent={setPresent}
          setNotesOpen={setNotesOpen}
          designStrip={designStrip}
          masterView={model?.masterView || null}
          masterPart={masterPart}
          review={review}
        />
      }
      status={
        <>
          <span>{doc?.path || t('common.not-saved-yet')}</span>
          <TemplateHelp shell={shell} />
          <Spacer />
          {model?.masterView ? (() => {
            const item = model.masterView.items.find((it) => it.part === masterPart);
            if (item?.kind === 'notes' || item?.kind === 'handout') return <Chip>{item.kind === 'notes' ? t('slides.notes-master-printed') : tn(view.handoutPer || 6, 'slides.handout-master-count')}</Chip>;
            return <Chip>{item?.kind === 'layout' ? tn(item.used, 'slides.name-layout-used-count', { name: item.name }) : item?.name ? t('slides.name-used-every', { name: item.name }) : t('slides.slide-master-used')}</Chip>;
          })() : <Chip>{t('slides.slide-total', { at: index + 1, total: model?.count ?? 0 })}</Chip>}
          {slide?.shapes ? <Chip>{tn(slide.shapes.length, 'slides.count-shape')}</Chip> : null}
          {review.status}
          <ZoomSlider value={view.zoom ?? fit} min={0.25} max={3} onChange={(v) => act('zoom', v)} onReset={() => act('zoom', null)} resetLabel={t('common.fit-to-window')} />
        </>
      }
    >
      {busy || !model ? (
        <div style={{ flex: 1, display: 'grid', placeItems: 'center' }}>
          <Spinner style={{ width: 22, height: 22 }} />
        </div>
      ) : (
        <>
          <style>{CSS + DESIGN_CSS + COMMENTS_CSS + EQUATION_CSS + HANDOUT_CSS + MEDIA_CSS + INK_CSS}</style>
          {/* Review → Hide Ink: the strokes out of sight on the stage, and nothing else changed. */}
          {ink.hide && slide ? <style>{slide.shapes.filter(isInk).map((s) => `.sl-slide [data-shape="${String(s.id).replace(/[^\w-]/g, '')}"]`).join(', ') + ' { visibility: hidden; }'}</style> : null}
          {splitting ? <style>{SPLIT_CSS}</style> : null}
          {/* View → View Direction, right to left: the panes mirrored — the slides strip on the right — each pane's own content as it was. */}
          {view.rtl ? <style>{'.rw-body { direction: rtl; } .rw-body > * { direction: ltr; }'}</style> : null}
          <Panel width={view.railWidth || 196} resizable title={model.masterView ? ({ notes: t('slides.notes'), handout: t('slides.handout') }[model.masterView.kind] || t('slides.slide-master')) : t('common.slides')}>
            {model.masterView ? (
              <div className="sl-sorter sl-masterstrip">
                {model.masterView.items.map((it) => (
                  <button
                    key={it.part}
                    type="button"
                    className={`sl-thumb sl-mthumb sl-mthumb-${it.kind}${it.part === masterPart ? ' active' : ''}`}
                    data-part={it.part}
                    onClick={() => act('masterSelect', it.part)}
                    onContextMenu={(e) => {
                      if (it.kind !== 'master' && it.kind !== 'layout') return;
                      act('masterSelect', it.part);
                      menu.open(e, [
                        { label: t('slides.insert'), icon: 'plus', run: () => act('insertLayout') },
                        { label: t('common.rename-2'), icon: 'textbox', run: () => setPartRename({ part: it.part, name: it.name, kind: it.kind }) },
                        ...(it.kind === 'layout' ? [{ label: it.used ? tn(it.used, 'slides.delete-used-count') : t('slides.delete-layout'), icon: 'trash', disabled: it.used > 0, run: () => act('deleteLayout') }] : []),
                      ]);
                    }}
                  >
                    <span className="sl-thumb-card" data-tip={it.kind === 'master' ? t('slides.name-every-layout', { name: it.name }) : tn(it.used, 'slides.name-layout-used', { name: it.name })}>
                      {it.thumbnail ? <Markup as="span" className="sl-thumb-pic" html={it.thumbnail} /> : <span className="sl-thumb-title">{it.name}</span>}
                    </span>
                    <span className="sl-mthumb-name">{it.name}{it.kind === 'layout' && it.used ? <span className="sl-mthumb-used">{it.used}</span> : null}</span>
                  </button>
                ))}
              </div>
            ) : (
            <div className={`sl-sorter${slideShape?.portrait ? ' portrait' : ''}`} style={slideShape?.style}>
              {(model.outline || []).map((o, i) => (
                <React.Fragment key={o.part || i}>
                  {sectionHeading(model, o, i, (s) => setSectionRename({ section: s.index, name: s.name }), () => setIndex(i))}
                  {/* The slide drawn small stands beside its button, not inside it: the button over it is named for the slide and holds no words of its own, so what a screen reader or voice control hears is all its name (WCAG 2.5.3). */}
                  <div
                    className={`sl-thumb${i === index ? ' active' : ''}${o.hidden ? ' hidden' : ''}`}
                    onClick={() => setIndex(i)}
                    onContextMenu={(e) => menu.open(e, menuItems(commands, ['slide.new', 'slide.delete']))}
                  >
                    <button
                      type="button"
                      className="sl-thumb-hit"
                      aria-label={`${t('slides.slide-number-2', { number: i + 1 })}: ${o.title || t('slides.untitled-slide')}`}
                      aria-current={i === index ? 'true' : undefined}
                    />
                    <span className="sl-thumb-n">
                      {i + 1}
                      {/* PowerPoint's little star under the number: this slide has a transition. */}
                      {/* Review → Show Changes: this slide is different since the deck was last open here. */}
                      {deckChanges?.list?.some((c) => c.index === i) ? <><style>{CHANGES_CSS}</style><span className="sl-thumb-chg" data-changed="1" title={t('slides.different-since-deck')} /></> : null}
                      {commentCount.get(i) ? <span className="sl-thumb-cm" data-comments={commentCount.get(i)} title={tn(commentCount.get(i), 'common.count-comment')}><Icon name="reply" size={10} /></span> : null}
                      {o.transition || o.animated ? <span className="sl-thumb-fx" data-fx={[o.transition ? 'transition' : null, o.animated ? 'animations' : null].filter(Boolean).join(' ')} title={[o.transition ? t('common.transition-name', { name: describeTransition({ type: o.transition }) }) : null, o.animated ? t('slides.has-animations') : null].filter(Boolean).join(' · ')}><Icon name="star" size={10} /></span> : null}
                    </span>
                    {/* The drawn slide is a picture of what the button's name says: kept from screen readers, so the name is the whole of what is read (WCAG 2.5.3). */}
                    <span aria-hidden="true" style={{ display: 'contents' }}>
                    <span className="sl-thumb-card" title={o.hidden ? t('slides.title-hidden', { title: o.title || t('slides.slide-number-2', { number: i + 1 }) }) : o.title || t('slides.slide-number-2', { number: i + 1 })}>
                      {o.thumbnail
                        ? <Markup as="span" className="sl-thumb-pic" html={o.thumbnail} />
                        : <span className="sl-thumb-title">{o.title || t('slides.untitled-slide')}</span>}
                    </span>
                    </span>
                  </div>
                </React.Fragment>
              ))}
              {emptySectionHeadings(model, (s) => setSectionRename({ section: s.index, name: s.name }))}
            </div>
            )}
          </Panel>

          <Content>
            {/* A strip over the slide: as a child of the window's row it stood as a column beside the slides. */}
            {view.readingAloud ? <ReadAloudBar shell={shell} reader={reader()} state={readState} onClose={() => act('readAloud', 'stop')} /> : null}
            <div
              className={`sl-stage tone-${view.tone || 'colour'}`}
              ref={stageRef}
              tabIndex={0}
              role="group"
              aria-label={`${t('slides.slide-number-2', { number: index + 1 })}: ${model.outline?.[index]?.title || t('slides.untitled-slide')}`}
              data-f6-home=""
              onMouseDown={(e) => { if (e.target === e.currentTarget) setSelected(null); }}
              // The slide where no shape answers: Paste, and from the keyboard Cut and Copy of the shape picked.
              onContextMenu={(e) => {
                if (e.defaultPrevented || e.target.closest?.('input, textarea, [contenteditable="true"]')) return;
                const picked = !editing && selectedShape && !e.clientX && !e.clientY;
                menu.open(e, editItems({
                  cut: picked ? () => actRef.current('cutShape') : null,
                  copy: picked ? () => actRef.current('copyShape') : null,
                  paste: clip ? () => actRef.current('pasteShape') : null,
                }));
              }}
              onKeyDown={(e) => {
                // The keyboard on the stage: arrows nudge the selected shape
                // (a pixel, ten with Shift), Delete removes it, Escape lets go.
                if (!editing && (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'v') { e.preventDefault(); act('pasteShape'); return; }
                if (editing || !selectedShape) return;
                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') { e.preventDefault(); act('copyShape'); return; }
                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'x') { e.preventDefault(); act('cutShape'); return; }
                // Alt+Left/Alt+Right: PowerPoint's own keyboard rotate, 15° a press.
                if (e.altKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
                  e.preventDefault();
                  act('rotateBy', e.key === 'ArrowLeft' ? -15 : 15);
                  return;
                }
                const step = e.shiftKey ? 10 : 1;
                const nudge = { ArrowLeft: { dx: -step }, ArrowRight: { dx: step }, ArrowUp: { dy: -step }, ArrowDown: { dy: step } }[e.key];
                if (nudge) { e.preventDefault(); act('nudge', nudge); }
                else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); act('deleteShape'); }
                // Escape leaves Edit Points first, the shape still picked, as in PowerPoint.
                else if (e.key === 'Escape') { if (points) setPoints(null); else if (painter) setPainter(null); else if (animPainter) setAnimPainter(null); else setSelected(null); }
              }}
            >
              {findOpen ? (
                <FindPane
                  key={findOpen}
                  mode={findOpen}
                  onClose={() => { setFindOpen(false); setFindHit(null); }}
                  onSearch={(text, matchCase, matchDiacritics) => (doc ? shell.doc.deckFind({ id: doc.id, query: text, options: { matchCase, matchDiacritics } }) : Promise.resolve([]))}
                  onGoto={(hit) => {
                    setFindHit(hit ? hit.shape : null);
                    if (!hit) return;
                    if (hit.slide === index) setSelected(hit.shape);
                    else { pendingSelect.current = hit.shape; setIndex(hit.slide); }
                  }}
                  onReplaceOne={async (hit, replacement) => {
                    const next = await apply({ op: 'replaceHit', hit, replacement });
                    return Boolean(next?.opResult);
                  }}
                  onReplaceAll={async (find, replace, matchCase, matchDiacritics) => {
                    const next = await apply({ op: 'replaceAllHits', find, replace, matchCase, matchDiacritics });
                    return next?.opResult ?? 0;
                  }}
                />
              ) : null}
              {slide && !masterPart && view.mode === 'sorter' ? (
                <div className="sl-sortergrid" style={slideShape?.style}>
                  {(model.outline || []).map((o, i) => (
                    <React.Fragment key={o.part || i}>
                      {sectionHeading(model, o, i, (s) => setSectionRename({ section: s.index, name: s.name }), () => setIndex(i))}
                      <button type="button" className={`sl-sortercard${i === index ? ' active' : ''}${o.hidden ? ' hidden' : ''}`} onClick={() => { setIndex(i); patchView({ mode: 'normal' }); }} title={o.hidden ? t('slides.title-hidden', { title: o.title || t('slides.slide-number-2', { number: i + 1 }) }) : o.title || t('slides.slide-number-2', { number: i + 1 })}>
                        {o.thumbnail ? <Markup as="span" className="sl-thumb-pic" html={o.thumbnail} /> : <span className="sl-thumb-title">{o.title || t('slides.untitled-slide')}</span>}
                        <span className="sl-sortern">{i + 1}</span>
                        {o.transition || o.animated ? <span className="sl-sorterfx" title={o.transition && o.animated ? t('slides.slide-transition-animations') : o.transition ? t('slides.slide-transition') : t('slides.slide-animations')}><Icon name="star" size={11} /></span> : null}
                      </button>
                    </React.Fragment>
                  ))}
                  {emptySectionHeadings(model, (s) => setSectionRename({ section: s.index, name: s.name }))}
                </div>
              ) : slide && !masterPart && view.mode === 'outline' ? (
                <div className="sl-outline">
                  {(model.outline || []).map((o, i) => (
                    <button key={o.part || i} type="button" className={`sl-outlineitem${i === index ? ' active' : ''}`} onClick={() => setIndex(i)}>
                      <span className="sl-sortern">{i + 1}</span>
                      <span className="grow">
                        <div className="sl-outlinetitle">{o.title || t('slides.untitled-slide')}</div>
                        {i === index ? slide.shapes.filter((s) => s.text).map((s) => s.text.paragraphs.map((p) => p.plain).join(' ')).filter((t) => t && t !== o.title).map((t, k) => <div key={k} className="sl-outlinetext">{t}</div>) : null}
                      </span>
                    </button>
                  ))}
                </div>
              ) : slide ? (
                <div className="sl-fit" style={{ width: Math.round(model.size.width * (view.zoom ?? fit)), height: Math.round(model.size.height * (view.zoom ?? fit)) }}>
                {view.ruler ? <><div className="sl-ruler-h" /><div className="sl-ruler-v" /></> : null}
                <div
                  className="sl-slide"
                  style={{ width: model.size.width, height: model.size.height, transform: `scale(${view.zoom ?? fit})`, transformOrigin: 'top left' }}
                  // A press on the slide where no shape is (the drawing itself, not a
                  // shape's hit area) lets go of the selection, as PowerPoint does.
                  onMouseDown={(e) => { if (e.button === 0 && !e.shiftKey && !e.ctrlKey && !e.metaKey && e.target.closest?.('.sl-svg')) setSelected(null); }}
                >
                  <Markup className="sl-svg" html={slide.svg} />
                  {/* Camera Format → Preview: the camera, live, in each cameo on the stage. */}
                  {view.cameoPreview && !preview ? <><style>{CAMEO_CSS}</style><CameoLayer shapes={slide.shapes} /></> : null}
                  {/* Videos and sounds: a play bar under each, as PowerPoint draws one. */}
                  {!model.masterView ? <StageMedia shapes={slide.shapes} /> : null}
                  {placing ? (
                    <ShapeDraw
                      size={model.size}
                      preset={placing}
                      onDone={(spec) => act('addShape', { preset: placing, ...spec })}
                      onCancel={() => setPlacing(null)}
                    />
                  ) : null}
                  {/* Draw: the pen surface while a pen, the Eraser or the Lasso is in hand; the Ruler on its own otherwise. */}
                  {ink.tool && !model.masterView ? (
                    <InkSurface
                      size={model.size}
                      tool={ink.tool}
                      pen={ink.pens.find((p) => p.id === ink.penId) || ink.pens[0]}
                      ruler={ink.ruler}
                      onRuler={(ruler) => setInk((v) => ({ ...v, ruler }))}
                      touch={ink.touch}
                      shapes={slide.shapes}
                      onStroke={(points, straight) => act('inkStroke', { points, straight })}
                      onErase={(ids) => apply({ op: 'removeShapes', slide: index, shapes: ids })}
                      onLasso={(ids) => { setSelectedIds(ids); setInk((v) => ({ ...v, tool: null })); }}
                    />
                  ) : ink.ruler && !model.masterView ? <RulerOverlay ruler={ink.ruler} size={model.size} onChange={(ruler) => setInk((v) => ({ ...v, ruler }))} /> : null}
                  {/* Transitions → Preview: the slide before (or black) into this one, over the stage. */}
                  {preview?.kind === 'transition' && slide.transition ? (
                    <TransitionPreview key={preview.key} fromSvg={index > 0 ? model.outline?.[index - 1]?.thumbnail || '' : ''} toSvg={slide.svg} transition={slide.transition} onDone={() => setPreview(null)} />
                  ) : null}
                  {/* Animations → Preview: the slide's sequence (or the effect just picked) played over the stage. */}
                  {preview?.kind === 'animation' && animations.length ? (
                    <AnimationPreview key={preview.key} slide={slide} size={model.size} only={preview.only} onDone={() => setPreview(null)} />
                  ) : null}
                  {model.masterView?.kind === 'handout' ? <HandoutSlots size={model.size} slide={model.slideSize || null} per={view.handoutPer || 6} /> : null}
                  {view.gridlines ? <div className="sl-gridlines" /> : null}
                  {view.guides ? <div className="sl-guides" /> : null}
                  {/* Review → Compare: a marker by each shape the reviewer changed. */}
                  {model.review && !model.masterView ? <><style>{REVISIONS_CSS}</style><ReviewMarkers review={model.review} slideId={model.slideId} shapes={slide.shapes} scale={view.zoom ?? fit} onDecide={(ids, accept) => act('reviewDecide', { ids, accept })} /></> : null}
                  {/*
                    Every top-level shape gets a hit area over the drawing —
                    a shape inside a group does not get one of its own, so a
                    click anywhere on a group's members selects the group,
                    the way PowerPoint's own does. Click selects (Shift or
                    Ctrl adds or removes one from the selection), drag moves
                    (the whole selection together, when the one pressed is
                    already part of it), a double-click on words edits them.
                    A single selection wears eight handles and a rotation
                    handle; several share one dashed frame.
                  */}
                  {slide.shapes.filter((s) => s.geometry && !s.hidden && s.groupId == null).map((s) => {
                    const g = drag?.id === s.id ? drag.g : groupDrag?.boxes?.get(s.id) ?? s.geometry;
                    return (
                      <button
                        key={s.id}
                        type="button"
                        className={`sl-hit${selectedIds.includes(s.id) ? ' selected' : ''}${selected === s.id ? ' primary' : ''}${drag?.id === s.id || groupDrag?.ids?.includes(s.id) ? ' dragging' : ''}${findHit === s.id ? ' find-current' : ''}`}
                        data-shape={s.id}
                        // Turned with the shape about its centre, so a press inside the
                        // turned outline takes hold of it and the upright box's empty
                        // corners do not; its ring is the selection frame.
                        style={{ left: g.x, top: g.y, width: g.w, height: g.h, transform: g.rot ? `rotate(${g.rot}deg)` : undefined }}
                        onMouseDown={(e) => { if (e.shiftKey || e.ctrlKey || e.metaKey) return; startGroupDrag(e, s); }}
                        onClick={(e) => {
                          if ((e.ctrlKey || e.metaKey) && linkOf(s)) { shell.shell.openExternal({ url: linkOf(s) }); return; }
                          if (painter) { paintShape(s); return; }
                          if (animPainter) { act('animPaint', s); return; }
                          if (e.shiftKey || e.ctrlKey || e.metaKey) { toggleSelected(s.id); return; }
                          setSelected(s.id);
                        }}
                        onDoubleClick={() => {
                          if (s.kind === 'chart') { setSelected(s.id); setChartDataOpen(s.id); return; }
                          // A QR Code opens its dialog again, its text, level and colour as they were.
                          if (qrOf(s)) { setSelected(s.id); setQrDialog({ shape: s.id, initial: { ...qrOf(s), size: Math.round(s.geometry?.w || 192) } }); return; }
                          if (s.object) { setSelected(s.id); act('openObject', s); return; }
                          // An equation opens in the equation editor, in its linear form.
                          const eq = (s.text?.paragraphs || []).flatMap((p) => p.runs || []).find((r) => r.math);
                          if (eq && !masterPart) { setSelected(s.id); setEquationOpen({ shape: s.id, initial: eq.math.linear || '', display: eq.math.display !== false }); return; }
                          if (s.text) setEditing({ id: s.id, text: s.text.paragraphs.map((p) => p.plain).join('\n') });
                        }}
                        onContextMenu={(e) => {
                          if (!selectedIds.includes(s.id)) setSelected(s.id);
                          menu.open(e, [
                            ...editItems({
                              cut: () => actRef.current('cutShape'),
                              copy: () => actRef.current('copyShape'),
                              paste: clip ? () => actRef.current('pasteShape') : null,
                            }),
                            '-',
                            ...(s.text ? [{ label: t('slides.edit-text'), icon: 'textbox', run: () => setEditing({ id: s.id, text: s.text.paragraphs.map((p) => p.plain).join('\n') }) }] : []),
                            ...(s.kind === 'chart' ? [{ label: t('slides.edit-data'), icon: 'table', run: () => { setSelected(s.id); setChartDataOpen(s.id); } }] : []),
                            { label: t('slides.format-shape'), icon: 'wand', run: () => { setSelected(s.id); actRef.current('formatPane'); } },
                            { label: t('slides.edit-points'), icon: 'shape', disabled: !canEditPoints(s), run: () => editPoints(s) },
                            { label: t('common.edit-alt-text'), icon: 'textbox', run: () => { setSelected(s.id); review.openAltText({ slide: index, shape: s.id }); } },
                            { label: t('slides.bring-to-front'), icon: 'chevronUp', run: () => { setSelected(s.id); apply({ op: 'reorderShape', slide: index, shape: s.id, to: 'front' }); } },
                            { label: t('slides.send-to-back'), icon: 'chevronDown', run: () => { setSelected(s.id); apply({ op: 'reorderShape', slide: index, shape: s.id, to: 'back' }); } },
                            '-',
                            { label: t('common.group'), icon: 'grid', disabled: selectedIds.length < 2, run: () => actRef.current('group') },
                            { label: t('common.ungroup'), icon: 'grid', disabled: s.kind !== 'group', run: () => actRef.current('ungroup') },
                            '-',
                            { label: t('slides.delete-shape'), icon: 'trash', run: () => actRef.current('deleteShape') },
                          ]);
                        }}
                        title={s.text
                          ? (linkOf(s) ? t('slides.name-drag-move-double-click', { name: s.name || t('common.shape'), link: linkOf(s) }) : t('slides.name-drag-move-double', { name: s.name || t('common.shape') }))
                          : (linkOf(s) ? t('slides.name-drag-move-ctrl', { name: s.name || s.kind, link: linkOf(s) }) : t('slides.name-drag-move', { name: s.name || s.kind }))}
                      />
                    );
                  })}
                  {/*
                    A table draws its own grid in the SVG; a transparent hit
                    layer per cell sits over it, so a double-click edits that
                    cell in place and a right-click offers the row and
                    column verbs, the way PowerPoint's own table does.
                  */}
                  {slide.shapes.filter((s) => s.kind === 'table' && s.table && !s.hidden).flatMap((s) =>
                    s.table.cells.flatMap((row, ri) => row.map((cell, ci) => (
                      <div
                        key={`${s.id}-${ri}-${ci}`}
                        className="sl-cell-hit"
                        data-row={ri}
                        data-col={ci}
                        style={cell.box ? { left: cell.box.x, top: cell.box.y, width: cell.box.w, height: cell.box.h } : {}}
                        onMouseDown={(e) => { setSelected(s.id); startDrag(e, s, 'move'); }}
                        onDoubleClick={(e) => {
                          e.stopPropagation();
                          setSelected(s.id);
                          setEditing({ id: s.id, row: ri, col: ci, text: (cell.paragraphs || []).map((p) => p.plain).join('\n') });
                        }}
                        onContextMenu={(e) => {
                          setSelected(s.id);
                          menu.open(e, [
                            ...editItems({
                              cut: () => actRef.current('cutShape'),
                              copy: () => actRef.current('copyShape'),
                              paste: clip ? () => actRef.current('pasteShape') : null,
                            }),
                            '-',
                            { label: t('common.insert-row-above'), run: () => act('tableRow', { shape: s.id, at: ri }) },
                            { label: t('common.insert-row-below'), run: () => act('tableRow', { shape: s.id, at: ri + 1 }) },
                            { label: t('common.insert-column-left'), run: () => act('tableColumn', { shape: s.id, at: ci }) },
                            { label: t('common.insert-column-right'), run: () => act('tableColumn', { shape: s.id, at: ci + 1 }) },
                            '-',
                            { label: t('common.delete-row'), run: () => act('tableRow', { shape: s.id, at: ri, remove: true }) },
                            { label: t('common.delete-column'), run: () => act('tableColumn', { shape: s.id, at: ci, remove: true }) },
                          ]);
                        }}
                        title={t('slides.double-click-edit')}
                      />
                    )))
                  )}
                  {/* Several selected: one dashed frame around all of them, turned ones by their turned outlines, no resize handles of its own. */}
                  {selectedIds.length > 1
                    ? (() => {
                        const boxes = selectedIds
                          .map((id) => (drag?.id === id ? drag.g : groupDrag?.boxes?.get(id)) ?? slide.shapes.find((s) => s.id === id)?.geometry)
                          .filter(Boolean)
                          .map((b) => frameBounds(b, b.rot || 0))
                          .map((b) => ({ x: b.x, y: b.y, w: b.w, h: b.h }));
                        if (!boxes.length) return null;
                        const x = Math.min(...boxes.map((b) => b.x));
                        const y = Math.min(...boxes.map((b) => b.y));
                        const r = Math.max(...boxes.map((b) => b.x + b.w));
                        const b2 = Math.max(...boxes.map((b) => b.y + b.h));
                        return <div className="sl-selection-frame" style={{ left: x, top: y, width: r - x, height: b2 - y, borderWidth: 1.5 / scale }} />;
                      })()
                    : null}
                  {selectedIds.length === 1 && selectedShape?.geometry && !selectedShape.hidden && !editing && points?.id !== selectedShape.id
                    ? (() => {
                        // The eight handles stand on the turned outline and turn with it.
                        const g = drag?.id === selectedShape.id ? drag.g : selectedShape.geometry;
                        const size = 9 / scale;
                        return frameHandles(g, g.rot || 0).map(({ name, x, y, cursor }) => (
                          <div
                            key={name}
                            className="sl-handle"
                            data-handle={name}
                            style={{ left: x - size / 2, top: y - size / 2, width: size, height: size, cursor, borderWidth: 1.5 / scale, transform: g.rot ? `rotate(${g.rot}deg)` : undefined }}
                            onMouseDown={(e) => startDrag(e, selectedShape, 'resize', name)}
                          />
                        ));
                      })()
                    : null}
                  {/* A 3D model's turn handle, in its middle; while it is dragged, the model drawn small at the view so far over its picture. */}
                  {selectedIds.length === 1 && selectedShape?.model3d && selectedShape.geometry && !selectedShape.hidden && !drag
                    ? (() => {
                        const g = selectedShape.geometry;
                        const size = 30 / scale;
                        return (
                          <React.Fragment>
                            {turn?.id === selectedShape.id && turn.url ? (
                              <>
                                <style>{`.sl-svg g[data-shape="${String(selectedShape.id).replace(/[^\w-]/g, '')}"] { visibility: hidden; }`}</style>
                                <img className="sl-model3d-preview" alt="" src={turn.url} style={{ left: g.x, top: g.y, width: g.w, height: g.h }} />
                              </>
                            ) : null}
                            <div
                              className="sl-model3d-handle"
                              style={{ left: g.x + g.w / 2 - size / 2, top: g.y + g.h / 2 - size / 2, width: size, height: size, borderWidth: 1.5 / scale }}
                              title={t('slides.drag-turn-3d')}
                              onMouseDown={(e) => startTurn(e, selectedShape)}
                            >
                              <Icon name="rotate" size={Math.round(16 / scale)} />
                            </div>
                          </React.Fragment>
                        );
                      })()
                    : null}
                  {/* The rotation handle: floats above the selection, orbiting with it as it turns. */}
                  {selectedIds.length === 1 && selectedShape?.geometry && !selectedShape.hidden && !editing && points?.id !== selectedShape.id
                    ? (() => {
                        const g = drag?.id === selectedShape.id ? drag.g : selectedShape.geometry;
                        // The stem runs from the top edge to the handle, turning with the
                        // shape; drawn from the centre it cut through the shape itself.
                        const r = rotateHandle(g, g.rot || 0, ROTATE_HANDLE_GAP);
                        const ex = r.stem.x;
                        const ey = r.stem.y;
                        const hx = r.x;
                        const hy = r.y;
                        const size = 10 / scale;
                        return (
                          <React.Fragment>
                            <div
                              className="sl-rotate-line"
                              style={{ left: ex, top: ey, width: ROTATE_HANDLE_GAP, height: 1.5 / scale, transformOrigin: '0 50%', transform: `rotate(${(g.rot || 0) - 90}deg)` }}
                            />
                            <div
                              className="sl-rotate-handle"
                              style={{ left: hx - size / 2, top: hy - size / 2, width: size, height: size }}
                              title={t('slides.drag-rotate-shape')}
                              onMouseDown={(e) => startRotate(e, selectedShape)}
                            />
                          </React.Fragment>
                        );
                      })()
                    : null}
                  {/* Edit Points: the outline and its points, over the shape. */}
                  {points && selectedShape?.id === points.id && selectedShape.geometry ? (
                    <>
                      <style>{POINTS_CSS}</style>
                      <PointsOverlay
                        shape={selectedShape}
                        commands={points.commands}
                        picked={points.picked}
                        scale={scale}
                        menu={menu}
                        onChange={(commands, picked) => setPoints((p) => (p ? { ...p, commands, picked } : p))}
                        onCommit={commitPoints}
                        onExit={() => setPoints(null)}
                      />
                    </>
                  ) : null}
                  {/*
                    The Animations tab's numbers beside each animated shape,
                    PowerPoint's own little tags: the click that starts the
                    effect (0 for one that starts with the slide), stacked
                    down the shape's left edge when it has several. A click
                    on one picks that effect.
                  */}
                  {/* Motion paths: the picked shape's paths drawn from its centre, green where each starts and red where it ends. */}
                  {tab === 'animations' && !preview && selectedShape?.geometry && animations.some((e) => e.kind === 'path' && String(e.shapeId) === String(selectedShape.id))
                    ? (() => {
                        const g = selectedShape.geometry;
                        let x0 = g.x + g.w / 2;
                        let y0 = g.y + g.h / 2;
                        const size = { width: model?.size?.width || 1280, height: model?.size?.height || 720 };
                        return (
                          <svg className="sl-motion-paths" width={size.width} height={size.height} viewBox={`0 0 ${size.width} ${size.height}`}>
                            {animations.filter((e) => e.kind === 'path' && e.path && String(e.shapeId) === String(selectedShape.id)).map((e) => {
                              const pts = pathPoints(e.path, size);
                              if (!pts.length) return null;
                              const ox = x0 - pts[0].x, oy = y0 - pts[0].y;
                              const d = pts.map((p, i) => `${i ? 'L' : 'M'}${(p.x + ox).toFixed(1)} ${(p.y + oy).toFixed(1)}`).join(' ');
                              const end = pts[pts.length - 1];
                              const start = { x: x0, y: y0 };
                              x0 = end.x + ox;
                              y0 = end.y + oy;
                              return (
                                <g key={`path-${e.index}`} className={currentAnim?.index === e.index ? 'current' : ''}>
                                  <path d={d} fill="none" strokeWidth={1.5 / scale} strokeDasharray={`${4 / scale} ${3 / scale}`} />
                                  <circle cx={start.x} cy={start.y} r={4 / scale} className="start" />
                                  <circle cx={x0} cy={y0} r={4 / scale} className="end" />
                                </g>
                              );
                            })}
                          </svg>
                        );
                      })()
                    : null}
                  {tab === 'animations' && animations.length && !preview
                    ? (() => {
                        const byShape = new Map();
                        const size = 17 / scale;
                        return animations.map((e) => {
                          const g = slide.shapes.find((s) => String(s.id) === String(e.shapeId))?.geometry;
                          if (!g) return null;
                          const k = byShape.get(e.shapeId) || 0;
                          byShape.set(e.shapeId, k + 1);
                          return (
                            <button
                              key={`anim-${e.index}`}
                              type="button"
                              className={`sl-anim-badge sl-an-${e.kind}${currentAnim?.index === e.index ? ' current' : ''}`}
                              data-anim={e.index}
                              data-shape={e.shapeId}
                              style={{ left: g.x - size - 3 / scale, top: g.y + k * (size + 2 / scale), width: size, height: size, fontSize: 10.5 / scale, borderRadius: 3 / scale, borderWidth: 1 / scale }}
                              title={e.kind === 'exit'
                                ? t('slides.group-name-exit', { group: e.group, name: e.name, trigger: TRIGGER_WORDS[e.trigger] || e.trigger })
                                : e.kind === 'emph'
                                  ? t('slides.group-name-emphasis', { group: e.group, name: e.name, trigger: TRIGGER_WORDS[e.trigger] || e.trigger })
                                  : `${e.group} — ${e.name}, ${TRIGGER_WORDS[e.trigger] || e.trigger}`}
                              onMouseDown={(ev) => ev.stopPropagation()}
                              onClick={(ev) => { ev.stopPropagation(); act('animSelect', e.index); }}
                            >
                              {e.group}
                            </button>
                          );
                        });
                      })()
                    : null}
                  {/* Review → Comments: a marker where each thread on this slide is anchored. */}
                  {!masterPart && slideComments.length && !preview
                    ? markerSpots(slideComments, slide.shapes).map(({ thread, x, y }) => {
                        const size = 26 / scale;
                        return (
                          <button
                            key={`cm-${thread.id}`}
                            type="button"
                            className={`sl-cm-marker${thread.status === 'resolved' ? ' resolved' : ''}${commentSel === thread.id ? ' current' : ''}${commentsRead.unread.has(String(thread.id)) ? ' unread' : ''}`}
                            data-comment={thread.id}
                            style={{ left: Math.max(0, Math.min(x, model.size.width - size)), top: Math.max(0, y), width: size, height: size, fontSize: 10 / scale, background: personColour(thread.author), borderWidth: 2 / scale }}
                            data-tip={thread.replies.length
                              ? tn(thread.replies.length, 'slides.author-text-count', { author: thread.author, text: thread.text.slice(0, 80) })
                              : `${thread.author}: ${thread.text.slice(0, 80)}`}
                            onMouseDown={(e) => e.stopPropagation()}
                            onClick={(e) => { e.stopPropagation(); act('selectComment', thread.id); }}
                          >
                            {thread.initials}
                            {thread.replies.length ? <span className="sl-cm-more">{thread.replies.length + 1}</span> : null}
                          </button>
                        );
                      })
                    : null}
                  {editing ? (() => {
                    const s = slide.shapes.find((x) => x.id === editing.id);
                    const cell = editing.row != null ? s?.table?.cells?.[editing.row]?.[editing.col] : null;
                    const box = editing.row != null ? cell?.box : s?.geometry;
                    const look = s?.textDefaults || {};
                    const commit = (paragraphs) => (editing.row != null ? commitTableCell(editing.id, editing.row, editing.col, paragraphs) : commitText(editing.id, paragraphs));
                    return (
                      <>
                        {/* The box's own words hidden while they are typed over; its fill and outline stay. */}
                        {editing.row == null ? <style>{`.sl-svg g[data-shape="${String(editing.id).replace(/[^\w-]/g, '')}"] :is(text, foreignObject) { visibility: hidden; }`}</style> : null}
                        <RichEditor
                          // A fresh editor for each box, cell and reopening.
                          key={`${editing.id}|${editing.row ?? ''}|${editing.col ?? ''}|${editing.rev ?? 0}`}
                          ref={richEditor}
                          className="sl-editor sl-rich"
                          paragraphs={(editing.row != null ? cell?.paragraphs : s?.text?.paragraphs) || []}
                          base={{ size: look.size || 18, font: look.font || null, color: look.color || null, align: look.align, rtl: look.rtl }}
                          caret={caretAfterOpen.current}
                          // A box whose words read right to left is typed that way.
                          dir={editing.row == null && s?.text?.paragraphs?.some((p) => p.rtl) ? 'rtl' : undefined}
                          anchor={editing.row == null ? s?.text?.anchor || 'top' : cell?.anchor || 'top'}
                          // The words are typed where they stand: a turned shape's editor turns with it.
                          style={box ? { left: box.x, top: box.y, width: box.w, minHeight: box.h, transform: editing.row == null && s?.geometry?.rot ? `rotate(${s.geometry.rot}deg)` : undefined } : {}}
                          onCaret={(c) => { lastCaret.current = { id: editing.id, row: editing.row ?? null, col: editing.col ?? null, slide: index, ...c }; setTypingWords(Boolean(richEditor.current?.changed)); holdSoon(); }}
                          onFormat={setEditFormat}
                          onCancel={() => setEditing(null)}
                          onCommit={commit}
                          onKey={(e, { commit: done }) => {
                            if (editing.row == null) {
                              if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); done(); }
                              return;
                            }
                            // A table cell: Enter commits (Shift+Enter is a new
                            // line), Tab commits and moves on to the next cell:
                            // PowerPoint's own keys.
                            if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); done(); return; }
                            if (e.key === 'Tab') {
                              e.preventDefault();
                              const cols = s?.table?.cols || 1;
                              const rows = s?.table?.rows || 1;
                              let row = editing.row;
                              let col = editing.col + (e.shiftKey ? -1 : 1);
                              if (col >= cols) { col = 0; row += 1; }
                              if (col < 0) { col = cols - 1; row -= 1; }
                              commitTableCell(editing.id, editing.row, editing.col, richEditor.current?.paragraphs || []).then((next) => {
                                if (row < 0 || row >= rows) return;
                                const ns = next?.model?.slide?.shapes?.find((x) => x.id === editing.id);
                                const nextCell = ns?.table?.cells?.[row]?.[col];
                                setEditing({ id: editing.id, row, col, text: (nextCell?.paragraphs || []).map((p) => p.plain).join('\n') });
                              });
                            }
                          }}
                        />
                      </>
                    );
                  })() : null}
                </div>
                </div>
              ) : (
                <Empty icon="slides" title={t('slides.presentation-no-slides')} />
              )}
            </div>
            {slide && !masterPart && view.mode === 'notes' ? (
              <textarea
                key={`notes-${index}`}
                ref={(el) => {
                  notesBox.current = el && { flush: async () => {
                    const text = el.value;
                    if (text === (slide.notes || '')) return undefined;
                    const next = await apply({ op: 'setNotes', slide: index, text });
                    if (next) setTypingNotes(el.value !== text);
                    holdSoon();
                    return next;
                  }, typed: () => (el.value !== (slide.notes || '') ? { op: 'setNotes', text: el.value } : null) };
                }}
                className="sl-notespage"
                style={view.notesHeight ? { height: view.notesHeight, minHeight: 0 } : undefined}
                defaultValue={slide.notes || ''}
                placeholder={t('slides.click-add-notes')}
                onChange={(e) => { setTypingNotes(e.target.value !== (slide.notes || '')); holdSoon(); }}
                onBlur={async (e) => { if (e.target.value !== (slide.notes || '')) await apply({ op: 'setNotes', slide: index, text: e.target.value }); setTypingNotes(false); holdSoon(); }}
              />
            ) : slide && !masterPart && view.notes !== false ? (
              <NotesStrip
                key={`strip-${index}`}
                ref={notesBox}
                onTyping={setTypingNotes}
                index={index}
                notes={slide.notes || ''}
                style={view.notesHeight ? { height: view.notesHeight, maxHeight: 'none' } : undefined}
                onSave={(at, text) => apply({ op: 'setNotes', slide: at, text })}
              />
            ) : null}
          </Content>

          {view.pane && model ? (
            <Panel
              right
              width={252}
              resizable
              title={view.pane === 'layers' ? t('common.layers') : view.pane === 'designs' ? t('slides.designs') : view.pane === 'ideas' ? t('slides.design-ideas') : view.pane === 'animations' ? t('slides.animation') : view.pane === 'comments' ? t('common.comments') : view.pane === 'changes' ? t('common.changes') : view.pane === 'revisions' ? t('common.revisions') : t('common.format')}
              actions={<Button icon="close" title={t('common.close-the-pane')} onClick={() => act('pane', view.pane)} />}
            >
              {view.pane === 'comments' ? (
                <CommentsPane
                  threads={slideComments}
                  draft={commentDraft}
                  selected={commentSel}
                  shapes={slide?.shapes || []}
                  me={model.me || t('common.you')}
                  unread={commentsRead.unread}
                  onSelect={(id) => setCommentSel(id)}
                  onNew={() => act('newComment')}
                  onPost={(text) => act('postComment', text)}
                  onCancelDraft={() => setCommentDraft(null)}
                  onReply={(thread, text) => act('replyComment', { thread, text })}
                  onResolve={(thread, resolved) => act('resolveComment', { thread, resolved })}
                  onDelete={(thread) => act('deleteComment', thread)}
                  onDeleteReply={(thread, reply) => act('deleteReply', { thread, reply })}
                  onEdit={(thread, reply, text) => act('editComment', { thread, reply, text })}
                  people={[...new Set([model.me, ...(model.comments || []).flatMap((c) => [c.author, ...(c.replies || []).map((r) => r.author)])].filter(Boolean))]}
                />
              ) : view.pane === 'layers' ? (
                <LayersPane slide={slide} selected={selected} selectedIds={selectedIds} onSelect={setSelected} onToggle={toggleSelected} act={act} />
              ) : view.pane === 'animations' ? (
                <AnimationPane slide={slide} current={currentAnim} act={act} playing={preview?.kind === 'animation'} />
              ) : view.pane === 'designs' ? (
                <DesignsPane layouts={model.layouts} current={slide?.layout || null} size={model.size} act={act} />
              ) : view.pane === 'revisions' ? (
                model.review ? (
                  <>
                    <style>{REVISIONS_CSS}</style>
                    <RevisionsPane review={model.review} slideIndex={index} slideId={model.slideId} onDecide={(ids, accept) => act('reviewDecide', { ids, accept })} onGo={(i) => setIndex(i)} onEnd={() => act('reviewEnd')} />
                  </>
                ) : <div className="sl-pane-empty">{t('slides.no-review-open')}</div>
              ) : view.pane === 'changes' ? (
                <>
                  <style>{CHANGES_CSS}</style>
                  <ChangesPane changes={deckChanges} onGo={(i) => setIndex(i)} onDismiss={() => setDeckChanges((c) => ({ ...c, list: [] }))} />
                </>
              ) : view.pane === 'ideas' ? (
                <IdeasPane shell={shell} doc={doc} index={index} act={act} tried={ideaRef.current} />
              ) : (
                <FormatPane shape={selectedShape} theme={slide?.theme} act={act} />
              )}
            </Panel>
          ) : null}
          {review.pane && model ? (
            <Panel right width={300} resizable title={review.paneTitle} actions={<Button icon="close" title={t('common.close-the-pane')} onClick={review.close} />}>
              {review.paneNode}
            </Panel>
          ) : null}
          {redaction.pane && model ? (
            <Panel right width={320} resizable title={t('common.redact')} actions={<Button icon="close" title={t('common.close-the-pane')} onClick={() => redaction.setOpen(false)} />}>
              {redaction.pane}
            </Panel>
          ) : null}
          {menu.node}
        </>
      )}

      {review.dialogs}
      {redaction.overlay}
      {showInk.dialog}
      {inspecting && doc ? (
        <InspectDialog
          app="slides"
          onClose={() => setInspecting(false)}
          inspect={() => shell.doc.inspect({ id: doc.id, action: 'check' })}
          remove={async (ids) => {
            const r = await shell.doc.inspect({ id: doc.id, action: 'remove', ids });
            setDoc(await shell.doc.meta({ id: doc.id }));
            await load(Math.min(index, Math.max(0, (model?.count || 1) - 1)));
            return r;
          }}
        />
      ) : null}

      {shortcutsOpen ? <SlidesShortcutsDialog onClose={() => setShortcutsOpen(false)} /> : null}

      {rotationOpen ? (
        <RotationDialog
          initial={rotationOpen.rot}
          onClose={() => setRotationOpen(null)}
          // Each shape to the angle typed, in one step.
          onApply={(deg) => apply(...rotationOpen.ids.map((id) => ({ op: 'rotateShapes', slide: index, ids: [id], delta: deg - (slide?.shapes?.find((s) => s.id === id)?.geometry?.rot || 0) })))}
        />
      ) : null}
      {sizeDialog && model?.size ? (
        <>
          <style>{SLIDE_SIZE_CSS}</style>
          <SlideSizeDialog
            size={model.size}
            start={sizeDialog.start}
            onClose={() => setSizeDialog(null)}
            onApply={async ({ cx, cy, fit }) => {
              setSizeDialog(null);
              if (cx === model.size.cx && cy === model.size.cy) return;
              await apply({ op: 'setSlideSize', cx, cy, fit });
            }}
          />
        </>
      ) : null}

      {setupOpen && model ? (
        <>
          <style>{SETUP_CSS}</style>
          <SetUpShowDialog
            settings={model.showSettings}
            count={model.count || 1}
            onClose={() => setSetupOpen(false)}
            onApply={async (settings) => { setSetupOpen(false); await apply({ op: 'setShowSettings', settings }); }}
          />
        </>
      ) : null}

      {symbolOpen ? (
        <SymbolDialog onClose={() => setSymbolOpen(false)} onInsert={(ch) => { setSymbolOpen(false); act('insertSymbol', ch); }} />
      ) : null}

      {qrDialog ? (
        <QrDialog
          initial={qrDialog.initial || null}
          onClose={() => setQrDialog(null)}
          onInsert={async ({ bytes, widthPx, heightPx, contentType, name, descr, title }) => {
            const at = qrDialog;
            setQrDialog(null);
            if (at.initial) {
              await apply({ op: 'replacePicture', slide: index, shape: at.shape, data: bytes, contentType, alt: { descr, title } });
              return;
            }
            const x = Math.round(((model?.size?.width || 1280) - widthPx) / 2);
            const y = Math.round(((model?.size?.height || 720) - heightPx) / 2);
            const next = await apply({ op: 'addPicture', slide: index, name, contentType, data: bytes, x, y, w: widthPx, h: heightPx, descr, title });
            const added = next?.model?.slide?.shapes?.slice(-1)[0];
            if (added) setSelected(added.id);
          }}
        />
      ) : null}

      {iconsOpen ? (
        <IconsDialog
          onClose={() => setIconsOpen(false)}
          onInsert={async ({ name, bytes, contentType }) => {
            setIconsOpen(false);
            // An inch and a half square, in the middle of the slide.
            const side = 144;
            const x = Math.round(((model?.size?.width || 1280) - side) / 2);
            const y = Math.round(((model?.size?.height || 720) - side) / 2);
            const next = await apply({ op: 'addPicture', slide: index, name, contentType, data: bytes, x, y, w: side, h: side });
            const added = next?.model?.slide?.shapes?.slice(-1)[0];
            if (added) setSelected(added.id);
          }}
        />
      ) : null}

      {smartArt ? (
        <>
          <style>{SMARTART_CSS}</style>
          <SmartArtDialog
            initial={smartArt.initial}
            title={smartArt.replace != null ? t('slides.convert-smart-art') : t('common.choose-smart-art')}
            onClose={() => setSmartArt(null)}
            onInsert={(spec) => { const from = smartArt; setSmartArt(null); act('placeSmartArt', { ...spec, replace: from.replace, box: from.box }); }}
          />
        </>
      ) : null}
      {objectOpen ? (
        <>
          <style>{OBJECT_CSS}</style>
          <ObjectDialog shell={shell} onClose={() => setObjectOpen(false)} onInsert={(spec) => { setObjectOpen(false); act('placeObject', spec); }} />
        </>
      ) : null}
      {zoomOpen ? (
        <>
          <style>{ZOOM_CSS}</style>
          <ZoomDialog kind={zoomOpen} outline={model?.outline || []} sections={model?.sections || []} onClose={() => setZoomOpen(null)} onInsert={(targets) => { const kind = zoomOpen; setZoomOpen(null); act('placeZoom', { kind, targets }); }} />
        </>
      ) : null}
      {videoOpen ? (
        <>
          <style>{EXPORT_VIDEO_CSS}</style>
          <ExportVideoDialog shell={shell} doc={doc} model={model} toast={toast} onClose={() => setVideoOpen(false)} />
        </>
      ) : null}
      {recordAudioOpen ? (
        <>
          <style>{RECORD_CSS}</style>
          <RecordAudioDialog
            onClose={() => setRecordAudioOpen(false)}
            onInsert={async (clip) => { setRecordAudioOpen(false); await placeMedia({ kind: 'audio', bytes: clip.wav, contentType: 'audio/wav', name: t('slides.recorded-sound') }); }}
          />
        </>
      ) : null}

      {shotOpen ? (
        <ScreenshotDialog
          shell={shell}
          onClose={() => setShotOpen(false)}
          onPick={async (shot) => {
            setShotOpen(false);
            const next = await apply({ op: 'addPicture', slide: index, name: t('common.screenshot'), contentType: 'image/png', data: shot.bytes });
            const added = next?.model?.slide?.shapes?.slice(-1)[0];
            if (added) setSelected(added.id);
          }}
        />
      ) : null}

      {customOpen ? (
        <>
          <style>{CUSTOM_SHOWS_CSS}</style>
          <CustomShowsDialog
            shows={model?.customShows || []}
            outline={model?.outline || []}
            onClose={() => setCustomOpen(false)}
            onSave={async (shows) => { const next = await apply({ op: 'setCustomShows', shows }); if (!next) throw new Error(t('slides.custom-shows-could')); }}
            onPlay={(show) => { setCustomOpen(false); act('playCustom', show); }}
          />
        </>
      ) : null}

      {albumOpen ? (
        <>
          <style>{ALBUM_CSS}</style>
          <PhotoAlbumDialog
            shell={shell}
            onClose={() => setAlbumOpen(false)}
            onCreate={async (spec) => {
              try {
                const made = await shell.doc.photoAlbum(spec);
                setAlbumOpen(false);
                await shell.win.create({ app: 'slides', query: { session: made.id } });
                toast(t('slides.name-pictures-slides', { name: made.name, pictures: tn(spec.files.length, 'slides.count-picture'), slides: tn(made.slides - 1, 'slides.count-slide') }), { tone: 'good' });
              } catch (err) {
                toast(err.message, { tone: 'bad', ms: 5000 });
              }
            }}
          />
        </>
      ) : null}

      {actionOpen && selectedShape ? (
        <>
          <style>{ACTION_CSS}</style>
          <ActionDialog
            action={selectedShape.action || null}
            outline={model?.outline || []}
            onClose={() => setActionOpen(false)}
            onApply={async (action) => { setActionOpen(false); await apply({ op: 'setAction', slide: index, shape: selectedShape.id, action }); }}
          />
        </>
      ) : null}

      {languageOpen ? (
        <LanguageDialog
          current={languageOpen.current}
          noProof={languageOpen.noProof}
          documentLang={languageOpen.documentLang}
          onClose={() => setLanguageOpen(null)}
          onApply={async ({ lang, noProof }) => { setLanguageOpen(null); await act('format', { lang, noProof }); }}
        />
      ) : null}

      {equationOpen ? (
        <EquationDialog
          initial={equationOpen.initial || ''}
          display={equationOpen.display !== false}
          editing={equationOpen.shape != null}
          onClose={() => setEquationOpen(null)}
          onInsert={(linear, display) => act('putEquation', { linear, display })}
        />
      ) : null}

      {partRename ? (
        <PartNameDialog
          name={partRename.name}
          kind={partRename.kind}
          onClose={() => setPartRename(null)}
          onApply={async (name) => {
            const next = await apply({ op: 'renamePart', part: partRename.part, name });
            if (next) setPartRename(null);
          }}
        />
      ) : null}

      {designOpen && doc ? (
        <DesignGallery
          key={designOpen.kind}
          kind={designOpen.kind}
          anchor={designOpen.anchor}
          shell={shell}
          docId={doc.id}
          slide={index}
          onClose={() => setDesignOpen(null)}
          onPick={(it) => {
            if (designOpen.kind === 'themes') act('applyTheme', it);
            else if (designOpen.kind === 'variants') act('applyVariant', it.id);
            else if (designOpen.kind === 'colours') act('themeColors', it.id);
            else if (designOpen.kind === 'fonts') act('themeFonts', it.id);
            else if (designOpen.kind === 'effects') act('themeEffects', it.id);
          }}
          onCustomise={(info) => act(designOpen.kind === 'colours' ? 'customColours' : 'customFonts', info)}
        />
      ) : null}

      {customColours ? (
        <CustomColoursDialog
          info={customColours}
          onClose={() => setCustomColours(null)}
          onSave={async (colors, name) => {
            const next = await apply({ op: 'setThemeColors', colors, name });
            if (next) { setCustomColours(null); toast(t('slides.theme-colours-name', { name }), { tone: 'good' }); }
          }}
        />
      ) : null}

      {customFonts ? (
        <CustomFontsDialog
          info={customFonts}
          onClose={() => setCustomFonts(null)}
          onSave={async (fonts, name) => {
            const next = await apply({ op: 'setThemeFonts', major: fonts.major, minor: fonts.minor, name });
            if (next) { setCustomFonts(null); toast(t('slides.theme-fonts-name', { name }), { tone: 'good' }); }
          }}
        />
      ) : null}

      {printing && doc ? (
        <PrintDialog
          shell={shell}
          doc={doc}
          kind="deck"
          onApply={(ops) => apply(...ops)}
          onClose={() => setPrinting(false)}
          onSaveAs={(options) => exportAs('pdf', options)}
        />
      ) : null}

      {linkOpen && selectedShape ? (
        <ShapeLinkDialog
          current={linkOf(selectedShape)}
          words={(selectedShape.text?.paragraphs || []).map((p) => (p.runs || []).map((r) => r.text).join('')).join(' ').trim()}
          onClose={() => setLinkOpen(false)}
          onApply={async (url) => {
            await apply({ op: 'setLink', slide: index, shape: selectedShape.id, url });
            setLinkOpen(false);
          }}
          onRemove={async () => {
            await apply({ op: 'setLink', slide: index, shape: selectedShape.id, url: null });
            setLinkOpen(false);
          }}
        />
      ) : null}

      {chartDataOpen != null ? (() => {
        const chartShape = slide?.shapes?.find((s) => s.id === chartDataOpen);
        if (!chartShape?.chart) return null;
        return (
          <ChartDataDialog
            chart={chartShape.chart}
            onClose={() => setChartDataOpen(null)}
            onApply={async (data) => {
              await apply({ op: 'setChartData', slide: index, shape: chartDataOpen, ...data });
              setChartDataOpen(null);
            }}
          />
        );
      })() : null}

      {sectionRename ? (
        <SectionNameDialog
          name={sectionRename.name}
          onClose={() => setSectionRename(null)}
          onApply={async (name) => {
            await apply({ op: 'renameSection', section: sectionRename.section, name });
            setSectionRename(null);
          }}
        />
      ) : null}

      {footerOpen ? (
        <FooterDialog
          key={index}
          slide={index}
          shapes={slide?.shapes || []}
          preset={footerOpen}
          onClose={() => setFooterOpen(null)}
          onApply={async (spec, all) => {
            await apply({ op: 'setFooter', slide: index, all, ...spec });
            setFooterOpen(null);
            toast(all ? t('slides.footer-applied-every') : t('slides.footer-applied-slide'), { tone: 'good' });
          }}
        />
      ) : null}

      {notesOpen ? (
        <NotesDialog
          key={index}
          slide={index}
          text={slide?.notes || ''}
          onClose={() => setNotesOpen(false)}
          onSave={async (text) => {
            await apply({ op: 'setNotes', slide: index, text });
            setNotesOpen(false);
            toast(t('slides.notes-saved'), { tone: 'good' });
          }}
        />
      ) : null}

      {gate.node}
      {protection.node}
    </AppFrame>
  );
}

/** How far above the shape's top edge the rotation handle floats, in slide pixels. */
const ROTATE_HANDLE_GAP = 26;

/**
 * The box a handle drags to, never smaller than a few pixels; `keep` holds
 * the proportions on a corner. A turned shape is resized along its own
 * sides, and the side or corner opposite the handle stays where it is.
 */
function resized(g0, handle, dx, dy, keep) {
  return resizeTurned(g0, g0.rot || 0, handle, dx, dy, { keep, min: 8 });
}

/** The theme's colours, in the order PowerPoint's gallery shows them, and its standard row. */
const THEME_SWATCHES = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
const STANDARD_SWATCHES = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
const LINE_WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
const LINE_DASHES = [['solid', t('slides.solid')], ['sysDash', t('slides.round-dot')], ['dash', t('common.dash')], ['dashDot', t('slides.dash-dot')], ['lgDash', t('slides.long-dash')], ['lgDashDot', t('slides.long-dash-dot')]];

/**
 * The selected shape's fill and outline — PowerPoint's Format Shape pane,
 * with the parts people use: the theme's colours and the standard ones as
 * swatches, any colour, no fill; the outline's colour, weight and dashes,
 * or no outline. Each press is one engine operation on the shape's own
 * properties, which the file keeps.
 */
/** Shape Effects: PowerPoint's offset shadows, in points and degrees, and none — each the `shadow` key alone, merged in beside whatever other effects the shape already has. */
const SHADOW_PRESETS = {
  none: null,
  br: { dist: 3, dir: 45, blur: 4, color: '#000000', alpha: 0.4 },
  b: { dist: 3, dir: 90, blur: 4, color: '#000000', alpha: 0.4 },
  r: { dist: 3, dir: 0, blur: 4, color: '#000000', alpha: 0.4 },
  tl: { dist: 3, dir: 225, blur: 4, color: '#000000', alpha: 0.4 },
  c: { dist: 0, dir: 0, blur: 6, color: '#000000', alpha: 0.45 },
};
/** Shape Effects → Glow: PowerPoint's own gallery radii, in points. */
const GLOW_SIZES = [5, 8, 11, 18];
/** Shape Effects → Reflection: the three gallery presets, by name. */
const REFLECTION_LABELS = [['tight', t('slides.tight-reflection')], ['half', t('slides.half-reflection')], ['full', t('slides.full-reflection')], [null, t('slides.no-reflection')]];
const SHADOW_LABELS = [['none', t('common.none')], ['br', t('common.bottom-right')], ['b', t('slides.below')], ['r', t('common.right')], ['tl', t('common.top-left')], ['c', t('slides.all-round')]];
/**
 * The scene reads a shape's effects back in its own units — a shadow's
 * distance and blur in pixels, a glow's and a soft edge's radius in points
 * but named `radiusPt` — while `setShapeStyle` always writes them in
 * points, under the plain names (`dist`, `blur`, `radius`) the Format pane
 * and Shape Effects menu use for a *new* value. Merging a shape's existing
 * effects into one more change (`shapeEffects`/`shapeShadow`, below) has to
 * go through here first, or a preserved effect quietly loses whatever the
 * two sides name differently — which is exactly how asking for a glow kept
 * a soft edge the shape already had, in name only: written back with no
 * radius the writer recognised, so it silently fell to the writer's own
 * default instead of the value on screen.
 */
const PX_PER_PT = 96 / 72;
function effectsToWriteSpec(effects) {
  if (!effects) return {};
  const sh = effects.shadow;
  const glow = effects.glow;
  const softEdge = effects.softEdge;
  return {
    shadow: sh ? { dist: sh.distPx / PX_PER_PT, dir: sh.dir, blur: sh.blurPx / PX_PER_PT, color: sh.color, alpha: sh.alpha } : null,
    glow: glow ? { radius: glow.radiusPt, color: glow.color, alpha: glow.alpha } : undefined,
    softEdge: softEdge ? { radius: softEdge.radiusPt } : undefined,
    reflection: effects.reflection || undefined,
  };
}

/** Which preset a shape's shadow is, for the pane to mark. */
function shadowKeyOf(effects) {
  const sh = effects?.shadow;
  if (!sh) return 'none';
  if (Math.round(sh.distPx) === 0) return 'c';
  const dir = Math.round(sh.dir);
  return dir === 45 ? 'br' : dir === 90 ? 'b' : dir === 0 ? 'r' : dir === 225 ? 'tl' : null;
}

function FormatPane({ shape, theme, act }) {
  if (!shape) return <div className="sl-pane-empty">{t('slides.click-shape-slide')}</div>;
  if (shape.kind === 'table' || shape.kind === 'chart' || shape.kind === 'unsupported') return <div className="sl-pane-empty">{t('common.table-chart-frame')}</div>;
  if (shape.kind === 'group') return <div className="sl-pane-empty">{t('common.group-no-fill')}</div>;
  const colours = theme?.colors || {};
  const fill = shape.fill?.type === 'solid' ? shape.fill.color : shape.fill?.type === 'none' ? 'none' : null;
  const line = shape.line && shape.line.type !== 'none' ? shape.line : null;
  const same = (a, b) => Boolean(a && b && String(a).toLowerCase() === String(b).toLowerCase());
  const swatches = (onPick, current) => (
    <>
      <div className="sl-swatches">
        {THEME_SWATCHES.filter((n) => colours[n]).map((n) => (
          <button key={n} type="button" className={`sl-swatch${same(current, colours[n]) ? ' current' : ''}`} title={n} data-swatch={n} style={{ background: colours[n] }} onClick={() => onPick(colours[n])} />
        ))}
      </div>
      <div className="sl-swatches">
        {STANDARD_SWATCHES.map((hex) => (
          <button key={hex} type="button" className={`sl-swatch${same(current, hex) ? ' current' : ''}`} title={hex} data-swatch={hex} style={{ background: hex }} onClick={() => onPick(hex)} />
        ))}
      </div>
    </>
  );
  // The fill's own kind — what the segmented control shows current, and
  // which of the four sub-panels below it draws.
  const fillType = ['gradient', 'picture', 'pattern', 'none'].includes(shape.fill?.type) ? shape.fill.type : 'solid';
  const three = shape.shape3d || {};
  const transparency = shape.fill?.type === 'solid' ? Math.round((1 - (shape.fill.alpha ?? 1)) * 100) : 0;
  const angle = shape.fill?.type === 'gradient' ? Math.round(shape.fill.angle ?? 90) : 90;
  const glow = shape.effects?.glow || null;
  const softEdge = shape.effects?.softEdge || null;
  const reflection = shape.effects?.reflection || null;

  return (
    <div className="sl-format">
      <div className="sl-format-head">{shape.name || shape.kind}</div>
      <section className="sl-format-fill">
        <h4>{t('common.fill')}</h4>
        <div className="sl-format-row sl-format-kinds">
          {[['none', t('common.no-fill-2')], ['solid', t('slides.solid')], ['gradient', t('common.gradient')], ['picture', t('common.picture')], ['pattern', t('slides.pattern')]].map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={`sl-chip${fillType === key ? ' current' : ''}`}
              onClick={() => {
                if (key === 'none') act('shapeFill', 'none');
                else if (key === 'solid') act('shapeFill', { color: fill && fill !== 'none' ? fill : (colours.accent1 || '#4472C4'), alpha: 1 });
                else if (key === 'gradient') act('shapeFill', { gradient: { preset: 'light', color: { scheme: 'accent1' } } });
                else if (key === 'pattern') act('shapeFill', { pattern: { preset: 'pct50', fg: fill && fill !== 'none' ? fill : (colours.accent1 || '#4472C4'), bg: '#FFFFFF' } });
                else act('pickPictureFill');
              }}
            >
              {label}
            </button>
          ))}
        </div>
        {fillType === 'solid' ? (
          <>
            {swatches((hex) => act('shapeFill', { color: hex, alpha: shape.fill?.alpha ?? 1 }), fill)}
            <div className="sl-format-row">
              <input type="color" className="sl-colour" title={t('slides.any-colour')} value={fill && fill !== 'none' ? fill : '#4472c4'} onChange={(e) => act('shapeFill', { color: e.target.value, alpha: shape.fill?.alpha ?? 1 })} />
              <label className="sl-format-slider">
                {t('slides.transparency-value', { value: transparency })}
                <input type="range" min="0" max="100" value={transparency} onChange={(e) => act('shapeFill', { color: fill && fill !== 'none' ? fill : '#4472c4', alpha: 1 - Number(e.target.value) / 100 })} />
              </label>
            </div>
          </>
        ) : null}
        {fillType === 'gradient' ? (
          <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
            <button type="button" className="sl-chip" onClick={() => act('shapeFill', { gradient: { preset: 'light', color: { scheme: 'accent1' }, angle } })}>{t('slides.light-variation')}</button>
            <button type="button" className="sl-chip" onClick={() => act('shapeFill', { gradient: { preset: 'dark', color: { scheme: 'accent1' }, angle } })}>{t('slides.dark-variation')}</button>
            <label className="sl-format-slider">
              {t('slides.angle-value', { value: angle })}
              <input type="range" min="0" max="360" value={angle} onChange={(e) => act('shapeFill', { gradient: { stops: shape.fill?.stops?.map((s) => ({ pos: s.offset, color: s.color, alpha: s.alpha })), angle: Number(e.target.value) } })} />
            </label>
          </div>
        ) : null}
        {fillType === 'pattern' ? (
          <>
            <div className="sl-patterns" role="listbox" aria-label={t('slides.pattern')}>
              {PATTERNS.map(([preset, label]) => (
                <button
                  key={preset}
                  type="button"
                  role="option"
                  aria-selected={shape.fill.preset === preset}
                  className={`sl-pattern${shape.fill.preset === preset ? ' current' : ''}`}
                  data-pattern={preset}
                  title={t(label)}
                  onClick={() => act('shapeFill', { pattern: { preset, fg: shape.fill.color, bg: shape.fill.background } })}
                  dangerouslySetInnerHTML={{ __html: `<svg width="22" height="22" viewBox="0 0 16 16"><defs>${patternDef('p-' + preset, preset, shape.fill.color, shape.fill.background)}</defs><rect width="16" height="16" fill="url(#p-${preset})"/></svg>` }}
                />
              ))}
            </div>
            <div className="sl-format-row">
              <label>{t('slides.foreground')} <input type="color" className="sl-colour sl-pattern-fg" value={shape.fill.color || '#000000'} onChange={(e) => act('shapeFill', { pattern: { preset: shape.fill.preset, fg: e.target.value, bg: shape.fill.background } })} /></label>
              <label>{t('common.background')} <input type="color" className="sl-colour sl-pattern-bg" value={shape.fill.background || '#ffffff'} onChange={(e) => act('shapeFill', { pattern: { preset: shape.fill.preset, fg: shape.fill.color, bg: e.target.value } })} /></label>
            </div>
          </>
        ) : null}
        {fillType === 'picture' && shape.fill?.embed ? (
          <div className="sl-format-row">
            <Button icon="picture" label={t('slides.choose')} onClick={() => act('pickPictureFill')} />
            <label className="sl-format-check">
              <input type="checkbox" checked={Boolean(shape.fill.tile)} onChange={(e) => act('shapeFill', { picture: { tile: e.target.checked } })} /> {t('slides.tile')}
            </label>
          </div>
        ) : null}
      </section>
      <section className="sl-format-line">
        <h4>{t('common.outline')}</h4>
        {swatches((hex) => act('shapeLine', { color: hex }), line?.color)}
        <div className="sl-format-row">
          <button type="button" className={`sl-chip${shape.line?.type === 'none' ? ' current' : ''}`} onClick={() => act('shapeLine', 'none')}>{t('slides.no-outline')}</button>
          <input type="color" className="sl-colour" title={t('slides.any-colour')} value={line?.color || '#1f2937'} onChange={(e) => act('shapeLine', { color: e.target.value })} />
        </div>
        <div className="sl-format-row">
          <label>
            {t('common.weight')}
            <select className="rw-input" value={String(line?.width ?? 1)} onChange={(e) => act('shapeLine', { width: Number(e.target.value) })}>
              {LINE_WEIGHTS.map((w) => <option key={w} value={String(w)}>{t('common.size-pt', { size: w })}</option>)}
            </select>
          </label>
          <label>
            {t('slides.dashes')}
            <select className="rw-input" value={line?.dash || 'solid'} onChange={(e) => act('shapeLine', { dash: e.target.value })}>
              {LINE_DASHES.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
            </select>
          </label>
        </div>
      </section>
      <section className="sl-format-shadow">
        <h4>{t('common.shadow')}</h4>
        <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
          {SHADOW_LABELS.map(([key, label]) => (
            <button key={key} type="button" className={`sl-chip sl-shadow-${key}${shadowKeyOf(shape.effects) === key ? ' current' : ''}`} onClick={() => act('shapeShadow', key)}>{label}</button>
          ))}
        </div>
      </section>
      <section className="sl-format-glow">
        <h4>{t('slides.glow')}</h4>
        <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
          <button type="button" className={`sl-chip${!glow ? ' current' : ''}`} onClick={() => act('shapeEffects', { glow: null })}>{t('common.no-glow')}</button>
          {GLOW_SIZES.map((pt) => (
            <button key={pt} type="button" className={`sl-chip${glow && Math.round(glow.radiusPt) === pt ? ' current' : ''}`} onClick={() => act('shapeEffects', { glow: { radius: pt, color: glow?.color || colours.accent1 || '#4472C4', alpha: glow?.alpha ?? 0.6 } })}>{t('common.size-pt', { size: pt })}</button>
          ))}
          <input type="color" className="sl-colour" title={t('slides.glow-colour')} value={glow?.color || colours.accent1 || '#4472c4'} onChange={(e) => act('shapeEffects', { glow: { radius: glow?.radiusPt || 8, color: e.target.value, alpha: glow?.alpha ?? 0.6 } })} />
        </div>
      </section>
      <section className="sl-format-softedge">
        <h4>{t('slides.soft-edges')}</h4>
        <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
          <button type="button" className={`sl-chip${!softEdge ? ' current' : ''}`} onClick={() => act('shapeEffects', { softEdge: null })}>{t('common.none')}</button>
          {[1, 2.5, 5, 10].map((pt) => (
            <button key={pt} type="button" className={`sl-chip${softEdge && Math.round(softEdge.radiusPt * 2) === Math.round(pt * 2) ? ' current' : ''}`} onClick={() => act('shapeEffects', { softEdge: { radius: pt } })}>{t('common.size-pt', { size: pt })}</button>
          ))}
        </div>
      </section>
      <section className="sl-format-3d">
        <h4>{t('slides.3-d-format')}</h4>
        <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
          <button type="button" className={`sl-chip${!three.bevel ? ' current' : ''}`} data-bevel="none" onClick={() => act('shape3d', { bevel: null })}>{t('slides.no-bevel')}</button>
          {BEVELS.map(([prst, label]) => (
            <button key={prst} type="button" className={`sl-chip${three.bevel?.prst === prst ? ' current' : ''}`} data-bevel={prst} onClick={() => act('shape3d', { bevel: { prst, w: three.bevel?.w ?? 6, h: three.bevel?.h ?? 6 } })}>{t(label)}</button>
          ))}
        </div>
        <div className="sl-format-row">
          <label>
            {t('slides.depth')}
            <select className="rw-input sl-depth" value={String(three.depth ?? 0)} onChange={(e) => act('shape3d', { depth: Number(e.target.value) })}>
              {DEPTHS.map((pt) => <option key={pt} value={String(pt)}>{t('common.size-pt', { size: pt })}</option>)}
            </select>
          </label>
          <input type="color" className="sl-colour" title={t('slides.depth-colour')} value={three.depthColor || '#7f7f7f'} onChange={(e) => act('shape3d', { depthColor: e.target.value })} />
        </div>
      </section>
      <section className="sl-format-rotation">
        <h4>{t('slides.3-d-rotation')}</h4>
        <div className="sl-format-row">
          <select className="rw-input sl-camera" value={three.camera || 'orthographicFront'} onChange={(e) => act('shape3d', { camera: e.target.value })}>
            {CAMERAS.map(([prst, label]) => <option key={prst} value={prst}>{t(label)}</option>)}
          </select>
        </div>
      </section>
      <section className="sl-format-reflection">
        <h4>{t('slides.reflection')}</h4>
        <div className="sl-format-row" style={{ flexWrap: 'wrap' }}>
          {REFLECTION_LABELS.map(([key, label]) => (
            <button key={label} type="button" className={`sl-chip${reflection === key ? ' current' : ''}`} onClick={() => act('shapeEffects', { reflection: key })}>{label}</button>
          ))}
        </div>
      </section>
    </div>
  );
}

/** The icon a layer row shows for its shape. */
/** How the pane and the numbers on the stage say each start. */
const TRIGGER_WORDS = { onClick: t('slides.on-click'), withPrevious: t('slides.with-the-previous'), afterPrevious: t('slides.after-the-previous') };
const KIND_WORDS = { entr: t('slides.entrance'), emph: t('slides.emphasis'), exit: t('common.exit'), path: t('slides.motion-path'), media: t('common.media'), other: t('slides.effect') };

/**
 * Animations → Animation Pane: the slide's sequence as PowerPoint lists it —
 * each effect numbered by the click that starts it, a mouse for On Click, a
 * clock for After Previous, a star in the kind's colour, the shape and the
 * effect. Click a row to pick it; drag it (or use the arrows) to move it;
 * right-click for its start; the bin takes it out; Play All plays the lot
 * on the stage.
 */
/** The first words of the paragraph an effect plays, for the Animation Pane. */
function paragraphWords(slide, e) {
  const shape = (slide?.shapes || []).find((s) => String(s.id) === String(e.shapeId));
  const words = String(shape?.text?.paragraphs?.[e.paragraph]?.plain || '').trim();
  return words.length > 24 ? `${words.slice(0, 23)}…` : words;
}

function AnimationPane({ slide, current, act, playing }) {
  const list = slide?.animations || [];
  const names = new Map((slide?.shapes || []).map((s) => [String(s.id), s.name || t('slides.shape-id', { id: s.id })]));
  const shapeName = (id) => names.get(String(id)) || t('slides.shape-id-2', { id });
  const [dragFrom, setDragFrom] = React.useState(null);
  const [over, setOver] = React.useState(null);
  const at = current?.index ?? -1;
  return (
    <div className="sl-animpane">
      <div className="sl-layers-tools">
        <Button icon="play" label={playing ? t('slides.playing') : t('slides.play-all')} className="sl-animpane-play" disabled={!list.length || playing} title={list.length ? t('slides.play-all-slides') :t('slides.play-all-slide')} onClick={() => act('preview', 'animation')} />
        <Spacer />
        <Button icon="chevronUp" className="sl-animpane-up" title={t('common.move-earlier')} disabled={at <= 0} onClick={() => act('animMove', 'earlier')} />
        <Button icon="chevronDown" className="sl-animpane-down" title={t('common.move-later')} disabled={at < 0 || at >= list.length - 1} onClick={() => act('animMove', 'later')} />
        <Button icon="trash" className="sl-animpane-remove" title={t('slides.remove-take-picked')} disabled={at < 0} onClick={() => act('animRemove', at)} />
      </div>
      {list.length ? (
        list.map((e, i) => {
          const newGroup = i === 0 || e.group !== list[i - 1].group;
          return (
            <div
              key={i}
              className={`sl-animrow sl-an-${e.kind}${i === at ? ' active' : ''}${over === i && dragFrom != null && dragFrom !== i ? ' drop' : ''}`}
              data-anim={i}
              draggable
              onDragStart={(ev) => { setDragFrom(i); ev.dataTransfer.effectAllowed = 'move'; ev.dataTransfer.setData('text/plain', String(i)); }}
              onDragOver={(ev) => { ev.preventDefault(); setOver(i); }}
              onDragLeave={() => setOver((o) => (o === i ? null : o))}
              onDrop={(ev) => { ev.preventDefault(); const from = dragFrom; setDragFrom(null); setOver(null); if (from != null && from !== i) act('animMove', { from, to: i }); }}
              onDragEnd={() => { setDragFrom(null); setOver(null); }}
              onClick={() => act('animSelect', i)}
              onContextMenu={(ev) => { act('animSelect', i); act('animMenu', { ev, index: i }); }}
              title={(() => {
                const kind = KIND_WORDS[e.kind] || t('slides.effect');
                const effect = `${e.name}${e.direction ? ` (${e.direction})` : ''}`;
                const start = e.triggerShape ? t('slides.click-shape', { shape: shapeName(e.triggerShape) }) : TRIGGER_WORDS[e.trigger] || e.trigger;
                const duration = e.duration ? t('common.seconds-s', { seconds: e.duration }) : t('slides.at-once');
                const description = e.delay
                  ? t('slides.kind-effect-starts-start', { kind, effect, start, delay: e.delay, duration })
                  : t('slides.kind-effect-starts', { kind, effect, start, duration });
                return e.known ? description : t('slides.description-kept-file', { description });
              })()}
            >
              <span className="sl-animrow-n">{newGroup ? e.group : ''}</span>
              <span className="sl-animrow-trigger">{e.trigger === 'onClick' ? <Icon name="mouse" size={13} /> : e.trigger === 'afterPrevious' ? <Icon name="clock" size={13} /> : null}</span>
              <Icon name="star" size={14} className="sl-animrow-star" />
              <span className="sl-layer-text">
                <span className="sl-layer-title">{names.get(String(e.shapeId)) || t('slides.shape-id', { id: e.shapeId })}{e.paragraph != null ? `: ${paragraphWords(slide, e) || t('common.paragraph-number', { number: e.paragraph + 1 })}` : ''}</span>
                <span className="sl-layer-words">{e.name}{e.kind === 'exit' ? ` ${t('slides.exit')}` : ''}{e.duration ? ` · ${t('common.seconds-s', { seconds: e.duration.toFixed(2) })}` : ''}{e.delay ? ` · ${t('slides.after-seconds-s', { seconds: e.delay.toFixed(2) })}` : ''}</span>
              </span>
            </div>
          );
        })
      ) : (
        <div className="sl-pane-empty">{t('slides.no-animations-slide')}</div>
      )}
    </div>
  );
}

const LAYER_ICONS = { picture: 'picture', table: 'table', chart: 'chart', connector: 'minus', shape: 'shape', unsupported: 'shape' };

/**
 * The slide's shapes as layers, top-most first — PowerPoint's selection pane
 * with the parts people use: a click selects the shape on the stage (Shift
 * or Ctrl adds or removes one), the eye hides it (it stays in the file,
 * undrawn), the arrows change the drawing order, a double-click renames it.
 * A group is one row, its own members listed indented directly under it —
 * the order the arrows change is the top level's, a group counting as one
 * shape there exactly as it does on the stage.
 */
function LayersPane({ slide, selected, selectedIds = [], onSelect, onToggle, act }) {
  const [renaming, setRenaming] = React.useState(null);
  const all = slide?.shapes || [];
  const topLevel = all.filter((s) => s.groupId == null);
  const rows = [...topLevel].reverse();
  const childrenOf = (id) => [...all.filter((s) => s.groupId === id)].reverse();
  const pos = selected != null ? topLevel.findIndex((s) => s.id === selected) : -1;
  const n = topLevel.length;
  const selectedShape = selected != null ? all.find((s) => s.id === selected) : null;

  const row = (s, indent) => (
    <div
      key={s.id}
      className={`sl-layer${selectedIds.includes(s.id) ? ' active' : ''}${s.hidden ? ' off' : ''}`}
      data-shape={s.id}
      style={indent ? { paddingLeft: 14 + indent * 16 } : undefined}
      onClick={(e) => ((e.shiftKey || e.ctrlKey || e.metaKey) && s.groupId == null ? onToggle(s.id) : onSelect(s.id))}
      onDoubleClick={() => setRenaming({ id: s.id, name: s.name || '' })}
      title={t('slides.click-select-shift')}
    >
      <button
        type="button"
        className="sl-eye"
        title={s.hidden ? t('slides.show-this-shape') : t('slides.hide-this-shape')}
        onClick={(e) => {
          e.stopPropagation();
          act('hideShape', { id: s.id, hidden: !s.hidden });
        }}
      >
        <Icon name="eye" size={14} />
      </button>
      <Icon name={s.kind === 'group' ? 'grid' : s.text ? 'textbox' : LAYER_ICONS[s.kind] || 'shape'} size={14} />
      {renaming?.id === s.id ? (
        <input
          autoFocus
          className="rw-input sl-layer-name"
          value={renaming.name}
          onChange={(e) => setRenaming({ ...renaming, name: e.target.value })}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              act('renameShape', { id: s.id, name: renaming.name });
              setRenaming(null);
            }
            if (e.key === 'Escape') setRenaming(null);
          }}
          onBlur={() => setRenaming(null)}
          onClick={(e) => e.stopPropagation()}
        />
      ) : (
        <span className="sl-layer-text">
          <span className="sl-layer-title">{s.name || `${s.kind} ${s.id}`}</span>
          {s.text?.paragraphs?.length ? <span className="sl-layer-words">{s.text.paragraphs.map((p) => p.plain).join(' ').slice(0, 70)}</span> : null}
        </span>
      )}
    </div>
  );

  return (
    <div className="sl-layers">
      <div className="sl-layers-tools">
        <Button icon="chevronUp" title={t('common.bring-forward')} disabled={pos < 0 || pos >= n - 1} onClick={() => act('order', 'forward')} />
        <Button icon="chevronDown" title={t('common.send-backward-2')} disabled={pos <= 0} onClick={() => act('order', 'backward')} />
        <Button label={t('common.front')} title={t('slides.bring-to-front')} disabled={pos < 0 || pos >= n - 1} onClick={() => act('order', 'front')} />
        <Button label={t('common.back')} title={t('slides.send-to-back')} disabled={pos <= 0} onClick={() => act('order', 'back')} />
        <Spacer />
        <Button icon="grid" title={selectedIds.length < 2 ? t('slides.select-two-more') : t('common.group')} disabled={selectedIds.length < 2} onClick={() => act('group')} />
        <Button icon="grid" title={selectedShape?.kind !== 'group' ? t('common.select-group') : t('common.ungroup')} disabled={selectedShape?.kind !== 'group'} onClick={() => act('ungroup')} />
        <Spacer />
        <Button icon="trash" title={t('slides.delete-selected-shape')} disabled={!selectedIds.length} onClick={() => act('deleteShape')} />
      </div>
      {rows.length ? (
        rows.map((s) => (
          <React.Fragment key={s.id}>
            {row(s, 0)}
            {s.kind === 'group' ? childrenOf(s.id).map((c) => row(c, 1)) : null}
          </React.Fragment>
        ))
      ) : (
        <div className="sl-pane-empty">{t('slides.nothing-slide-yet')}</div>
      )}
    </div>
  );
}

/**
 * The deck's own layouts as a gallery — each drawn as the boxes its
 * placeholders make, the way PowerPoint's Layout gallery draws them. A
 * click puts the current slide on that layout; New starts a slide from it.
 */
/**
 * Design → Design Ideas: the layouts this slide's own title, words and
 * pictures suit, each drawn as the slide would be; a click applies one. Asked
 * for again whenever the slide or the deck changes.
 */
/** The Design Ideas' names in the window's language, by idea (the engine names them in English). */
const IDEA_NAMES = {
  'picture-right': msg('slides.picture-right-words'),
  'picture-left': msg('slides.picture-left-words'),
  'picture-band': msg('slides.picture-across-slide'),
  'pictures-row': msg('slides.pictures-row-under'),
  'title-band': msg('slides.title-band-themes'),
  'side-bar': msg('slides.accent-bar-down'),
  centred: msg('slides.title-middle-words'),
  'deep-ground': msg('slides.light-words-themes'),
};
const ideaName = (idea) => (IDEA_NAMES[idea.id] ? t(IDEA_NAMES[idea.id]) : idea.name);

function IdeasPane({ shell, doc, index, act, tried = null }) {
  const [ideas, setIdeas] = useState(null);
  // An idea just tried: the ideas stay those of the slide as it was, the tried one marked.
  const trying = Boolean(tried && tried.slide === index && (tried.busy || tried.version === doc?.version));
  useEffect(() => {
    if (trying && ideas) return undefined;
    let live = true;
    setIdeas(null);
    Promise.resolve(shell.doc.designIdeas({ id: doc.id, slide: index, width: 220 })).then((list) => { if (live) setIdeas(list || []); }).catch(() => { if (live) setIdeas([]); });
    return () => { live = false; };
  }, [shell, doc?.id, doc?.version, index]);
  if (!ideas) return <div className="sl-ideas-note">{t('slides.working-out-designs')}</div>;
  if (!ideas.length) return <div className="sl-ideas-note">{t('slides.no-design-ideas')}</div>;
  return (
    <div className="sl-ideas">
      {ideas.map((idea) => (
        <button key={idea.id} type="button" className={`sl-idea${trying && tried.idea === idea.id ? ' on' : ''}`} aria-pressed={trying && tried.idea === idea.id} data-idea={idea.id} data-tip={ideaName(idea)} onClick={() => act('designIdea', idea.id)}>
          <span className="sl-idea-pic" dangerouslySetInnerHTML={{ __html: idea.svg || '' }} />
          <span className="sl-idea-name">{ideaName(idea)}</span>
        </button>
      ))}
    </div>
  );
}

function DesignsPane({ layouts, current, size, act }) {
  const W = size?.width || 960;
  const H = size?.height || 540;
  if (!layouts?.length) return <div className="sl-pane-empty">{t('slides.deck-no-layouts')}</div>;
  return (
    <div className="sl-designs">
      {layouts.map((l) => (
        <div
          key={l.part}
          className={`sl-design${l.part === current ? ' active' : ''}`}
          data-layout={l.part}
          title={l.part === current ? t('slides.name-slides-layout', { name: l.name }) : t('slides.name-click-put', { name: l.name })}
          onClick={() => (l.part === current ? null : act('applyLayout', l.part))}
        >
          <svg className="sl-design-pic" viewBox={`0 0 ${W} ${H}`} aria-hidden="true">
            <rect x="0" y="0" width={W} height={H} className="sl-design-bg" />
            {l.placeholders.map((p, i) => (
              <rect key={i} x={p.geometry.x} y={p.geometry.y} width={Math.max(1, p.geometry.w)} height={Math.max(1, p.geometry.h)} rx={W * 0.006} className={`sl-design-ph${/title/i.test(p.type) ? ' title' : ''}`} />
            ))}
          </svg>
          <div className="sl-design-foot">
            <span className="sl-design-name">{l.name}</span>
            <button
              type="button"
              className="sl-design-new"
              title={t('slides.new-slide-name', { name: l.name })}
              onClick={(e) => {
                e.stopPropagation();
                act('newSlideFrom', l);
              }}
            >
              {t('slides.new')}
            </button>
          </div>
        </div>
      ))}
    </div>
  );
}

const CSS = `
/* the right-hand panes ------------------------------------------------------ */
.sl-format-head { padding: 8px 12px; font-weight: 600; font-size: 12.5px; border-bottom: 1px solid var(--line-soft); }
.sl-format section { padding: 10px 12px; border-bottom: 1px solid var(--line-soft); }
.sl-format h4 { margin: 0 0 8px; font-size: 11px; text-transform: uppercase; letter-spacing: .05em; color: var(--ink-3); font-weight: 600; }
.sl-swatches { display: grid; grid-template-columns: repeat(10, 1fr); gap: 4px; margin-bottom: 5px; }
.sl-patterns { display: grid; grid-template-columns: repeat(auto-fill, minmax(24px, 1fr)); gap: 3px; margin-bottom: 6px; }
.sl-pattern { padding: 0; border: 1px solid var(--line-soft); border-radius: 3px; background: var(--window); line-height: 0; cursor: pointer; }
.sl-pattern.current { outline: 2px solid var(--accent); outline-offset: 1px; }
.sl-swatch { height: 18px; border-radius: 4px; border: 1px solid rgba(0, 0, 0, .14); cursor: pointer; padding: 0; }
.sl-swatch:hover { transform: scale(1.12); }
.sl-swatch.current { outline: 2px solid var(--accent); outline-offset: 1px; }
.sl-format-row { display: flex; gap: 8px; align-items: center; margin-top: 6px; font-size: 12px; }
.sl-format-row label { display: flex; flex-direction: column; gap: 3px; flex: 1; font-size: 11.5px; color: var(--ink-2); }
.sl-format-row select.rw-input { height: 26px; font-size: 12px; }
.sl-format-kinds { flex-wrap: wrap; gap: 6px; }
.sl-chip { white-space: nowrap; border: 1px solid var(--line); background: var(--surface); border-radius: 999px; padding: 3px 10px; font-size: 11.5px; color: var(--ink-2); }
.sl-chip:hover, .sl-chip.current { color: var(--accent-text); border-color: var(--accent); }
.sl-format-slider { min-width: 120px; }
.sl-format-slider input[type="range"] { width: 100%; }
.sl-format-check { flex-direction: row !important; align-items: center; gap: 5px !important; }
.sl-colour { width: 30px; height: 24px; padding: 0 2px; border: 1px solid var(--line); border-radius: 4px; background: var(--surface); }
.sl-pane-empty { padding: 14px; color: var(--ink-3); font-size: 12.5px; }
.sl-layers { display: flex; flex-direction: column; }
.sl-layers-tools { display: flex; align-items: center; gap: 2px; padding: 6px 8px; border-bottom: 1px solid var(--line-soft); }
.sl-layer { display: flex; align-items: center; gap: 8px; padding: 6px 10px; cursor: default; border-bottom: 1px solid var(--line-soft); font-size: 12.5px; color: var(--ink); }
.sl-layer:hover { background: var(--surface-2); }
.sl-layer.active { background: var(--selected); box-shadow: inset 3px 0 0 var(--accent); }
.sl-layer.off .sl-layer-text, .sl-layer.off > svg { opacity: .4; }
.sl-layer.off .sl-eye { opacity: .35; }
.sl-layer-text { display: flex; flex-direction: column; min-width: 0; flex: 1; }
.sl-layer-title { font-weight: 500; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.sl-layer-words { color: var(--ink-3); font-size: 11.5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.sl-eye { border: 0; background: transparent; color: var(--ink-3); padding: 2px; display: grid; place-items: center; border-radius: 4px; }
.sl-eye:hover { color: var(--ink); background: var(--surface-2); }
.sl-layer-name { flex: 1; min-width: 0; height: 24px; }
.sl-designs { display: grid; grid-template-columns: 1fr; gap: 10px; padding: 10px; }
.sl-design { border: 1px solid var(--line); border-radius: var(--r-2); overflow: hidden; background: var(--surface); cursor: pointer; transition: box-shadow var(--fast), border-color var(--fast); }
.sl-design:hover { border-color: var(--accent); box-shadow: var(--shadow-1); }
.sl-design.active { border-color: var(--accent); box-shadow: 0 0 0 2px color-mix(in srgb, var(--accent) 30%, transparent); cursor: default; }
.sl-design-pic { display: block; width: 100%; height: auto; }
.sl-design-bg { fill: #fff; }
.sl-design-ph { fill: rgba(120, 130, 150, .18); stroke: rgba(120, 130, 150, .6); stroke-width: 6; stroke-dasharray: 18 12; }
.sl-design-ph.title { fill: color-mix(in srgb, var(--accent) 16%, transparent); stroke: color-mix(in srgb, var(--accent) 70%, transparent); }
.sl-design-foot { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding: 6px 9px; font-size: 12px; border-top: 1px solid var(--line-soft); }
.sl-design-name { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.sl-design-new { flex: none; border: 1px solid var(--line); background: var(--surface); border-radius: 999px; padding: 2px 9px; font-size: 11.5px; color: var(--ink-2); }
.sl-design-new:hover { color: var(--accent-text); border-color: var(--accent); }

.sl-sorter { display: flex; flex-direction: column; gap: 6px; padding: 8px; }
/* Slide Master view's strip: the master, then its layouts indented under it, smaller, joined by a rule. */
.sl-masterstrip { gap: 8px; }
.sl-mthumb { flex-direction: column; gap: 3px; position: relative; }
.sl-mthumb .sl-thumb-card { flex: none; width: 100%; }
/* A notes or handout page keeps its own shape — portrait, as often as not. */
.sl-mthumb-notes .sl-thumb-card, .sl-mthumb-handout .sl-thumb-card { aspect-ratio: auto; width: 62%; }
.sl-thumb.sl-mthumb-layout { padding-left: 22px; }
.sl-mthumb-layout::before { content: ''; position: absolute; left: 9px; top: -8px; bottom: 50%; width: 9px; border-left: 1px solid var(--line-strong); border-bottom: 1px solid var(--line-strong); border-bottom-left-radius: 4px; }
.sl-mthumb-name { display: flex; align-items: center; gap: 6px; font-size: 11px; color: var(--ink-2); padding: 0 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.sl-mthumb-master .sl-mthumb-name { font-weight: 600; color: var(--ink); }
.sl-mthumb.active .sl-mthumb-name { color: var(--accent-text); }
.sl-mthumb-used { flex: none; min-width: 16px; height: 16px; padding: 0 4px; border-radius: 8px; background: var(--surface-2); border: 1px solid var(--line-soft); color: var(--ink-3); font-size: 10px; display: inline-grid; place-items: center; }
/* A section's heading, above its first slide, as PowerPoint draws one: the name and how many slides. */
.sl-section { display: flex; align-items: baseline; gap: 6px; min-width: 0; padding: 6px 2px 0 20px; border: 0; background: transparent; text-align: left; cursor: pointer; }
.sl-sortergrid .sl-section { grid-column: 1 / -1; padding-left: 2px; }
.sl-section + .sl-section, .sl-sorter .sl-section:first-child { padding-top: 0; }
.sl-section-name { font-size: 11.5px; font-weight: 600; color: var(--ink-2); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.sl-section:hover .sl-section-name { color: var(--accent-text); }
.sl-section-count { font-size: 10.5px; color: var(--ink-3); flex: none; }
.sl-thumb { display: flex; align-items: stretch; gap: 7px; border: 0; background: transparent; padding: 0; text-align: left; position: relative; cursor: pointer; }
.sl-thumb-hit { position: absolute; inset: 0; z-index: 0; margin: 0; padding: 0; border: 0; background: transparent; cursor: pointer; border-radius: 5px; }
.sl-thumb-hit:focus-visible { outline: none; }
.sl-thumb:has(> .sl-thumb-hit:focus-visible) .sl-thumb-card { outline: 2px solid var(--accent); outline-offset: 2px; }
.sl-thumb > .sl-thumb-n, .sl-thumb .sl-thumb-card { position: relative; z-index: 1; }
.sl-thumb-n { width: 16px; font-size: 11px; color: var(--ink-3); padding-top: 3px; flex: none; text-align: right; }
.sl-thumb-card {
  flex: 1; min-width: 0; aspect-ratio: var(--sl-ratio, 16 / 9); border: 2px solid var(--line); border-radius: var(--r-2);
  background: var(--surface); padding: 7px 8px; overflow: hidden; transition: border-color var(--fast);
}
.sl-thumb:hover .sl-thumb-card { border-color: var(--line-strong); }
.sl-thumb.active .sl-thumb-card { border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft); }
.sl-thumb-title {
  font-size: 10.5px; line-height: 1.3; color: var(--ink-2); display: -webkit-box;
  -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden;
}
/* A real picture of the slide, the same drawing smaller. */
.sl-thumb-card:has(.sl-thumb-pic) { padding: 0; background: #fff; }
.sl-thumb-pic { display: block; line-height: 0; }
.sl-thumb-pic svg { display: block; width: 100%; height: auto; }
/* Slide Show → Hide Slide: left dim, the way PowerPoint fades a hidden slide, its number struck through. */
.sl-thumb.hidden .sl-thumb-card, .sl-sortercard.hidden .sl-thumb-pic, .sl-sortercard.hidden .sl-thumb-title { opacity: .45; }
.sl-thumb.hidden .sl-thumb-n, .sl-sortercard.hidden .sl-sortern { text-decoration: line-through; }
.sl-fit { position: relative; flex: none; }

.sl-stage { position: relative; flex: 1; min-height: 0; overflow: auto; display: grid; place-items: center; padding: 22px; background: var(--window); }
.sl-slide { position: relative; box-shadow: var(--shadow-2); background: #fff; }
.sl-svg svg { display: block; width: 100%; height: 100%; }
.sl-hit { position: absolute; border: 1px solid transparent; background: transparent; border-radius: 2px; min-height: 8px; min-width: 8px; cursor: move; }
.sl-hit.dragging { border: 1px dashed var(--accent); background: rgba(43, 95, 217, 0.08); z-index: 4; }
.sl-handle { position: absolute; z-index: 5; background: #fff; border: 1.5px solid var(--accent); border-radius: 2px; box-sizing: border-box; }
.sl-stage:focus { outline: none; }

.sl-hit:hover { border-color: var(--accent-line); background: rgba(43, 95, 217, 0.06); }
/* Home → Find (Ctrl+F) and Replace (Ctrl+H): a small pane pinned to the
   stage's own top right, over whatever slide is on screen — Word's find
   pane, not a dialog that covers the slide. It sits above the stage's
   scroll, the way an absolutely positioned child of a relatively positioned
   scroller always does. */
.sl-find {
  position: absolute; top: 12px; right: 22px; z-index: 20; display: flex; flex-direction: column; gap: 6px;
  background: var(--surface); border: 1px solid var(--line); border-radius: var(--r-3);
  padding: 8px 10px; box-shadow: var(--shadow-2); width: 268px;
}
.sl-find-row { display: flex; align-items: center; gap: 6px; }
.sl-find-row .rw-input { flex: 1; min-width: 0; }
.sl-find-count { font-size: 12px; color: var(--ink-3); white-space: nowrap; min-width: 3.5em; text-align: right; }
.sl-find-case { display: flex; align-items: center; gap: 5px; font-size: 12px; color: var(--ink-2); white-space: nowrap; }
.sl-find-note { font-size: 12px; color: var(--ink-3); }
/* The shape the pane is on now, over its ordinary selection ring, so
   stepping through hits reads as something distinct from a plain click. */
.sl-hit.find-current { border-color: #d9a300; box-shadow: 0 0 0 2px rgba(217, 163, 0, 0.35); }
/* A table's per-cell hit layer, over the grid the SVG already drew. */
.sl-cell-hit { position: absolute; z-index: 2; cursor: text; border: 1px solid transparent; box-sizing: border-box; }
.sl-cell-hit:hover { border-color: var(--accent-line); background: rgba(43, 95, 217, 0.06); }
/* Design → Design Ideas. */
.sl-ideas { display: flex; flex-direction: column; gap: 10px; padding: 8px; }
.sl-idea { display: flex; flex-direction: column; gap: 4px; padding: 6px; border: 1px solid var(--line); border-radius: 6px; background: var(--surface); color: inherit; cursor: pointer; text-align: start; }
.sl-idea:hover { border-color: var(--accent); }
.sl-shape-draw { position: absolute; inset: 0; z-index: 30; cursor: crosshair; }
.sl-shape-draw-box { position: absolute; border: 1px dashed var(--accent); background: color-mix(in srgb, var(--accent) 8%, transparent); pointer-events: none; }
.sl-idea.on { border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft); }
.sl-idea-pic svg { display: block; width: 100%; height: auto; box-shadow: 0 1px 3px rgba(0,0,0,.18); }
.sl-idea-name { font-size: 12px; opacity: .8; }
.sl-ideas-note { padding: 12px; opacity: .75; font-size: 13px; }
.sl-editor {
  position: absolute; border: 2px solid var(--accent); border-radius: 3px; padding: 4px 6px;
  font: inherit; font-size: 15px; background: #fff; color: #111; resize: none; outline: none; z-index: 5;
}
/* The box editor: the words in their own look, over the box's fill, the box's insets round them. */
.sl-editor.sl-rich {
  box-sizing: border-box; padding: 3.6px 7.2px; border: 1px dashed var(--accent); border-radius: 0;
  background: transparent; color: #1a1a1a; line-height: 1.2; cursor: text; overflow: visible; overflow-wrap: break-word;
}
.sl-rich > div { margin: 0; }
.sl-rich > div[data-bullet]::before { content: attr(data-bullet); display: inline-block; min-width: 1.1em; margin-inline-end: 0.25em; }
.sl-notes {
  display: block; width: 100%; box-sizing: border-box; margin: 0; border: 0; border-top: 1px solid var(--line); border-radius: 0;
  background: var(--chrome); padding: 9px 18px; font: inherit; font-size: 12.5px; color: var(--ink); line-height: 1.45;
  height: 72px; min-height: 40px; max-height: 110px; overflow: auto; white-space: pre-wrap; resize: none; outline: none; flex: none;
}
.sl-notes::placeholder { color: var(--ink-3); }
.sl-notes:focus { background: var(--surface); }

.sl-hit.selected { border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft); }
/* The primary of a multi-selection — the one Font/Paragraph act on — wears
   a solid ring; the rest of the selection wears the ordinary dashed one. */
.sl-hit.selected.primary { box-shadow: 0 0 0 2px var(--accent); }
/* Several selected: one dashed frame around the whole selection, under the
   individual outlines and never itself a drag or resize target. */
.sl-selection-frame { position: absolute; z-index: 3; pointer-events: none; border: 1.5px dashed var(--accent); box-sizing: border-box; }
/* The rotation handle: a small circle above the selection, joined to it by
   a thin line that orbits with the shape as it turns. */
.sl-rotate-line { position: absolute; z-index: 5; background: var(--accent); pointer-events: none; }
.sl-model3d-handle { position: absolute; z-index: 6; display: grid; place-items: center; border-radius: 50%; border: 1.5px solid var(--accent); background: rgba(255, 255, 255, 0.85); color: var(--accent-text); cursor: grab; box-sizing: border-box; }
.sl-model3d-handle:active { cursor: grabbing; }
.sl-model3d-preview { position: absolute; z-index: 3; pointer-events: none; }
.sl-rotate-handle {
  position: absolute; z-index: 6; background: #fff; border: 1.5px solid var(--accent); border-radius: 50%;
  box-sizing: border-box; cursor: grab;
}
.sl-rotate-handle:active { cursor: grabbing; }
/* View → Show: rulers beside the slide, gridlines and guides over it. */
.sl-ruler-h { position: absolute; left: 0; right: 0; top: -14px; height: 12px; background: repeating-linear-gradient(to right, var(--ink-3) 0 1px, transparent 1px 48px); opacity: .5; }
.sl-ruler-v { position: absolute; top: 0; bottom: 0; left: -14px; width: 12px; background: repeating-linear-gradient(to bottom, var(--ink-3) 0 1px, transparent 1px 48px); opacity: .5; }
.sl-gridlines { position: absolute; inset: 0; pointer-events: none; background-image: linear-gradient(to right, rgba(0,0,0,.12) 1px, transparent 1px), linear-gradient(to bottom, rgba(0,0,0,.12) 1px, transparent 1px); background-size: 48px 48px; }
.sl-guides { position: absolute; inset: 0; pointer-events: none; background-image: linear-gradient(to right, transparent calc(50% - 1px), rgba(200,0,0,.6) calc(50% - 1px), rgba(200,0,0,.6) 50%, transparent 50%), linear-gradient(to bottom, transparent calc(50% - 1px), rgba(200,0,0,.6) calc(50% - 1px), rgba(200,0,0,.6) 50%, transparent 50%); }
/* View → Colour/Greyscale. */
.sl-stage.tone-grey .sl-fit { filter: grayscale(1); }
.sl-stage.tone-mono .sl-fit { filter: grayscale(1) contrast(4); }
/* Slide Sorter and Outline View. */
.sl-sortergrid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 14px; width: 100%; align-self: start; }
.sl-sortercard { position: relative; border: 2px solid var(--line); border-radius: var(--r-2); background: #fff; padding: 0; overflow: hidden; aspect-ratio: var(--sl-ratio, 16 / 9); cursor: pointer; }
/* Portrait slides: the strip's cards narrower, so one is not a whole screen tall. */
.sl-sorter.portrait .sl-thumb-card { flex: 0 1 60%; }
.sl-sortercard:hover { border-color: var(--line-strong); }
.sl-sortercard.active { border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft); }
.sl-sortern { position: absolute; left: 6px; bottom: 4px; font-size: 11px; color: var(--ink-3); background: rgba(255,255,255,.85); padding: 0 5px; border-radius: 3px; }
.sl-outline { width: min(760px, 100%); align-self: start; display: flex; flex-direction: column; gap: 4px; }
.sl-outlineitem { display: flex; gap: 10px; align-items: flex-start; text-align: left; border: 1px solid transparent; border-radius: var(--r-2); background: transparent; padding: 6px 10px; cursor: pointer; }
.sl-outlineitem:hover { background: var(--hover); }
.sl-outlineitem.active { border-color: var(--accent); background: var(--surface); }
.sl-outlineitem .sl-sortern { position: static; }
.sl-outlinetitle { font-weight: 600; font-size: 13px; }
.sl-outlinetext { font-size: 12px; color: var(--ink-2); margin-top: 2px; white-space: pre-wrap; }
.sl-notespage { border-top: 1px solid var(--line); background: var(--surface); padding: 12px 18px; font: inherit; font-size: 13px; min-height: 160px; resize: none; outline: none; color: var(--ink); }

.sl-present { position: fixed; inset: 0; background: #000; display: grid; place-items: center; z-index: 200; }
/* The show: two layers in one box while a transition plays, one otherwise. */
.sl-show-stage { position: relative; overflow: hidden; background: #000; isolation: isolate; }
.sl-show-layer { position: absolute; inset: 0; background: #fff; will-change: transform, opacity, clip-path; }
.sl-show-layer svg { display: block; width: 100%; height: 100%; }
/* Animations: a shape turns and grows about its own middle. */
.sl-show-layer g[data-shape], .sl-preview g[data-shape], .pv-stage g[data-shape], .pv-thumb g[data-shape] { transform-box: fill-box; transform-origin: 50% 50%; }
.sl-show-layer g[data-para], .sl-preview g[data-para], .pv-stage g[data-para], .pv-thumb g[data-para] { transform-box: fill-box; transform-origin: 50% 50%; }
.sl-motion-paths { position: absolute; left: 0; top: 0; overflow: visible; pointer-events: none; z-index: 4; }
.sl-motion-paths path { stroke: #7f7f7f; }
.sl-motion-paths g.current path { stroke: var(--accent); }
.sl-motion-paths circle.start { fill: #2e9d4a; }
.sl-motion-paths circle.end { fill: #d13438; }
/* The numbers beside animated shapes on the stage (Animations tab): PowerPoint's grey tags, the picked one in the accent. */
.sl-anim-badge { position: absolute; z-index: 7; display: grid; place-items: center; padding: 0; border: 1px solid #8a8f98; background: #f3f4f6; color: #30343b; font-weight: 600; font-variant-numeric: tabular-nums; line-height: 1; cursor: pointer; box-sizing: border-box; box-shadow: 0 1px 2px rgba(0,0,0,.12); }
.sl-anim-badge:hover { border-color: var(--accent); color: var(--accent-text); }
.sl-anim-badge.current { background: var(--accent-fill); border-color: var(--accent-fill); color: #fff; }
/* Animations → Animation Pane. */
.sl-animpane { display: flex; flex-direction: column; }
.sl-animrow { display: flex; align-items: center; gap: 7px; padding: 6px 10px 6px 6px; border-bottom: 1px solid var(--line-soft); font-size: 12.5px; color: var(--ink); cursor: default; }
.sl-animrow:hover { background: var(--surface-2); }
.sl-animrow.active { background: var(--selected); box-shadow: inset 3px 0 0 var(--accent); }
.sl-animrow.drop { box-shadow: inset 0 2px 0 var(--accent); }
.sl-animrow-n { width: 16px; flex: none; text-align: right; font-size: 11.5px; color: var(--ink-2); font-variant-numeric: tabular-nums; }
.sl-animrow-trigger { width: 14px; flex: none; display: grid; place-items: center; color: var(--ink-3); }
.sl-animrow-star { flex: none; }
/* A star in each kind's own colour, as PowerPoint draws them: green in, gold emphasis, red out. */
.sl-an-entr .sl-animrow-star, .rw-btn.sl-an-entr svg { color: #2e9a4a; }
.sl-an-emph .sl-animrow-star, .rw-btn.sl-an-emph svg { color: #c28d00; }
.sl-an-exit .sl-animrow-star, .rw-btn.sl-an-exit svg { color: #cf4338; }
.sl-an-path .sl-animrow-star, .sl-an-media .sl-animrow-star, .sl-an-other .sl-animrow-star, .rw-btn.sl-an-none svg { color: var(--ink-3); }
.sl-animrow-star path, .rw-btn.sl-an-entr svg path, .rw-btn.sl-an-emph svg path, .rw-btn.sl-an-exit svg path { fill: color-mix(in srgb, currentColor 22%, transparent); }
/* Transitions → Preview, over the editing stage. */
.sl-preview { position: absolute; inset: 0; z-index: 9; overflow: hidden; background: #000; pointer-events: none; }
.sl-preview-layer { position: absolute; inset: 0; background: #fff; }
.sl-preview-layer:empty { background: #000; }
.sl-preview-layer svg { display: block; width: 100%; height: 100%; }
/* The strip's star: this slide has a transition (or animations). */
.sl-thumb-n { display: flex; flex-direction: column; align-items: flex-end; gap: 4px; }
.sl-thumb-fx { display: grid; place-items: center; color: var(--ink-3); text-decoration: none; }
.sl-thumb.active .sl-thumb-fx { color: var(--accent-text); }
.sl-sorterfx { position: absolute; right: 6px; bottom: 4px; display: grid; place-items: center; color: var(--ink-3); background: rgba(255,255,255,.85); padding: 1px 3px; border-radius: 3px; }
/* Ribbon fields: Duration, the Advance Slide ticks and After. */
.sl-rb-field { display: flex; align-items: center; gap: 6px; height: 26px; font-size: 12px; color: var(--ink-2); white-space: nowrap; padding: 0 4px; }
.sl-rb-field svg { color: var(--ink-2); }
.sl-rb-check { display: flex; align-items: center; gap: 6px; }
.sl-rb-field input[type="checkbox"] { margin: 0; accent-color: var(--accent); }
.sl-rb-seconds { width: 64px; height: 24px; padding: 0 4px 0 7px; font-size: 12px; font-variant-numeric: tabular-nums; }
.sl-rb-label { min-width: 54px; }
.sl-rb-caption { height: 20px; display: flex; align-items: center; padding: 0 4px; font-size: 11px; color: var(--ink-3); }
.sl-present-bar {
  position: fixed; z-index: 1; bottom: 14px; left: 50%; transform: translateX(-50%);
  color: rgba(255,255,255,0.55); font-size: 12px; letter-spacing: 0.02em;
}
/* Rehearse Timings: the clock in the corner, as PowerPoint's Recording bar. */
.sl-rehearse {
  position: fixed; z-index: 2; top: 12px; left: 12px; display: flex; align-items: baseline; gap: 6px;
  padding: 6px 12px; border-radius: 6px; background: rgba(20,20,20,0.78); color: rgba(255,255,255,0.8);
  font-size: 12px; font-variant-numeric: tabular-nums;
}
.sl-rehearse span:first-child { color: #ff6b6b; font-weight: 600; margin-right: 4px; }
.sl-rehearse b { color: #fff; font-size: 14px; font-weight: 600; }
`;

const SLIDE_SHORTCUTS = [
  ['Ctrl+S', t('common.save')], ['Ctrl+Z', t('common.undo')], ['Ctrl+N / Ctrl+O', t('slides.new-open')], ['Ctrl+M', t('slides.new-slide')],
  ['F5', t('slides.start-show-beginning')], ['Escape', t('slides.leave-the-show')], ['→ / Space / Page Down', t('slides.next-slide')], ['← / Page Up', t('slides.previous-slide')],
  ['↑ / ↓', t('slides.previous-next-slide')], [t('slides.double-click-text'), t('slides.edit-its-words')], ['Ctrl+Enter', t('slides.finish-editing')],
];

function SlidesShortcutsDialog({ onClose }) {
  return (
    <Dialog title={t('common.keyboard-shortcuts')} width={440} onClose={onClose} actions={<Button primary label={t('common.close')} onClick={onClose} />}>
      <dl className="about-list">
        {SLIDE_SHORTCUTS.map(([k, v]) => (
          <React.Fragment key={k}><dt>{k}</dt><dd>{v}</dd></React.Fragment>
        ))}
      </dl>
    </Dialog>
  );
}

/**
 * Speaker notes.
 *
 * The deck engine has always read these — an imported .pptx shows whatever its
 * author wrote — and until now there was no way to write one. They are per
 * slide, one paragraph per line, and stored in the file rather than beside it,
 * so they travel with the deck to PowerPoint and back.
 */
/** The first address a shape's words carry, or ''. */
/**
 * The heading a section draws above its first slide in the strip and the
 * sorter — its name and how many slides it holds — or nothing. A slide
 * starts a section when the one before it is in a different one, which
 * also draws a heading for a file whose sections are out of order. A click
 * goes to the slide; a double-click renames the section.
 */
function sectionHeading(model, entry, i, onRename, onGo) {
  const at = entry.section;
  if (at == null) return null;
  const before = i > 0 ? model.outline[i - 1] : null;
  if (before && before.section === at) return null;
  const section = (model.sections || [])[at];
  if (!section) return null;
  return (
    <button
      type="button"
      className="sl-section"
      data-section={at}
      title={tn(section.slides.length, 'slides.name-count-slide', { name: section.name })}
      onClick={onGo}
      onDoubleClick={() => onRename(section)}
    >
      <span className="sl-section-name">{section.name}</span>
      <span className="sl-section-count">{section.slides.length}</span>
    </button>
  );
}

function linkOf(shape) {
  return (shape?.text?.paragraphs || []).flatMap((p) => p.runs || []).map((r) => (r.link && typeof r.link === 'object' ? r.link.url : null)).find(Boolean) || '';
}

/** `office.rutba.io` is an address; `office.rutba.io` with no scheme is not. */
function normaliseAddress(url) {
  const text = String(url || '').trim();
  if (/^[a-z][a-z0-9+.-]*:/i.test(text)) return text;
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(text)) return `mailto:${text}`;
  return `https://${text}`;
}

/**
 * The sections left with no slides — every slide of one deleted — drawn after
 * the last slide so they are not lost: PowerPoint keeps an empty section, and
 * so does the file. A double-click renames one; Remove All Sections takes it.
 */
function emptySectionHeadings(model, onRename) {
  return (model?.sections || []).filter((s) => !s.slides.length).map((s) => (
    <button key={`empty${s.index}`} type="button" className="sl-section" data-section={s.index} title={t('slides.name-no-slides', { name: s.name })} onDoubleClick={() => onRename(s)}>
      <span className="sl-section-name">{s.name}</span>
      <span className="sl-section-count">0</span>
    </button>
  ));
}

/** Home → Section → Rename: the section's name, as PowerPoint asks for it. */
/** Slide Master → Rename: a layout's or the master's name. */
function PartNameDialog({ name: current, kind, onClose, onApply }) {
  const [name, setName] = useState(current || '');
  const label = kind === 'master' ? t('slides.rename-master') : t('slides.rename-layout');
  return (
    <Dialog
      title={label}
      width={380}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={t('common.rename')} className="sl-partname-ok" disabled={!name.trim()} onClick={() => onApply(name.trim())} />
        </>
      }
    >
      <Field label={kind === 'master' ? t('slides.master-name') : t('slides.layout-name')}>
        <input className="rw-input sl-partname" autoFocus value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && name.trim()) onApply(name.trim()); }} />
      </Field>
    </Dialog>
  );
}

/**
 * The notes under the slide in Normal view, typed where they are shown, as
 * PowerPoint's notes pane is ("Click to add notes" while empty). Kept as
 * typing pauses, when the box is left, and when another slide is chosen,
 * for the slide they were typed on; notes changed elsewhere (an undo, Notes
 * Page) show unless the box is being typed in. One per slide (keyed by it).
 */
const NotesStrip = forwardRef(function NotesStrip({ index, notes, style, onSave, onTyping }, ref) {
  const [text, setText] = useState(notes);
  const typing = useRef(false);
  const timer = useRef(null);
  const pending = useRef(null);
  const saved = useRef(notes);
  const keep = useRef(onSave);
  keep.current = onSave;
  saved.current = notes;
  useEffect(() => { if (!typing.current) setText(notes); }, [notes]);
  const flush = () => {
    clearTimeout(timer.current);
    const value = pending.current;
    pending.current = null;
    // Nothing to keep answers undefined; notes the presentation would not take answer null.
    if (value == null || value === saved.current) { onTyping?.(false); return undefined; }
    return Promise.resolve(keep.current(index, value)).then((next) => {
      if (next === null && pending.current == null) pending.current = value;
      if (pending.current == null) onTyping?.(false);
      return next;
    });
  };
  // A save takes what is typed here without waiting for the pause.
  useImperativeHandle(ref, () => ({ flush: async () => flush() }));
  // A slide chosen before the pause is over: what was typed is kept all the same.
  useEffect(() => () => flush(), []);
  return (
    <textarea
      className="sl-notes"
      data-role="slide-notes"
      data-slide={index}
      style={style}
      value={text}
      placeholder={t('slides.click-add-notes')}
      aria-label={t('common.notes')}
      spellCheck
      onFocus={() => { typing.current = true; }}
      onBlur={() => { typing.current = false; flush(); }}
      onChange={(e) => {
        const value = e.target.value;
        setText(value);
        pending.current = value;
        onTyping?.(true);
        clearTimeout(timer.current);
        timer.current = setTimeout(flush, 800);
      }}
    />
  );
});

/**
 * Insert → Shapes, drawn: over the slide while a shape waits to be drawn, a
 * crosshair; a drag draws the shape in the box dragged (Shift keeps it as
 * wide as it is high), a click puts it down at its usual size there, and
 * Esc or a press outside the slide puts it away. Points are the slide's own.
 */
function ShapeDraw({ size, preset, onDone, onCancel }) {
  const ref = useRef(null);
  const [box, setBox] = useState(null);
  useEffect(() => {
    const onKey = (e) => { if (e.key === 'Escape') { e.stopPropagation(); onCancel(); } };
    const onAway = (e) => { if (ref.current && !ref.current.contains(e.target) && !e.target.closest?.('.rw-menu, .rw-ribbon')) onCancel(); };
    window.addEventListener('keydown', onKey, true);
    window.addEventListener('mousedown', onAway, true);
    return () => { window.removeEventListener('keydown', onKey, true); window.removeEventListener('mousedown', onAway, true); };
  }, [onCancel]);
  const pointAt = (e) => {
    const r = ref.current.getBoundingClientRect();
    const k = size.width / Math.max(1, r.width);
    return { x: Math.max(0, Math.min(size.width, (e.clientX - r.left) * k)), y: Math.max(0, Math.min(size.height, (e.clientY - r.top) * k)) };
  };
  const shaped = (a, b, square) => {
    let dx = b.x - a.x, dy = b.y - a.y;
    if (square && preset !== 'line') { const d = Math.max(Math.abs(dx), Math.abs(dy)); dx = Math.sign(dx || 1) * d; dy = Math.sign(dy || 1) * d; }
    return { x: Math.min(a.x, a.x + dx), y: Math.min(a.y, a.y + dy), w: Math.abs(dx), h: Math.abs(dy), flip: preset === 'line' && dx !== 0 && dy !== 0 && (dx > 0) !== (dy > 0) };
  };
  const onMouseDown = (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const from = pointAt(e);
    setBox({ x: from.x, y: from.y, w: 0, h: 0 });
    const move = (ev) => { const b = shaped(from, pointAt(ev), ev.shiftKey); setBox(b); };
    const up = (ev) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      const b = shaped(from, pointAt(ev), ev.shiftKey);
      setBox(null);
      // A press with next to no drag is a click: the shape at its usual size there.
      if (Math.max(b.w, b.h) < 6) onDone({ at: from });
      else onDone({ box: { x: b.x, y: b.y, w: preset === 'line' ? b.w : Math.max(1, b.w), h: preset === 'line' ? b.h : Math.max(1, b.h) }, flip: b.flip });
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };
  return (
    <div ref={ref} className="sl-shape-draw" data-role="shape-draw" data-preset={preset} onMouseDown={onMouseDown}>
      {box ? <div className="sl-shape-draw-box" style={{ left: box.x, top: box.y, width: box.w, height: box.h }} /> : null}
    </div>
  );
}

/** What only a slide can take: refused while Slide Master view is on the stage. */
const MASTER_REFUSED = new Set(['addComment', 'replyComment', 'resolveComment', 'removeComment', 'removeAllComments', 'insertSlide', 'duplicateSlide', 'removeSlide', 'moveSlide', 'setNotes', 'setTransition', 'applyTransitionToAll', 'addAnimation', 'setAnimation', 'removeAnimation', 'moveAnimation', 'removeShapeAnimations', 'setSlideHidden', 'addSection', 'renameSection', 'removeSection', 'removeAllSections', 'applyLayout', 'resetSlide', 'setFooter', 'replaceText', 'replaceHit', 'replaceAllHits', 'addTable', 'addChart', 'setChartData', 'setTableCell', 'insertTableRow', 'removeTableRow', 'insertTableColumn', 'removeTableColumn', 'setTableLook', 'setTableCellFill']);

function SectionNameDialog({ name: current, onClose, onApply }) {
  const [name, setName] = useState(current || '');
  return (
    <Dialog
      title={t('slides.rename-section')}
      width={400}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={t('common.rename')} className="sl-section-ok" disabled={!name.trim()} onClick={() => onApply(name.trim())} />
        </>
      }
    >
      <div className="ml-form">
        <Field label={t('slides.section-name')}>
          <input className="rw-input sl-section-input" value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && name.trim()) onApply(name.trim()); }} onFocus={(e) => e.target.select()} autoFocus />
        </Field>
      </div>
    </Dialog>
  );
}

/** Insert → Link: a web address on the selected shape's words. */
function ShapeLinkDialog({ current, words, onClose, onApply, onRemove }) {
  const [url, setUrl] = useState(current || '');
  return (
    <Dialog
      title={t('common.link')}
      width={480}
      onClose={onClose}
      actions={
        <>
          {current ? <Button label={t('common.remove-link')} className="sl-link-remove" onClick={onRemove} /> : null}
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={current ? t('common.update') : t('common.add-link')} className="sl-link-ok" disabled={!url.trim()} onClick={() => onApply(normaliseAddress(url))} />
        </>
      }
    >
      <div className="ml-form">
        <Field label={t('common.words')}>
          <input className="rw-input" value={words || ''} disabled />
        </Field>
        <Field label={t('common.address')} hint={t('slides.web-address-mailto')}>
          <input className="rw-input sl-link-url" value={url} onChange={(e) => setUrl(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && url.trim()) onApply(normaliseAddress(url)); }} placeholder="https://office.rutba.io" autoFocus />
        </Field>
      </div>
    </Dialog>
  );
}

/** Insert → Chart → double-click, or Edit Data…: the categories, the series and their values, rewritten into the chart part. */
function ChartDataDialog({ chart, onClose, onApply }) {
  const [type, setType] = useState(chart.type || 'column');
  const [title, setTitle] = useState(chart.title || '');
  const [categories, setCategories] = useState([...(chart.categories || [])]);
  const [series, setSeries] = useState((chart.series || []).map((s) => ({ name: s.name || '', values: [...(s.values || [])] })));

  const setCategory = (row, value) => setCategories((c) => c.map((v, i) => (i === row ? value : v)));
  const setSeriesName = (col, value) => setSeries((list) => list.map((s, i) => (i === col ? { ...s, name: value } : s)));
  const setValue = (row, col, value) => setSeries((list) => list.map((s, i) => (i === col ? { ...s, values: s.values.map((v, ri) => (ri === row ? value : v)) } : s)));

  const addRow = () => {
    setCategories((c) => [...c, t('slides.category-number', { number: c.length + 1 })]);
    setSeries((list) => list.map((s) => ({ ...s, values: [...s.values, 0] })));
  };
  const removeRow = (row) => {
    setCategories((c) => c.filter((_, i) => i !== row));
    setSeries((list) => list.map((s) => ({ ...s, values: s.values.filter((_, i) => i !== row) })));
  };
  const addColumn = () => setSeries((list) => [...list, { name: t('slides.series-number', { number: list.length + 1 }), values: categories.map(() => 0) }]);
  const removeColumn = (col) => setSeries((list) => list.filter((_, i) => i !== col));

  const cell = { padding: '2px 4px' };
  return (
    <Dialog
      title={t('slides.edit-chart-data')}
      width={600}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button
            primary
            label={t('common.apply')}
            className="sl-chart-apply"
            disabled={!categories.length || !series.length}
            onClick={() => onApply({
              type,
              title: title.trim() || null,
              categories,
              series: series.map((s) => ({ name: s.name, values: s.values.map((v) => (v === '' || v == null ? null : Number(v))) })),
            })}
          />
        </>
      }
    >
      <div className="ml-form sl-chart-data">
        <div style={{ display: 'flex', gap: 12 }}>
          <div style={{ flex: '0 0 160px' }}>
            <Field label={t('slides.chart-type')}>
              <Select className="sl-chart-type" value={type} onChange={(e) => setType(e.target.value)}>
                <option value="column">{t('common.column')}</option>
                <option value="bar">{t('common.bar')}</option>
                <option value="line">{t('common.line')}</option>
                <option value="pie">{t('common.pie')}</option>
              </Select>
            </Field>
          </div>
          <div style={{ flex: 1 }}>
            <Field label={t('common.title')}>
              <input className="rw-input sl-chart-title" value={title} onChange={(e) => setTitle(e.target.value)} placeholder={t('slides.no-title')} />
            </Field>
          </div>
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ borderCollapse: 'collapse', width: '100%' }}>
            <thead>
              <tr>
                <th style={cell} />
                {series.map((s, ci) => (
                  <th key={ci} style={cell}>
                    <input className="rw-input sl-chart-series-name" data-col={ci} value={s.name} onChange={(e) => setSeriesName(ci, e.target.value)} style={{ width: 90 }} />
                  </th>
                ))}
                <th style={{ ...cell, width: 28 }}>
                  <Button icon="plus" title={t('slides.add-a-series')} onClick={addColumn} />
                </th>
              </tr>
            </thead>
            <tbody>
              {categories.map((catName, ri) => (
                <tr key={ri}>
                  <td style={cell}>
                    <input className="rw-input sl-chart-category" data-row={ri} value={catName} onChange={(e) => setCategory(ri, e.target.value)} style={{ width: 90 }} />
                  </td>
                  {series.map((s, ci) => (
                    <td key={ci} style={cell}>
                      <input
                        className="rw-input sl-chart-cell"
                        data-row={ri}
                        data-col={ci}
                        value={s.values[ri] ?? ''}
                        onChange={(e) => setValue(ri, ci, e.target.value)}
                        style={{ width: 70 }}
                      />
                    </td>
                  ))}
                  <td style={cell}>
                    <Button icon="trash" title={t('slides.remove-this-category')} disabled={categories.length <= 1} onClick={() => removeRow(ri)} />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div>
          <Button icon="plus" label={t('common.category')} onClick={addRow} />
          {series.length > 1 ? <Button icon="trash" label={t('slides.remove-last')} onClick={() => removeColumn(series.length - 1)} /> : null}
        </div>
        <p className="rw-hint" style={{ margin: 0 }}>{t('slides.pie-chart-draws')}</p>
      </div>
    </Dialog>
  );
}

/** Home → Editing: the words found on every slide, each match a step to its shape, and replaced across the deck. */
/**
 * Home → Find (Ctrl+F) and Replace (Ctrl+H): a small pane at the stage's own
 * top right, the way Word's find pane sits over the page rather than
 * covering it. Hits are recomputed as the words typed change (a short pause
 * so a fast typist is not chased by a search on every letter); Next and
 * Previous walk them one at a time, each landing on the hit's slide and
 * shape. `mode` decides whether the replace row shows from the start —
 * Ctrl+F opens to find only, Ctrl+H with it open — but either can reach the
 * other's row once open.
 */
/** The languages whose windows offer Match diacritics: those written in Arabic's letters. */
const RIGHT_TO_LEFT_LANGUAGES = new Set(['ar', 'ur', 'fa']);

function FindPane({ mode, onClose, onSearch, onGoto, onReplaceOne, onReplaceAll }) {
  const [find, setFind] = useState('');
  const [replace, setReplace] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  // Off, as PowerPoint in Arabic has it: a word is found whatever marks it is written with.
  const [matchDiacritics, setMatchDiacritics] = useState(false);
  const [hits, setHits] = useState([]);
  const [at, setAt] = useState(0);
  const [note, setNote] = useState(null);
  const [showReplace, setShowReplace] = useState(mode === 'replace');
  const atRef = useRef(0);
  atRef.current = at;
  const seq = useRef(0);

  const runSearch = useCallback(
    async (text, mc, { keepAt = false, note = null } = {}) => {
      const mine = ++seq.current;
      const found = text ? await onSearch(text, mc, matchDiacritics) : [];
      if (mine !== seq.current) return; // a later search landed first
      setHits(found);
      // A note the caller already has (Replace All's count) outranks the
      // search's own, or the count flashes and is gone.
      setNote(note || (text && !found.length ? t('slides.no-matches') : null));
      const nextAt = found.length ? (keepAt ? Math.min(atRef.current, found.length - 1) : 0) : 0;
      setAt(nextAt);
      onGoto(found.length ? found[nextAt] : null);
    },
    [onSearch, onGoto, matchDiacritics]
  );

  useEffect(() => {
    const t = setTimeout(() => runSearch(find, matchCase), 150);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [find, matchCase, matchDiacritics]);

  const step = (dir) => {
    if (!hits.length) return;
    const next = (at + dir + hits.length) % hits.length;
    setAt(next);
    onGoto(hits[next]);
  };

  const replaceOne = async () => {
    if (!hits.length) return;
    const ok = await onReplaceOne(hits[at], replace);
    if (ok) await runSearch(find, matchCase, { keepAt: true });
  };

  const replaceAll = async () => {
    if (!find) return;
    const n = await onReplaceAll(find, replace, matchCase, matchDiacritics);
    await runSearch(find, matchCase, { note: tn(n, 'slides.replaced-count-across') });
  };

  return (
    <div
      className="sl-find"
      // The pane sits inside the stage so it can be pinned over it; without
      // this the stage's own keyboard handler (nudge, delete, copy) would
      // see every keystroke typed here too, since it listens on a parent.
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === 'Escape') { onClose(); return; }
        if (e.key === 'Enter') { e.preventDefault(); step(e.shiftKey ? -1 : 1); }
      }}
    >
      <div className="sl-find-row">
        <Icon name="find" size={14} />
        <input autoFocus className="rw-input sl-find-text" placeholder={t('common.find')} value={find} onChange={(e) => setFind(e.target.value)} />
        <span className="sl-find-count">{find ? t('slides.at-of-total', { at: hits.length ? at + 1 : 0, total: hits.length }) : ''}</span>
      </div>
      <div className="sl-find-row">
        <Button icon="chevronUp" title={t('common.previous-match')} className="sl-find-prev" disabled={!hits.length} onClick={() => step(-1)} />
        <Button icon="chevronDown" title={t('common.next-match')} className="sl-find-next" disabled={!hits.length} onClick={() => step(1)} />
        <label className="sl-find-case">
          <input type="checkbox" className="sl-find-case-box" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} />
          {t('common.match-case')}
        </label>
        {RIGHT_TO_LEFT_LANGUAGES.has(language()) ? (
          <label className="sl-find-case" title={t('common.find-word-only')}>
            <input type="checkbox" className="sl-find-diacritics-box" checked={matchDiacritics} onChange={(e) => setMatchDiacritics(e.target.checked)} />
            {t('common.match-diacritics')}
          </label>
        ) : null}
        <Spacer />
        {showReplace ? null : <Button label={t('common.replace-2')} className="sl-find-toggle-replace" onClick={() => setShowReplace(true)} />}
        <Button icon="close" title={t('common.close')} className="sl-find-close" onClick={onClose} />
      </div>
      {showReplace ? (
        <>
          <div className="sl-find-row">
            <input className="rw-input sl-find-with" placeholder={t('common.replace-with')} value={replace} onChange={(e) => setReplace(e.target.value)} />
          </div>
          <div className="sl-find-row">
            <Button label={t('common.replace')} className="sl-find-replace-one" disabled={!hits.length} onClick={replaceOne} />
            <Button primary label={t('common.replace-all')} className="sl-find-replace" disabled={!find} onClick={replaceAll} />
          </div>
        </>
      ) : null}
      {note ? <div className="sl-find-note">{note}</div> : null}
    </div>
  );
}

/** Insert → Header & Footer: the date, the slide number and the footer's words, on this slide or all of them. */
function FooterDialog({ slide, shapes, preset, onClose, onApply }) {
  const found = (type) => shapes.find((s) => s.placeholder?.type === type) || null;
  const words = (s) => (s?.text?.paragraphs || []).map((p) => (p.runs || []).map((r) => r.text).join('')).join(' ').trim();
  const dt = found('dt');
  const [dateOn, setDateOn] = useState(Boolean(dt) || preset === 'date');
  const [dateAuto, setDateAuto] = useState(!dt || Boolean(dt.text?.paragraphs?.[0]?.runs?.some((r) => r.field)));
  const [dateText, setDateText] = useState(dt && !dt.text?.paragraphs?.[0]?.runs?.some((r) => r.field) ? words(dt) : '');
  const [numberOn, setNumberOn] = useState(Boolean(found('sldNum')) || preset === 'number');
  const [footerOn, setFooterOn] = useState(Boolean(found('ftr')));
  const [footerText, setFooterText] = useState(words(found('ftr')));
  const spec = () => ({
    date: dateOn ? (dateAuto ? { auto: true } : { text: dateText }) : false,
    slideNumber: numberOn,
    footer: footerOn ? footerText : '',
  });
  const row = { display: 'flex', alignItems: 'center', gap: 8 };
  return (
    <Dialog
      title={t('common.header-and-footer')}
      width={480}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button label={t('slides.apply-to-all')} className="sl-hf-all" onClick={() => onApply(spec(), true)} />
          <Button primary label={t('common.apply')} className="sl-hf-apply" onClick={() => onApply(spec(), false)} />
        </>
      }
    >
      <div className="ml-form">
        <label style={row}><input type="checkbox" className="sl-hf-date-on" checked={dateOn} onChange={(e) => setDateOn(e.target.checked)} /> {t('common.date-and-time')}</label>
        <div style={{ ...row, paddingLeft: 24 }}>
          <label style={row}><input type="radio" name="sl-hf-date" className="sl-hf-date-auto" disabled={!dateOn} checked={dateAuto} onChange={() => setDateAuto(true)} /> {t('slides.update-automatically')}</label>
          <label style={row}><input type="radio" name="sl-hf-date" disabled={!dateOn} checked={!dateAuto} onChange={() => setDateAuto(false)} /> {t('slides.fixed')}</label>
          <input className="rw-input sl-hf-date-text" style={{ flex: 1 }} disabled={!dateOn || dateAuto} value={dateText} onChange={(e) => setDateText(e.target.value)} placeholder={t('slides.spring-2026')} />
        </div>
        <label style={row}><input type="checkbox" className="sl-hf-number" checked={numberOn} onChange={(e) => setNumberOn(e.target.checked)} /> {t('slides.slide-number')}</label>
        <label style={row}><input type="checkbox" className="sl-hf-footer-on" checked={footerOn} onChange={(e) => setFooterOn(e.target.checked)} /> {t('common.footer')}</label>
        <input className="rw-input sl-hf-footer" style={{ marginLeft: 24 }} disabled={!footerOn} value={footerText} onChange={(e) => setFooterText(e.target.value)} placeholder={t('slides.words-along-bottom')} autoFocus={footerOn} />
        <p className="rw-hint" style={{ margin: 0 }}>
          {t('slides.slide-number-takes', { number: slide + 1 })}
        </p>
      </div>
    </Dialog>
  );
}

function NotesDialog({ slide, text, onClose, onSave }) {
  const [draft, setDraft] = useState(text || '');
  return (
    <Dialog
      title={t('slides.speaker-notes-slide', { number: slide + 1 })}
      width={560}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={t('common.save')} onClick={() => onSave(draft)} />
        </>
      }
    >
      <Field label={t('slides.only-see')} hint={t('slides.saved-presentation')}>
        <textarea
          className="rw-input"
          style={{ minHeight: 200, fontFamily: 'var(--font)', resize: 'vertical' }}
          rows={9}
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          autoFocus
        />
      </Field>
    </Dialog>
  );
}