// Rutba Pictures.
//
// A viewer whose whole job is to be instant, and to show you whatever you point
// it at. Four things make that true: a tile is a small JPEG the platform made
// once and kept (rutba://thumb), never the file itself; the grid and the
// filmstrip draw only the tiles you can see, so a folder of five thousand
// costs what a folder of fifty costs; the picture on the stage stays until
// the next one has decoded, so moving on never shows an empty frame; and
// video arrives by byte range, so a two-hour recording opens as fast as a
// thumbnail does.
//
// With nothing open the folder has the whole window — pictures, clips and
// the folders inside it — and one click opens a file with a filmstrip under
// it. Escape, or the folder button, goes back.
//
// A phone records which way up a picture is, and Chromium turns it that way
// when it decodes the file (image-orientation: from-image). The details
// panel says which way it was shot; the viewer does not turn it a second
// time.

import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  Ribbon, Group, Button, Separator, Icon, Spacer, Chip, Empty, Spinner, Panel, Content, Search,
  Select, Field, useToast, useMenu, useCommands, useShellCommands, menuItems, formatBytes, formatWhen, basename, dirname, t, tn,
} from '@rutba/office-ui';
import { megapixels, aspectName } from '@rutba/imaging/probe';
import { timecode } from '@rutba/media/timeline';
import { AppFrame, useAppMenu, useWindowFile, pickOpen, useFileDrop } from '../shell.js';
import {
  VIEWABLE, FAMILIES, SORTS, RATED, TILE_SIZES, kindOf, arrange, countByFamily, foldersOf, searchTree,
  fitColumns, gridWindow, stripWindow, stripCentre, neighbours, fileUrl, thumbUrl,
} from './pictures/library.js';
import { frameOf } from './pictures/frames.js';
import { durationOf, peekLength } from './pictures/durations.js';
import { nextIndex, formatLength, advanceAfter } from './pictures/show.js';
import { useMarks, useFolderCount } from './pictures/marks.js';
import { BatchDialog, canBatch } from './pictures/batch.js';
import { FileMarks, FILE_MARKS_CSS } from './pictures/file-marks.js';
import { usePages, PageStrip, pageUrl, pictureInfo as servedInfo, PAGES_CSS } from './pictures/pages.js';
import { PrintDialog, pageWords, wayOfShape } from '../print.js';
import { picturesPrintHtml, filePictures } from './pictures/print.js';
import { usePictureText, PictureTextBar, OcrLanguagesDialog, TextOverLayer, pixelsOf, loadPicture, OCR_CSS } from '../ocr-ui.js';
import { zoomedBox } from '../zoom-layout.js';
import { copyAndSay } from '../copy-out.js';

const INTERVALS = [
  { label: t('pictures.seconds-s', { seconds: 2 }), value: 2000 },
  { label: t('pictures.seconds-s', { seconds: 3 }), value: 3000 },
  { label: t('pictures.seconds-s', { seconds: 5 }), value: 5000 },
  { label: t('pictures.seconds-s', { seconds: 10 }), value: 10000 },
  { label: t('pictures.seconds-s', { seconds: 30 }), value: 30000 },
];

const TILE_TIPS = { s: t('pictures.small-tiles'), m: t('pictures.medium-tiles'), l: t('pictures.large-tiles') };

// The slideshow's own timing, kept apart from the folder's Play button
// above — that one leaves a clip running and stops at the ends unless
// asked to loop; the show always loops and always waits out a clip.
const SHOW_SECONDS = [2, 4, 8, 15];
const SHOW_KEY = 'pictures.slideshow';
const SHOW_DEFAULTS = { seconds: 4, sound: false };

const GAP = 6;
const STRIP_ITEM = 74;
const STRIP_GAP = 5;

/** What is remembered about how the window is arranged, on this machine. */
const VIEW_KEY = 'pictures.view';
const VIEW_DEFAULTS = { sort: 'name', tileSize: 'm', grid: false, filmstrip: true, details: true };
const readView = () => {
  try {
    return { ...VIEW_DEFAULTS, ...JSON.parse(localStorage.getItem(VIEW_KEY) || '{}') };
  } catch {
    return { ...VIEW_DEFAULTS };
  }
};

export default function Pictures({ app, shell, boot }) {
  const toast = useToast();
  const [folder, setFolder] = useState(null);
  const [entries, setEntries] = useState([]);
  const [current, setCurrent] = useState(null);
  useWindowFile(shell, current);
  const [details, setDetails] = useState(null);
  const [query, setQuery] = useState('');
  const [family, setFamily] = useState('all');
  // Ratings and tags, kept on this computer; the rating filter; and the search through the folders inside.
  const { marks, rate, tag, follow: followMarks } = useMarks(shell);
  const [rated, setRated] = useState(0);
  const [deep, setDeep] = useState(false);
  const [found, setFound] = useState(null);
  const [busy, setBusy] = useState(false);
  const [tab, setTab] = useState('home');
  // Batch edit: the folder's pictures resized, converted and renamed together.
  const [batching, setBatching] = useState(false);
  // File, Print: the picture on the stage, or every picture shown (pictures/print.js).
  const [printing, setPrinting] = useState(false);

  // How the window is arranged, remembered on this machine.
  const [view, setViewState] = useState(readView);
  const setView = useCallback((patch) => {
    setViewState((v) => {
      const next = { ...v, ...patch };
      try { localStorage.setItem(VIEW_KEY, JSON.stringify(next)); } catch { /* no storage, no memory */ }
      return next;
    });
  }, []);
  const { sort, tileSize, grid: showGrid, filmstrip, details: showDetails } = view;

  // View state
  const [zoom, setZoom] = useState(0); // 0 = fit to window
  const [spin, setSpin] = useState(0); // view-only rotation, in quarter turns
  // Counted up when this window changes a picture's file, so it is drawn afresh.
  const [fresh, setFresh] = useState(0);
  // With a picture open the ribbon folds to its tabs, so the picture gets the
  // room — the top especially. Expanding it is remembered on this machine.
  const [ribbonCollapsed, setRibbonCollapsed] = useState(() => {
    try { return localStorage.getItem('pictures.ribbon') !== 'open'; } catch { return true; }
  });
  const collapseRibbon = useCallback((next) => {
    setRibbonCollapsed(next);
    try { localStorage.setItem('pictures.ribbon', next ? 'collapsed' : 'open'); } catch { /* no storage, no memory */ }
  }, []);

  // The auto-navigator
  const [playing, setPlaying] = useState(false);
  const [interval, setIntervalMs] = useState(3000);
  const [loop, setLoop] = useState(true);
  const [shuffle, setShuffle] = useState(false);

  // The slideshow: a full-window show of the folder in its current order,
  // one item at a time, always looping. `showAt` is an index into `files`,
  // kept apart from `current` so leaving the folder to start a show, or
  // reordering it while a show plays, cannot lose the picture it was on.
  const [showOpen, setShowOpen] = useState(false);
  const [showAt, setShowAt] = useState(0);
  const [showPaused, setShowPaused] = useState(false);
  const [showSeconds, setShowSeconds] = useState(SHOW_DEFAULTS.seconds);
  const [showSound, setShowSound] = useState(SHOW_DEFAULTS.sound);
  // Two stacked layers: the next picture is decoded into whichever is
  // behind, then that one is brought to the front, which is what fades it
  // in over the one still showing.
  const [showLayers, setShowLayers] = useState(['', '']);
  const [showTop, setShowTop] = useState(0);
  const showTopRef = useRef(0);
  showTopRef.current = showTop;
  const showVideoRef = useRef(null);

  // Animated stills can be held still.
  const [frozen, setFrozen] = useState(false);
  // The file that would not decode. A toast says it once and fades; the
  // window then holds a frame with nothing in it, which reads as the
  // application having lost the picture. The stage says so instead, and keeps
  // saying it, and the corpus check can see it.
  const [failed, setFailed] = useState(null);
  const imgRef = useRef(null);
  const freezeRef = useRef(null);
  const mediaRef = useRef(null);

  const menu = useMenu();
  // Copy Text from Picture: the words read on the main process's threads, laid over the picture to select.
  const pictureText = usePictureText({ shell, toast });
  const clearText = pictureText.clear;
  const textKey = pictureText.state?.key;
  useEffect(() => { if (textKey && textKey !== current) clearText(); }, [current, textKey, clearText]);
  const openFileRef = useRef(null);
  const appMenu = useAppMenu({ shell, appKey: 'pictures', onOpen: () => openFileRef.current?.() });

  /* ── the folder ──────────────────────────────────────────────────────── */

  // A listing replaces the last one only when it has arrived: the grid that
  // is there stays there while the next folder is read, rather than
  // emptying to a spinner and filling again.
  const list = useCallback(
    async (dir) => {
      setBusy(true);
      try {
        const rows = await shell.fs.list({ path: dir, filter: VIEWABLE });
        setEntries(rows);
        setFolder(dir);
        setFamily('all');
        // A marked file renamed or moved here since: its marks come with it.
        followMarks(rows);
      } catch (err) {
        toast(err.message, { tone: 'bad' });
      } finally {
        setBusy(false);
      }
    },
    [shell, toast, followMarks]
  );

  // A file written into the folder while it is open (exported from Image,
  // saved by another program, renamed in Explorer) shows when the window
  // is come back to, and on Back to the folder: the folder listed again,
  // quietly, the grid left as it is when nothing changed.
  const folderRef = useRef(null);
  folderRef.current = folder;
  const relist = useCallback(async () => {
    const dir = folderRef.current;
    if (!dir) return;
    const rows = await shell.fs.list({ path: dir, filter: VIEWABLE }).catch(() => null);
    if (!rows || folderRef.current !== dir) return;
    const same = (a, b) => a.length === b.length && a.every((r, i) => r.path === b[i].path && r.size === b[i].size && r.mtime === b[i].mtime);
    setEntries((was) => (same(was, rows) ? was : rows));
    followMarks(rows);
  }, [shell, followMarks]);
  useEffect(() => {
    const onFocus = () => relist();
    const onVisible = () => { if (document.visibilityState === 'visible') relist(); };
    window.addEventListener('focus', onFocus);
    document.addEventListener('visibilitychange', onVisible);
    return () => {
      window.removeEventListener('focus', onFocus);
      document.removeEventListener('visibilitychange', onVisible);
    };
  }, [relist]);

  useEffect(() => {
    const run = async () => {
      if (boot.file) {
        // A folder opens as the folder; a file opens with its folder behind it.
        const stat = await shell.fs.stat({ path: boot.file }).catch(() => null);
        if (stat?.dir) {
          await list(boot.file);
        } else {
          setCurrent(boot.file);
          await list(dirname(boot.file));
        }
      } else {
        const paths = await shell.app.paths();
        await list(paths.pictures);
      }
    };
    run();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Include subfolders: the folders inside searched for the name or the tag, a moment after typing stops.
  useEffect(() => {
    if (!deep || !folder || !query.trim()) { setFound(null); return undefined; }
    let live = true;
    const timer = setTimeout(() => {
      searchTree((dir) => shell.fs.list({ path: dir, filter: VIEWABLE }), folder, { query, marks }).then((rows) => { if (live) { setFound(rows); followMarks(rows); } });
    }, 250);
    return () => { live = false; clearTimeout(timer); };
  }, [deep, folder, query, marks, shell, followMarks]);
  const files = useMemo(() => arrange(deep && found ? found : entries, { query: deep && found ? '' : query, family, sort, marks, rated }), [entries, found, deep, query, family, sort, marks, rated]);
  const folders = useMemo(() => (query.trim() || rated ? [] : foldersOf(entries)), [entries, query, rated]);
  const counts = useMemo(() => countByFamily(entries), [entries]);

  const at = files.findIndex((f) => f.path === current);
  const kind = current ? kindOf(current) : null;
  const isAnimated = kind === 'maybe-animated' && details?.probe?.animated;
  const isMedia = kind === 'video' || kind === 'audio';
  const isStill = Boolean(current) && !isMedia && kind !== 'pdf';
  // A TIFF of several pages (a fax, a scan): the page on the stage.
  const { pages, page, setPage } = usePages(current);
  // What a print of the shown files takes: the pictures among them, not the clips, sounds and PDFs.
  const stills = useMemo(() => files.filter((f) => !['video', 'audio', 'pdf'].includes(kindOf(f.path))), [files]);
  const canPrint = current ? isStill : stills.length > 0;
  // Why Print is grey, said on the button rather than left to be guessed (B13).
  const printWhy = canPrint ? null : current ? (kind === 'pdf' ? t('pictures.pdf-prints-pdf') : t('pictures.video-sound-not')) : t('pictures.no-picture-print');

  /* ── details, read without decoding the whole file ───────────────────── */

  useEffect(() => {
    if (!current) return undefined;
    let alive = true;
    setFrozen(false);
    setFailed(null);
    setDetails(null);
    (async () => {
      try {
        // The header only: the picture itself reaches the screen through the
        // file URL, and its size and EXIF live in the first quarter megabyte.
        //
        // Video and sound need more of it, and sometimes from the other end.
        // An MP4 keeps its duration in the moov atom, which sits at the END
        // of every file a camera or an ordinary encoder writes unless it was
        // asked to move it to the front. A quarter megabyte of the front
        // finds nothing there, and the panel showed no length at all.
        const media = kindOf(current) === 'video' || kindOf(current) === 'audio';
        const want = media ? 4 * 1024 * 1024 : 262144;
        const { bytes: head, stat } = await shell.fs.readHead({ path: current, bytes: want });

        const { probeImage } = await import('@rutba/imaging/probe');
        const { readMetadataFrom, describeExif, orientationOf } = await import('@rutba/imaging/exif');
        const { probeMedia } = await import('@rutba/media/probe');
        let probe = probeImage(head);
        if (!probe && !media) {
          // The formats the suite reads itself (QOI, Netpbm, Targa, PCX, Radiance HDR): their headers.
          const { pictureInfo: headerInfo } = await import('@rutba/imaging/decode');
          try {
            probe = headerInfo(head, current);
          } catch {
            probe = null;
          }
        }
        probe = probe || probeMedia(head);
        if (media && !probe?.duration && stat.size > want) {
          const { bytes: tail } = await shell.fs.readHead({ path: current, bytes: want, offset: stat.size - want });
          probe = probeMedia(tail) || probe;
        }
        // The EXIF and XMP of a JPEG, TIFF, PNG, WebP, HEIC or AVIF: from
        // the header read already, and the few places past it the file
        // points to (a WebP keeps its EXIF after the picture, a TIFF its
        // directory where it likes), never the picture itself.
        const inHead = (offset, length) => head.length >= offset + length;
        const readPart = async (offset, length) => (inHead(offset, length) ? head.subarray(offset, offset + length) : (await shell.fs.readHead({ path: current, bytes: length, offset })).bytes);
        const meta = media
          ? { exif: {}, problem: null, marks: null }
          : await readMetadataFrom(
            readPart,
            stat.size,
            { first: Math.min(head.length, stat.size) || 1 },
          );
        const exif = meta.problem ? { ...meta.exif, problem: meta.problem } : meta.exif;
        if (alive) setDetails({ stat, probe, exif, rows: describeExif(exif), orientation: orientationOf(exif), marks: meta.marks });
      } catch {
        if (alive) setDetails({ stat: null, probe: null, exif: {}, rows: [], orientation: null });
      }
    })();
    return () => {
      alive = false;
    };
  }, [current, shell]);

  /* ── the stage: the picture stays until the next one has decoded ─────── */

  // `shown` is the still whose whole picture is decoded and on the stage. It
  // lags `current` by however long the next file takes to decode, and the
  // stage draws `shown` all that while — so moving through a folder never
  // paints an empty frame between two pictures, which was the flicker.
  const [shown, setShown] = useState(null);
  const [natural, setNatural] = useState(null);
  const [shownPage, setShownPage] = useState(0);
  // The size the details and the status bar give: a TIFF's pages differ in size,
  // so for one of several pages it is the page on the stage, not the file's first.
  const sized = pages > 1 && details?.probe && natural?.w && shown === current && shownPage === page
    ? { ...details.probe, width: natural.w, height: natural.h }
    : details?.probe;
  // What the file host said when a picture it decodes (a TIFF) could not be drawn.
  const [failedWhy, setFailedWhy] = useState(null);
  const held = useRef(new Map()); // path -> Image, the neighbours fetched ahead
  useEffect(() => {
    if (!current || !isStill) {
      setShown(current);
      setShownPage(0);
      setNatural(null);
      return undefined;
    }
    let alive = true;
    const img = (!page && held.current.get(current)) || new Image();
    if (!img.src) img.src = pageUrl(freshUrl(current), page);
    const arrive = () => {
      if (!alive) return;
      setNatural({ w: img.naturalWidth, h: img.naturalHeight });
      setShown(current);
      setShownPage(page);
    };
    const refuse = () => {
      if (!alive) return;
      setFailed(current);
      setShown(current);
      setFailedWhy(null);
      toast(t('pictures.picture-could-not'), { tone: 'bad' });
      servedInfo(current).then((info) => { if (alive && info?.error) setFailedWhy(info.error); });
    };
    img.decode().then(arrive, () => {
      // decode() can refuse a picture Chromium will still paint (one too
      // large for its decode cache); the element's own load says which.
      if (img.naturalWidth > 0) arrive();
      else if (img.complete) refuse();
      else {
        img.onload = arrive;
        img.onerror = refuse;
      }
    });
    return () => {
      alive = false;
    };
  }, [current, isStill, toast, fresh, page]);

  // The next pictures either way are fetched and decoded before they are
  // asked for, so Next is instant even the first time through a folder.
  useEffect(() => {
    if (!current || shown !== current || at < 0) return;
    const keep = new Map();
    for (const i of neighbours(at, files.length, { radius: 2, loop })) {
      const f = files[i];
      if (!f || kindOf(f.path) === 'video' || kindOf(f.path) === 'audio' || kindOf(f.path) === 'pdf') continue;
      let img = held.current.get(f.path);
      if (!img) {
        img = new Image();
        img.decoding = 'async';
        img.src = freshUrl(f.path);
        img.decode().catch(() => {});
      }
      keep.set(f.path, img);
    }
    held.current = keep;
  }, [current, shown, at, files, loop]);

  /* ── navigation ──────────────────────────────────────────────────────── */

  const goTo = useCallback(
    (index) => {
      if (!files.length) return;
      const next = files[((index % files.length) + files.length) % files.length];
      if (next) {
        setCurrent(next.path);
        setZoom(0);
        setSpin(0);
      }
    },
    [files]
  );

  const step = useCallback(
    (delta) => {
      if (!files.length) return;
      if (shuffle && delta > 0) return goTo(Math.floor(Math.random() * files.length));
      const next = at + delta;
      // Without loop, stop at the ends rather than wrapping round.
      if (!loop && (next < 0 || next >= files.length)) {
        setPlaying(false);
        return undefined;
      }
      return goTo(next);
    },
    [files, at, loop, shuffle, goTo]
  );

  const back = useCallback(() => {
    setPlaying(false);
    setCurrent(null);
    setShown(null);
    setDetails(null);
    setZoom(0);
    setSpin(0);
    relist();
  }, [relist]);

  /**
   * The auto-navigator.
   *
   * A video is left to finish rather than cut off mid-sentence: the timer is
   * suspended while one plays, and the clip's own `ended` moves us on.
   */
  useEffect(() => {
    if (!playing || files.length < 2) return undefined;
    if (kind === 'video' || kind === 'audio') return undefined;
    const timer = setTimeout(() => step(1), interval);
    return () => clearTimeout(timer);
  }, [playing, interval, files.length, kind, step, current]);

  /* ── the slideshow ─────────────────────────────────────────────────────
   *
   * A full-window show of the folder in its current sort and filter,
   * cross-fading between pictures and playing a clip through — its own
   * mode, not the folder's Play button above.
   */

  // The chosen interval and the sound toggle, remembered on this machine.
  useEffect(() => {
    let alive = true;
    shell.store.get({ key: SHOW_KEY, fallback: SHOW_DEFAULTS }).then((v) => {
      if (!alive || !v) return;
      setShowSeconds(SHOW_SECONDS.includes(v.seconds) ? v.seconds : SHOW_DEFAULTS.seconds);
      setShowSound(Boolean(v.sound));
    }).catch(() => {});
    return () => { alive = false; };
  }, [shell]);

  const chooseShowSeconds = useCallback((seconds) => {
    setShowSeconds(seconds);
    shell.store.set({ key: SHOW_KEY, value: { seconds, sound: showSound } }).catch(() => {});
  }, [shell, showSound]);

  const toggleShowSound = useCallback(() => {
    setShowSound((sound) => {
      const next = !sound;
      shell.store.set({ key: SHOW_KEY, value: { seconds: showSeconds, sound: next } }).catch(() => {});
      return next;
    });
  }, [shell, showSeconds]);

  // The show fills the window; F11 takes it to the whole screen and back,
  // and the show ending puts the window back as it was.
  const showFull = useRef(false);
  const startShow = useCallback(() => {
    if (!files.length) return;
    setShowAt(at >= 0 ? at : 0);
    setShowPaused(false);
    setShowOpen(true);
    showFull.current = false;
  }, [files.length, at]);

  const toggleShowFull = useCallback(() => {
    showFull.current = !showFull.current;
    shell.win.fullscreen({ on: showFull.current }).catch(() => {});
  }, [shell]);

  const stopShow = useCallback(() => {
    const f = files[showAt];
    setShowOpen(false);
    if (showFull.current) shell.win.fullscreen({ on: false }).catch(() => {});
    showFull.current = false;
    if (f) {
      setCurrent(f.path);
      setZoom(0);
      setSpin(0);
    }
  }, [files, showAt, shell]);

  const showStep = useCallback((delta) => {
    setShowAt((idx) => nextIndex(files.length, idx, delta));
  }, [files.length]);

  const showItem = showOpen ? files[showAt] : null;
  const showKind = showItem ? kindOf(showItem.path) : null;
  const showIsMedia = showKind === 'video' || showKind === 'audio';

  // The next picture is decoded into whichever layer is behind, then that
  // layer is brought to the front — the ordinary stage does the same thing
  // with one layer (`shown`, above); this is the two-layer, cross-fading
  // version of it.
  useEffect(() => {
    if (!showOpen || !showItem || showIsMedia) return undefined;
    let alive = true;
    const url = fileUrl(showItem.path);
    const img = new Image();
    img.decoding = 'async';
    const arrive = () => {
      if (!alive) return;
      const back = showTopRef.current ? 0 : 1;
      setShowLayers((s) => {
        const next = s.slice();
        next[back] = url;
        return next;
      });
      setShowTop(back);
    };
    img.src = url;
    img.decode().then(arrive, arrive);
    return () => { alive = false; };
  }, [showOpen, showItem, showIsMedia]);

  // A picture waits out its chosen interval; a clip is left to play (its
  // own `ended`, on the element below) with this as the cap under it —
  // its own length when that has been read and is short, a minute otherwise.
  useEffect(() => {
    if (!showOpen || showPaused || !showItem) return undefined;
    const seconds = advanceAfter(
      { kind: showKind, duration: showIsMedia ? peekLength(showItem.path) : undefined },
      showSeconds
    );
    const timer = setTimeout(() => showStep(1), seconds * 1000);
    return () => clearTimeout(timer);
  }, [showOpen, showPaused, showItem, showKind, showIsMedia, showSeconds, showStep]);

  // A clip pauses and resumes with the show; a picture has nothing to pause.
  useEffect(() => {
    const v = showVideoRef.current;
    if (!v) return undefined;
    if (showPaused) v.pause();
    else v.play().catch(() => {});
    return undefined;
  }, [showPaused, showItem]);

  useEffect(() => {
    if (!showOpen) return undefined;
    const onKey = (e) => {
      if (e.key === 'Escape') { e.preventDefault(); stopShow(); }
      else if (e.key === ' ') { e.preventDefault(); setShowPaused((p) => !p); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); showStep(-1); }
      else if (e.key === 'ArrowRight') { e.preventDefault(); showStep(1); }
      else if (e.key === 'F11') { e.preventDefault(); toggleShowFull(); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [showOpen, stopShow, showStep, toggleShowFull]);

  /* ── animated stills: hold the frame ─────────────────────────────────── */

  const freeze = useCallback(() => {
    const img = imgRef.current;
    const canvas = freezeRef.current;
    if (!img || !canvas) return;
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    canvas.getContext('2d').drawImage(img, 0, 0);
    setFrozen(true);
  }, []);

  const toggleAnimation = useCallback(() => {
    if (frozen) setFrozen(false);
    else freeze();
  }, [frozen, freeze]);

  /* ── opening ─────────────────────────────────────────────────────────── */

  const openFolder = useCallback(async () => {
    const dirs = await shell.dialog.open({ title: t('pictures.open-a-folder'), directory: true });
    if (dirs[0]) {
      setCurrent(null);
      await list(dirs[0]);
    }
  }, [shell, list]);

  const openFile = useCallback(async () => {
    const file = await pickOpen(shell, 'pictures');
    if (!file) return;
    setCurrent(file);
    await list(dirname(file));
  }, [shell, list]);
  openFileRef.current = openFile;

  const enterFolder = useCallback(
    async (dir) => {
      setCurrent(null);
      setQuery('');
      await list(dir);
    },
    [list]
  );

  useFileDrop(
    useCallback(
      async (dropped) => {
        const first = dropped[0];
        if (!first) return;
        const stat = await shell.fs.stat({ path: first });
        if (stat?.dir) await enterFolder(first);
        else {
          setCurrent(first);
          await list(dirname(first));
        }
      },
      [shell, list, enterFolder]
    )
  );

  // The folder above this one. A drive's root is "C:/", never "C:", which
  // Node reads as that drive's working directory.
  const parent = folder ? dirname(folder).replace(/^([A-Za-z]:)$/, '$1/') : '';
  const hasParent = Boolean(parent) && parent.replace(/\/$/, '') !== String(folder).replace(/[\\/]+$/, '').replace(/\\/g, '/');

  /**
   * Rotate the picture: the file turned a quarter clockwise and saved, as
   * Windows Photos turns it — a JPEG without touching its pixels, by its
   * EXIF orientation, and a PNG turned pixel for pixel, depth and all. Anything else
   * is for Image, which Edit opens.
   */
  const rotateFile = useCallback(async (p) => {
    const ext = String(p).split('.').pop().toLowerCase();
    try {
      let bytes = null;
      if (['jpg', 'jpeg', 'jpe'].includes(ext)) {
        const { readExif, withOrientation, TURN_CLOCKWISE } = await import('@rutba/imaging/exif');
        const read = await shell.fs.read({ path: p });
        bytes = withOrientation(read.bytes, TURN_CLOCKWISE[readExif(read.bytes).orientation] || 6);
        if (!bytes) {
          toast(t('pictures.photo-keeps-turn'), { ms: 5000 });
          return;
        }
      } else if (ext === 'png') {
        const { turnPng } = await import('@rutba/imaging/png');
        bytes = turnPng((await shell.fs.read({ path: p })).bytes);
        if (!bytes) {
          toast(t('pictures.picture-animated-turning'), { ms: 5000 });
          return;
        }
      } else {
        toast(t('pictures.pictures-turns-jpeg'), { ms: 5000 });
        return;
      }
      await shell.fs.write({ path: p, bytes });
      stamps.set(p, Date.now());
      held.current.delete(p);
      arrived.delete(p);
      setSpin(0);
      setFresh((n) => n + 1);
      toast(t('pictures.turned-and-saved'), { tone: 'good', ms: 2000 });
    } catch (err) {
      toast(t('pictures.picture-could-not-turned', { error: err.message || err }), { tone: 'bad' });
    }
  }, [shell, toast]);

  /* ── commands ────────────────────────────────────────────────────────── */

  const commands = useMemo(
    () => ({
      'file.open': { label: t('common.open-2'), icon: 'open', key: 'Mod+O', run: openFile },
      'file.folder': { label: t('pictures.open-folder'), icon: 'folderOpen', run: openFolder },
      'file.print': { label: t('common.print-2'), icon: 'print', key: 'Mod+P', global: true, when: () => canPrint && !showOpen, run: () => setPrinting(true) },
      // Escape, Space and the arrows are the slideshow's own keys while it
      // plays — its own keydown listener handles them; these step aside.
      'nav.back': { label: t('pictures.back-folder'), icon: 'grid', key: 'Escape', when: () => !showOpen, run: () => current && back() },
      'nav.up': { label: t('pictures.up-a-folder'), icon: 'chevronUp', key: 'Backspace', run: () => hasParent && !current && enterFolder(parent) },
      'nav.first': { label: t('common.first'), icon: 'skipBack', key: 'Home', run: () => goTo(0) },
      'nav.prev': { label: t('common.previous'), icon: 'chevronLeft', key: 'arrowleft', when: () => !showOpen, run: () => step(-1) },
      'nav.next': { label: t('common.next'), icon: 'chevronRight', key: 'arrowright', when: () => !showOpen, run: () => step(1) },
      'nav.last': { label: t('pictures.last'), icon: 'skipForward', key: 'End', run: () => goTo(files.length - 1) },
      'nav.pagePrev': { label: t('common.previous-page'), icon: 'chevronUp', key: 'PageUp', when: () => pages > 1 && !showOpen, run: () => setPage((n) => n - 1) },
      'nav.pageNext': { label: t('common.next-page'), icon: 'chevronDown', key: 'PageDown', when: () => pages > 1 && !showOpen, run: () => setPage((n) => n + 1) },
      'nav.play': { label: playing ? t('common.stop') : t('pictures.play'), icon: playing ? 'pause' : 'play', key: ' ', when: () => !showOpen, run: () => setPlaying((p) => !p) },
      'view.slideshow': { label: t('common.slideshow'), icon: 'play', key: 'F5', when: () => Boolean(files.length) && !showOpen, run: startShow },
      'view.fit': { label: t('common.fit-to-window'), icon: 'maximize', key: 'Mod+0', run: () => setZoom(0) },
      'view.actual': { label: t('pictures.actual-size'), icon: 'check', key: 'Mod+1', run: () => setZoom(1) },
      'view.in': { label: t('common.zoom-in-2'), icon: 'zoomIn', key: 'Mod+Plus', run: () => setZoom((z) => Math.min(12, (z || 1) * 1.25)) },
      'view.out': { label: t('common.zoom-out-2'), icon: 'zoomOut', key: 'Mod+-', run: () => setZoom((z) => Math.max(0.05, (z || 1) / 1.25)) },
      'view.rotate': { label: t('pictures.rotate-view'), icon: 'rotate', key: 'r', run: () => setSpin((s) => (s + 1) % 4) },
      // The file itself turned and saved, as Windows Photos turns it.
      'file.rotate': { label: t('pictures.rotate-the-picture'), icon: 'rotate', key: 'Mod+R', when: () => Boolean(current) && isStill && !showOpen, run: () => current && rotateFile(current) },
      // Rate the picture on the stage: 1 to 5 stars, 0 to clear, as Windows Photos and Lightroom take them.
      ...Object.fromEntries([0, 1, 2, 3, 4, 5].map((n) => [`file.rate${n}`, { label: n ? t('pictures.rate-stars', { stars: '★'.repeat(n) }) : t('pictures.clear-the-rating'), icon: 'star', key: String(n), when: () => Boolean(current) && !showOpen, run: () => current && rate(current, n) }])),
      'view.details': { label: t('pictures.details-panel'), icon: 'info', run: () => setView({ details: !showDetails }) },
      'view.grid': { label: t('pictures.folder-grid-beside'), icon: 'grid', run: () => setView({ grid: !showGrid }) },
      'view.filmstrip': { label: t('pictures.filmstrip'), icon: 'list', run: () => setView({ filmstrip: !filmstrip }) },
      'view.fullscreen': { label: t('common.full-screen-2'), icon: 'maximize', key: 'F11', run: () => shell.win.fullscreen({}) },
      'media.animation': { label: frozen ? t('pictures.resume') : t('pictures.hold-this'), icon: frozen ? 'play' : 'pause', run: toggleAnimation },
      // These take the file they act on: the picture on show unless a
      // tile's own menu names the tile right-clicked.
      // A page of a TIFF opens in Image as that page.
      'file.edit': { label: t('pictures.edit-this'), icon: 'wand', run: (p = current) => p && shell.win.create({ app: 'image', file: p, ...(p === current && page ? { query: { page: String(page) } } : {}) }) },
      // Pictures plays a clip itself: Video is where it is edited, so it opens in the editor.
      'file.video': { label: t('common.open-in-video'), icon: 'video', run: (p = current) => p && shell.win.create({ app: 'video', file: p, query: { edit: 1 } }) },
      // A PDF met among the pictures opens in the PDF app, to work on its pages.
      'file.pdf': { label: t('pictures.open-in-pdf'), icon: 'pdf', run: (p = current) => p && shell.win.create({ app: 'pdf', file: p }) },
      'file.reveal': { label: t('common.show-in-folder'), icon: 'folderOpen', run: (p = current) => p && shell.shell.showInFolder({ path: p }) },
      'file.text': { label: t('common.copy-text-picture'), icon: 'scanText', when: () => isStill && !showOpen, run: () => current && pictureText.read(page ? `${current}#${page}` : current, async () => pixelsOf(await loadPicture(pageUrl(fileUrl(current), page)))) },
      'file.textLanguages': { label: t('common.text-languages'), icon: 'globe', run: () => pictureText.setAsking(true) },
      // The picture itself. Words selected over it (the text read from it) are
      // what Copy takes while there are any; a tile's own menu names its file.
      'file.copy': {
        label: t('common.copy'),
        icon: 'copy',
        key: 'Mod+C',
        when: () => !showOpen && (isStill || Boolean(window.getSelection()?.toString())),
        run: (p) => {
          if (!p && window.getSelection()?.toString()) {
            document.execCommand('copy');
            return;
          }
          const file = p || current;
          if (!file || !isPicture(file)) return;
          const url = pageUrl(freshUrl(file), file === current ? page : 0);
          copyAndSay(toast, async () => shell.clipboard.writeImage({ bytes: await pngOf(url) }), t('mail.picture-copied'), { tone: 'good', ms: 2500 });
        },
      },
      'file.copyPath': {
        label: t('pictures.copy-the-path'),
        icon: 'link',
        run: (p = current) => p && copyAndSay(toast, () => shell.clipboard.writeText({ text: p }), t('pictures.path-copied'), {}),
      },
      'file.trash': {
        label: t('pictures.move-to-trash'),
        icon: 'trash',
        key: 'Delete',
        run: async (p = current) => {
          if (!p) return;
          await shell.fs.remove({ path: p });
          toast(t('pictures.moved-trash'), { tone: 'good' });
          const dir = folder;
          // The next file takes the place of the one on show, so a folder
          // can be weeded without going back to the grid for each one. A
          // tile trashed beside it leaves the picture on show where it is.
          if (p === current) {
            const next = files[at + 1] || files[at - 1] || null;
            setCurrent(next ? next.path : null);
          }
          held.current.delete(p);
          list(dir);
        },
      },
    }),
    [openFile, openFolder, step, goTo, back, enterFolder, parent, hasParent, files, at, playing, frozen, toggleAnimation, current, folder, list, shell, toast, setView, showDetails, showGrid, filmstrip, showOpen, startShow, rate, rotateFile, isStill, pictureText, pages, page, setPage, canPrint]
  );

  useCommands(commands, [files, at, current, folder, playing, frozen]);
  // The application menu's Zoom In, Zoom Out and Actual Size, whose Ctrl+0
  // is Fit here as the key is. A wheel the stage did not take (over the
  // grid) zooms nothing.
  useShellCommands(shell, (command, args) => {
    if (args?.wheel) return;
    if (command === 'view.zoomIn') commands['view.in'].run();
    else if (command === 'view.zoomOut') commands['view.out'].run();
    else if (command === 'view.zoomReset') commands['view.fit'].run();
  });

  const rotation = spin * 90;
  const openAt = useCallback((f) => goTo(files.indexOf(f)), [goTo, files]);
  // A tile's menu acts on the tile right-clicked, not the picture on show,
  // and works with nothing on show. A clip opens in Video and a PDF in the
  // PDF app, as their own buttons do.
  const tileMenu = useCallback((e, file) => {
    if (!file) return;
    const k = kindOf(file.path);
    const open = k === 'video' || k === 'audio' ? 'file.video' : k === 'pdf' ? 'file.pdf' : 'file.edit';
    const ids = [open, 'file.reveal', ...(isPicture(file.path) ? ['file.copy'] : []), 'file.copyPath', '-', 'file.trash'];
    menu.open(e, menuItems(commands, ids).map((item, i) => (item === '-' ? item : { ...item, disabled: false, run: () => commands[ids[i]].run(file.path) })));
  }, [menu, commands]);

  const tools = (
    <Tools
      query={query}
      onQuery={setQuery}
      family={family}
      onFamily={setFamily}
      counts={counts}
      sort={sort}
      onSort={(s) => setView({ sort: s })}
      tileSize={tileSize}
      onTileSize={(s) => setView({ tileSize: s })}
      stacked={Boolean(current)}
      rated={rated}
      onRated={setRated}
      deep={deep}
      onDeep={setDeep}
      searching={Boolean(deep && query.trim() && found === null)}
    />
  );

  if (showOpen) {
    return (
      <div className="pv-show" onClick={stopShow}>
        {!showIsMedia ? (
          <>
            <img className={`pv-show-layer${showTop === 0 ? ' on' : ''}`} src={showLayers[0] || undefined} alt="" draggable={false} />
            <img className={`pv-show-layer${showTop === 1 ? ' on' : ''}`} src={showLayers[1] || undefined} alt="" draggable={false} />
          </>
        ) : showItem ? (
          <video
            ref={showVideoRef}
            key={showItem.path}
            className="pv-show-media"
            src={fileUrl(showItem.path)}
            autoPlay
            muted={!showSound}
            onEnded={() => showStep(1)}
          />
        ) : null}
        {showPaused ? <span className="pv-show-chip">{t('common.paused')}</span> : null}
        <span className="pv-show-hint" data-role="show-hint">{t('pictures.f11-full-screen')}</span>
        <style>{CSS}</style>
      </div>
    );
  }

  return (
    <AppFrame
      app={app}
      shell={shell}
      title={current ? basename(current) : folder ? basename(folder) : t('common.pictures')}
      menu={appMenu}
      ribbon={
        <Ribbon
          tabs={[
            { id: 'home', label: t('common.home') },
            { id: 'navigate', label: t('pictures.navigate') },
            { id: 'view', label: t('common.view') },
          ]}
          active={tab}
          onTab={setTab}
          collapsed={Boolean(current) && ribbonCollapsed}
          onCollapse={collapseRibbon}
          quick={
            <>
              {current ? <Button icon="grid" title={t('pictures.back-folder-esc')} onClick={back} /> : null}
              <Button icon="chevronLeft" title={t('common.previous')} onClick={() => step(-1)} disabled={!files.length} />
              <Button icon={playing ? 'pause' : 'play'} title={playing ? t('common.stop') : t('pictures.play')} onClick={() => setPlaying((p) => !p)} disabled={files.length < 2} />
              <Button icon="chevronRight" title={t('common.next')} onClick={() => step(1)} disabled={!files.length} />
            </>
          }
        >
          {tab === 'home' ? (
            <>
              <Group label={t('common.files')}>
                <Button tall icon="open" label={t('common.file')} onClick={openFile} />
                <Button tall icon="folderOpen" label={t('common.folder')} onClick={openFolder} />
                <Button tall icon="chevronUp" label={t('common.up')} disabled={!hasParent} onClick={() => enterFolder(parent)} />
                <Button tall icon="print" label={t('common.print')} title={printWhy || t('pictures.print-picture-every')} disabled={!canPrint} data-role="ribbon-print" onClick={() => setPrinting(true)} />
              </Group>
              <Group label={t('pictures.this-file')}>
                {kind === 'pdf' ? (
                  <Button tall icon="pdf" label={t('pictures.in-pdf')} title={t('pictures.pdf-open-pdf')} data-role="ribbon-open-in-pdf" onClick={() => commands['file.pdf'].run()} />
                ) : (
                  <Button tall icon="wand" label={t('common.edit')} disabled={!current || isMedia} onClick={() => commands['file.edit'].run()} />
                )}
                <Button tall icon="video" label={t('pictures.in-video')} disabled={!current || !isMedia} onClick={() => commands['file.video'].run()} />
                <Button tall icon="folderOpen" label={t('pictures.reveal')} disabled={!current} onClick={() => commands['file.reveal'].run()} />
                <Button tall icon="trash" label={t('pictures.move-to-trash')} disabled={!current} onClick={() => commands['file.trash'].run()} />
              </Group>
              <Group label={t('pictures.batch')}>
                <Button tall icon="mkResize" label={t('pictures.batch-edit')} title={t('pictures.batch-edit-resize')} disabled={!files.some((f) => !f.dir && canBatch(f.path))} onClick={() => setBatching(true)} />
              </Group>
              <Group label={t('common.clipboard')}>
                <Button icon="copy" label={t('common.copy')} disabled={!isStill} onClick={() => commands['file.copy'].run()} />
                <Button icon="link" label={t('pictures.copy-path')} disabled={!current} onClick={() => commands['file.copyPath'].run()} />
              </Group>
              <Group label={t('common.text')}>
                <Button tall icon="scanText" label={t('common.copy-text')} title={t('common.copy-text-words')} disabled={!isStill || pictureText.busy} onClick={() => commands['file.text'].run()} data-role="copy-text" />
                <Button icon="globe" label={t('common.languages')} title={t('common.languages-languages-copy')} onClick={() => pictureText.setAsking(true)} data-role="text-languages" />
              </Group>
            </>
          ) : tab === 'navigate' ? (
            <>
              <Group label={t('common.move')}>
                <Button tall icon="skipBack" label={t('common.first')} disabled={!files.length} onClick={() => goTo(0)} />
                <Button tall icon="chevronLeft" label={t('common.previous')} disabled={!files.length} onClick={() => step(-1)} />
                <Button tall icon="chevronRight" label={t('common.next')} disabled={!files.length} onClick={() => step(1)} />
                <Button tall icon="skipForward" label={t('pictures.last')} disabled={!files.length} onClick={() => goTo(files.length - 1)} />
                <Button tall icon="grid" label={t('common.folder')} disabled={!current} onClick={back} />
              </Group>
              <Group label={t('common.automatic')}>
                <Button
                  tall
                  icon={playing ? 'pause' : 'play'}
                  label={playing ? t('common.stop') : t('common.play')}
                  disabled={files.length < 2}
                  onClick={() => setPlaying((p) => !p)}
                />
                <Select value={interval} onChange={(e) => setIntervalMs(Number(e.target.value))} style={{ width: 74 }} title={t('pictures.how-long-each')}>
                  {INTERVALS.map((i) => (
                    <option key={i.value} value={i.value}>{i.label}</option>
                  ))}
                </Select>
                <Button icon="refresh" label={t('pictures.loop')} pressed={loop} onClick={() => setLoop((l) => !l)} />
                <Button icon="sort" label={t('pictures.shuffle')} pressed={shuffle} onClick={() => setShuffle((s) => !s)} />
              </Group>
              <Group label={t('common.animation')}>
                <Button
                  tall
                  icon={frozen ? 'play' : 'pause'}
                  label={frozen ? t('common.resume') : t('pictures.hold-frame')}
                  disabled={!isAnimated}
                  onClick={toggleAnimation}
                />
              </Group>
            </>
          ) : (
            <>
              <Group label={t('common.zoom')}>
                <Button icon="zoomOut" label={t('common.out')} onClick={() => commands['view.out'].run()} />
                <Button icon="zoomIn" label={t('common.in')} onClick={() => commands['view.in'].run()} />
                <Button icon="maximize" label={t('common.fit')} pressed={zoom === 0} onClick={() => setZoom(0)} />
                <Button icon="check" label="100%" pressed={zoom === 1} onClick={() => setZoom(1)} />
              </Group>
              <Group label={t('common.slideshow')}>
                <Button tall icon="play" label={t('common.slideshow')} disabled={!files.length} onClick={startShow} />
                <Select
                  data-role="show-seconds"
                  value={showSeconds}
                  onChange={(e) => chooseShowSeconds(Number(e.target.value))}
                  style={{ width: 60 }}
                  title={t('pictures.how-long-each')}
                >
                  {SHOW_SECONDS.map((s) => (
                    <option key={s} value={s}>{t('pictures.seconds-s', { seconds: s })}</option>
                  ))}
                </Select>
                <Button icon="volume" label={t('common.sound')} pressed={showSound} title={t('pictures.play-clips-sound')} onClick={toggleShowSound} />
              </Group>
              <Group label={t('common.orientation')}>
                <Button tall icon="rotate" label={t('common.rotate')} onClick={() => setSpin((s) => (s + 1) % 4)} />
              </Group>
              <Group label={t('pictures.tiles')}>
                {TILE_SIZES.map((s) => (
                  <Button key={s.id} label={s.label} pressed={tileSize === s.id} onClick={() => setView({ tileSize: s.id })} />
                ))}
              </Group>
              <Group label={t('common.panels')}>
                <Button icon="info" label={t('common.details')} pressed={showDetails} onClick={() => setView({ details: !showDetails })} />
                <Button icon="grid" label={t('pictures.grid')} pressed={showGrid} title={t('pictures.folders-grid-beside')} onClick={() => setView({ grid: !showGrid })} />
                <Button icon="list" label={t('pictures.filmstrip')} pressed={filmstrip} onClick={() => setView({ filmstrip: !filmstrip })} />
                <Separator />
                <Button icon="maximize" label={t('common.full-screen-2')} onClick={() => shell.win.fullscreen({})} />
              </Group>
            </>
          )}
        </Ribbon>
      }
      status={
        <>
          <span>{folder || ''}</span>
          <Spacer />
          {current && details?.probe?.duration ? <Chip>{timecode(details.probe.duration)}</Chip> : null}
          {current && sized?.width ? (
            <>
              <Chip>{sized.width} × {sized.height}</Chip>
              <Chip>{t('pictures.value-mp', { value: megapixels(sized.width, sized.height) })}</Chip>
              <Chip>{aspectName(sized.width, sized.height)}</Chip>
            </>
          ) : null}
          {isAnimated ? <Chip title={t('pictures.picture-animated')}>{t('pictures.animated')}</Chip> : null}
          {current ? zoom ? <Chip>{Math.round(zoom * 100)}%</Chip> : <Chip>{t('common.fit')}</Chip> : null}
          {current && details?.stat ? <Chip>{formatBytes(details.stat.size)}</Chip> : null}
          <Chip>{current && files.length ? t('pictures.index-of-total', { index: at + 1, total: files.length }) : files.length ? (folders.length ? t('pictures.files-folders', { files: tn(files.length, 'pictures.count-file'), folders: tn(folders.length, 'common.count-folder') }) : tn(files.length, 'pictures.count-file')) : folders.length ? tn(folders.length, 'common.count-folder') : t('pictures.nothing-here')}</Chip>
        </>
      }
    >
      {current && showGrid ? (
        <Panel width={276} resizable>
          <div className="pv-library">
            {tools}
            <Grid files={files} folders={[]} current={current} tileSize={tileSize} busy={busy} onOpen={openAt} onMenu={tileMenu} shell={shell} marks={marks} />
          </div>
        </Panel>
      ) : null}

      <Content>
        {!current ? (
          /* The folder, with the whole window. */
          <div className="pv-browse">
            <div className="pv-browse-head">
              <Button icon="chevronUp" title={t('pictures.folder-backspace')} disabled={!hasParent} onClick={() => enterFolder(parent)} />
              <span className="pv-browse-name" title={folder || ''}>{folder ? basename(folder) || folder : t('common.pictures')}</span>
              {tools}
            </div>
            {!files.length && !folders.length && !busy ? (
              <Empty icon="pictures" title={entries.length ? t('common.nothing-matches') : t('pictures.nothing-here-yet')}>
                {entries.length
                  ? t('pictures.no-file-folder')
                  : t('pictures.open-folder-drop')}
              </Empty>
            ) : (
              <Grid files={files} folders={folders} current={null} tileSize={tileSize} browse busy={busy} onOpen={openAt} onFolder={enterFolder} onMenu={tileMenu} shell={shell} marks={marks} />
            )}
          </div>
        ) : (
          <Stage
            current={current}
            shown={shown}
            src={shown ? pageUrl(freshUrl(shown), shownPage) : null}
            failedWhy={failedWhy}
            kind={kind}
            failed={failed}
            playing={playing}
            zoom={zoom}
            setZoom={setZoom}
            rotation={rotation}
            natural={natural}
            frozen={frozen}
            imgRef={imgRef}
            freezeRef={freezeRef}
            mediaRef={mediaRef}
            onEnded={() => playing && step(1)}
            onMediaError={() => { setFailed(current); toast(t('pictures.file-could-not'), { tone: 'bad' }); }}
            onMenu={(e) => menu.open(e, menuItems(commands, ['nav.prev', 'nav.next', 'nav.back', '-', 'view.fit', 'view.actual', 'view.rotate', 'file.rotate', '-', 'file.text', 'file.edit', 'file.reveal', '-', 'file.copy', 'file.copyPath', '-', 'file.trash']))}
            text={pictureText}
          />
        )}

        {current && isStill && pages > 1 && failed !== current ? <PageStrip path={current} pages={pages} page={page} setPage={setPage} /> : null}

        {/* The navigator: where you are, and every way to move. */}
        {current && files.length ? (
          <div className="pv-nav">
            <Button icon="grid" title={t('pictures.back-folder-esc')} onClick={back} />
            <Separator />
            <Button icon="skipBack" title={t('common.first')} onClick={() => goTo(0)} />
            <Button icon="chevronLeft" title={t('common.previous')} onClick={() => step(-1)} />
            <Button
              icon={playing ? 'pause' : 'play'}
              primary={playing}
              title={playing ? t('common.stop') : t('pictures.play')}
              disabled={files.length < 2}
              onClick={() => setPlaying((p) => !p)}
            />
            <Button icon="chevronRight" title={t('common.next')} onClick={() => step(1)} />
            <Button icon="skipForward" title={t('pictures.last')} onClick={() => goTo(files.length - 1)} />

            <input
              className="pv-scrub"
              type="range"
              min={0}
              max={Math.max(0, files.length - 1)}
              value={Math.max(0, at)}
              onChange={(e) => goTo(Number(e.target.value))}
              title={t('pictures.scrub-through-folder')}
            />
            <span className="pv-counter">{files.length ? `${at + 1} / ${files.length}` : '—'}</span>

            <Separator />
            {isAnimated ? (
              <Button icon={frozen ? 'play' : 'pause'} title={frozen ? t('pictures.resume') : t('pictures.hold-this')} onClick={toggleAnimation} />
            ) : null}
            <Button icon="rotate" title={t('pictures.rotate-the-view')} onClick={() => setSpin((s) => (s + 1) % 4)} />
            {isStill ? <Button icon="save" className="pv-rotate-file" title={t('pictures.rotate-picture-turned')} onClick={() => current && rotateFile(current)} /> : null}
            <Button icon="zoomOut" title={t('common.zoom-out-2')} onClick={() => commands['view.out'].run()} />
            <Button icon="zoomIn" title={t('common.zoom-in-2')} onClick={() => commands['view.in'].run()} />
            <Button icon="maximize" title={t('common.fit-to-window')} pressed={zoom === 0} onClick={() => setZoom(0)} />
            {isStill ? (
              <>
                <Separator />
                <Button icon="scanText" label={t('common.copy-text')} title={t('common.copy-text-words')} disabled={pictureText.busy} data-role="copy-text" onClick={() => commands['file.text'].run()} />
                <Button icon="globe" title={t('common.languages-languages-copy')} data-role="text-languages" onClick={() => pictureText.setAsking(true)} />
              </>
            ) : null}
            {kind === 'pdf' ? (
              <>
                <Separator />
                <Button icon="pdf" label={t('pictures.open-in-pdf')} title={t('pictures.open-pdf-pdf')} data-role="open-in-pdf" onClick={() => commands['file.pdf'].run()} />
              </>
            ) : null}
          </div>
        ) : null}

        {current && filmstrip && files.length ? <Strip files={files} at={at} onGo={goTo} shell={shell} /> : null}
      </Content>

      {current && showDetails ? (
        <Panel right width={230} title={t('common.details')} resizable>
          <div className="pv-details">
            <div className="pv-detail-name">{basename(current)}</div>
            <div className="pv-stars" role="group" aria-label={t('pictures.rating')}>
              {[1, 2, 3, 4, 5].map((n) => (
                <button key={n} type="button" className={`pv-star${(marks[current]?.rating || 0) >= n ? ' on' : ''}`} data-star={n} data-tip={tn(n, 'pictures.count-star-key', { key: n })} onClick={() => rate(current, (marks[current]?.rating || 0) === n ? 0 : n)}>★</button>
              ))}
            </div>
            <Tags tags={marks[current]?.tags || []} onChange={(tags) => tag(current, tags)} />
            <FileMarks
              marks={details?.marks}
              own={marks[current] || {}}
              onUse={(next) => {
                if (next.rating !== (marks[current]?.rating || 0)) rate(current, next.rating);
                if (next.tags.length !== (marks[current]?.tags || []).length) tag(current, next.tags);
              }}
            />
            {details ? (
              <dl>
                {details.probe?.format ? (
                  <>
                    <dt>{t('common.format')}</dt>
                    <dd>{String(details.probe.format).toUpperCase()}{details.probe.animated ? ` · ${t('pictures.animated-2')}` : ''}</dd>
                  </>
                ) : null}
                {sized?.width ? (
                  <>
                    <dt>{t('pictures.dimensions')}</dt>
                    <dd>{sized.width} × {sized.height}{pages > 1 ? ` · ${t('pictures.page-n', { n: page + 1 })}` : ''}</dd>
                  </>
                ) : null}
                {details.probe?.duration ? (
                  <>
                    <dt>{t('common.duration')}</dt>
                    <dd>{timecode(details.probe.duration)}</dd>
                  </>
                ) : null}
                <dt>{t('common.size')}</dt>
                <dd>{formatBytes(details.stat?.size || 0)}</dd>
                <dt>{t('pictures.modified')}</dt>
                <dd>{formatWhen(details.stat?.mtime, { long: true })}</dd>
                {details.rows.map((r) => (
                  <React.Fragment key={r.label}>
                    <dt>{t(r.label)}</dt>
                    <dd>{r.value}</dd>
                  </React.Fragment>
                ))}
              </dl>
            ) : (
              <div className="pv-detail-wait">{t('common.reading-the-file')}</div>
            )}
            {!isMedia && kind !== 'pdf' ? <Button icon="wand" label={t('pictures.edit-this')} onClick={() => commands['file.edit'].run()} /> : null}
            {kind === 'pdf' ? <Button icon="pdf" label={t('pictures.open-in-pdf')} onClick={() => commands['file.pdf'].run()} /> : null}
          </div>
        </Panel>
      ) : null}

      {menu.node}
      {batching ? (
        <BatchDialog shell={shell} files={files} folder={folder} onClose={() => setBatching(false)} onDone={() => folder && list(folder)} />
      ) : null}
      {pictureText.asking ? <OcrLanguagesDialog onClose={() => pictureText.setAsking(false)} /> : null}
      {printing ? (
        <PrintDialog
          shell={shell}
          job={{
            name: current && isStill ? basename(current) : basename(folder || '') || t('common.pictures'),
            // One picture fills its sheet; a folder starts as a contact sheet, six to a page with their names.
            defaults: current && isStill ? { what: 'one', perPage: 1, captions: false } : { what: 'all', perPage: 6, captions: true },
            // One picture alone on its sheet goes the way it is shaped, unless a person chooses; a sheet of several stays upright.
            orientation: (options) => (options.what === 'one' && current && isStill && pages <= 1 && Number(options.perPage) === 1 ? wayOfShape(sized?.width, sized?.height) : 'portrait'),
            html: (options) => {
              const one = options.what === 'one' && current && isStill;
              // One picture whose pixels are known is printed no larger than its own size (print-page.js).
              const own = one && pages <= 1 && sized?.width && sized?.height ? { width: sized.width, height: sized.height } : {};
              const pictures = one
                ? filePictures({ url: freshUrl(current), name: basename(current), pages, pageUrl }).map((p) => ({ ...p, ...own }))
                : stills.map((f) => ({ url: freshUrl(f.path), name: basename(f.path) }));
              return picturesPrintHtml({ pictures, perPage: options.perPage, captions: options.captions, title: one ? basename(current) : basename(folder || ''), options, ...pageWords() });
            },
            choices: ({ options, set }) => (
              <>
                <div style={{ display: 'flex', gap: 12 }}>
                  <Field label={t('common.print')}>
                    <Select value={options.what === 'one' && current && isStill ? 'one' : 'all'} onChange={(e) => set({ what: e.target.value })} style={{ width: 230 }}>
                      {current && isStill ? <option value="one">{pages > 1 ? t('pictures.picture-all-count', { count: pages }) : t('pictures.this-picture')}</option> : null}
                      <option value="all">{t('pictures.every-picture-shown', { count: stills.length })}</option>
                    </Select>
                  </Field>
                  <Field label={t('pictures.pictures-sheet')}>
                    <Select value={options.perPage} onChange={(e) => set({ perPage: Number(e.target.value) })} style={{ width: 100 }}>
                      {[1, 2, 4, 6, 9].map((n) => <option key={n} value={n}>{n}</option>)}
                    </Select>
                  </Field>
                </div>
                <label><input type="checkbox" checked={Boolean(options.captions)} onChange={(e) => set({ captions: e.target.checked })} /> {t('pictures.file-names-beneath')}</label>
              </>
            ),
          }}
          onClose={() => setPrinting(false)}
        />
      ) : null}
      <style>{CSS + OCR_CSS + FILE_MARKS_CSS + PAGES_CSS}</style>
    </AppFrame>
  );
}

/* ── tags, kept on this computer ───────────────────────────────────────── */

function Tags({ tags, onChange }) {
  const [draft, setDraft] = useState('');
  const add = () => { const t = draft.trim(); if (t) onChange([...tags, t]); setDraft(''); };
  return (
    <div className="pv-tags">
      {tags.map((name) => (
        <span key={name} className="pv-tag" data-tag={name}>{name}<button type="button" aria-label={t('pictures.remove-tag', { tag: name })} onClick={() => onChange(tags.filter((x) => x !== name))}>×</button></span>
      ))}
      <input className="rw-input pv-tag-input" value={draft} placeholder={t('pictures.add-a-tag')}onChange={(e) => setDraft(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); add(); } e.stopPropagation(); }} onBlur={add} />
    </div>
  );
}

/* ── the tools: filter, kind, order, tile size ───────────────────────────── */

function Tools({ query, onQuery, family, onFamily, counts, sort, onSort, tileSize, onTileSize, stacked, rated = 0, onRated, deep = false, onDeep, searching = false }) {
  return (
    <div className={`pv-tools${stacked ? ' stacked' : ''}`}>
      <Search value={query} onChange={onQuery} placeholder={deep ? t('pictures.search-folders-inside') : t('pictures.filter-name-tag')} style={{ minWidth: 0 }} />
      <button type="button" className="pv-deep" aria-pressed={deep} data-tip={t('pictures.include-subfolders')} onClick={() => onDeep?.(!deep)}>{searching ? t('pictures.searching') : t('pictures.subfolders')}</button>
      <Select data-role="rated" value={rated} onChange={(e) => onRated?.(Number(e.target.value))} style={{ padding: '3px 8px', fontSize: 11.5 }} title={t('pictures.only-pictures-rated')} aria-label={t('pictures.rating')}>
        {RATED.map(([n, label]) => <option key={n} value={n}>{label}</option>)}
      </Select>
      {/* A folder of folders only has no kinds to choose between, and no "All 0". */}
      <div className="pv-kinds" role="group" aria-label={t('common.kind')} hidden={!counts.all}>
        {FAMILIES.filter((f) => f.id === 'all' || counts[f.id] > 0).map((f) => (
          <button
            key={f.id}
            type="button"
            className="pv-kind"
            data-family={f.id}
            aria-pressed={family === f.id}
            onClick={() => onFamily(f.id)}
          >
            {f.label}
            <span className="pv-kind-n">{counts[f.id] ?? 0}</span>
          </button>
        ))}
      </div>
      <div className="pv-order">
        <Select data-role="sort" value={sort} onChange={(e) => onSort(e.target.value)} style={{ padding: '3px 8px', fontSize: 11.5 }} title={t('pictures.order-folder')} aria-label={t('common.sort-by')}>
          {SORTS.map((s) => (
            <option key={s.id} value={s.id}>{s.label}</option>
          ))}
        </Select>
        <span className="pv-sizes" role="group" aria-label={t('pictures.tile-size')}>
          {TILE_SIZES.map((s) => (
            <button key={s.id} type="button" className="pv-size" data-size={s.id} aria-pressed={tileSize === s.id} data-tip={TILE_TIPS[s.id] ?? `${s.label} tiles`} onClick={() => onTileSize(s.id)}>
              <i />
            </button>
          ))}
        </span>
      </div>
    </div>
  );
}

/* ── the grid: only the rows in view are drawn ───────────────────────────── */

/** A scroller's size and position, kept as state so the window can be computed. */
function useScrollBox(ref) {
  const [box, setBox] = useState({ width: 0, height: 0, scrollTop: 0, scrollLeft: 0 });
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return undefined;
    const measure = () => setBox((b) => {
      const next = { width: el.clientWidth, height: el.clientHeight, scrollTop: el.scrollTop, scrollLeft: el.scrollLeft };
      return b.width === next.width && b.height === next.height && b.scrollTop === next.scrollTop && b.scrollLeft === next.scrollLeft ? b : next;
    });
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    let raf = 0;
    const onScroll = () => {
      if (raf) return;
      raf = requestAnimationFrame(() => {
        raf = 0;
        measure();
      });
    };
    el.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      ro.disconnect();
      el.removeEventListener('scroll', onScroll);
      if (raf) cancelAnimationFrame(raf);
    };
  }, [ref]);
  return box;
}

/** A folder tile's count of what is in it, read when the tile is drawn. */
function FolderCount({ shell, path }) {
  const n = useFolderCount(shell, path, VIEWABLE);
  return n === null ? null : <span className="pv-folder-count" data-count={n}>{n === 0 ? t('pictures.empty') : tn(n, 'pictures.count-item')}</span>;
}

function Grid({ files, folders, current, tileSize, browse = false, busy, onOpen, onFolder, onMenu, shell, marks = null }) {
  const ref = useRef(null);
  const box = useScrollBox(ref);
  const padding = browse ? 12 : 8;
  const want = TILE_SIZES.find((s) => s.id === tileSize) || TILE_SIZES[1];
  const { columns, tile } = fitColumns({ width: box.width || 300, tile: browse ? want.browsePx : want.px, gap: GAP, padding });
  const count = folders.length + files.length;
  const w = gridWindow({ count, width: box.width || 300, tile, gap: GAP, scrollTop: box.scrollTop, height: box.height, overscan: 2, padding, columns });

  // The open file's tile is kept in view as the selection moves — brought to
  // the nearest edge, never re-centred, so a click on a visible tile does
  // not shift the grid under the pointer.
  const at = current ? files.findIndex((f) => f.path === current) : -1;
  useEffect(() => {
    const el = ref.current;
    if (!el || at < 0) return;
    const row = Math.floor((folders.length + at) / columns);
    const top = padding + row * w.rowHeight;
    const bottom = top + tile;
    if (top < el.scrollTop) el.scrollTo({ top: top - padding, behavior: 'smooth' });
    else if (bottom > el.scrollTop + el.clientHeight) el.scrollTo({ top: bottom - el.clientHeight + padding, behavior: 'smooth' });
  }, [at, columns, w.rowHeight, tile, padding, folders.length]);

  const items = [];
  for (let i = w.first; i < w.last; i++) {
    if (i < folders.length) {
      const d = folders[i];
      items.push(
        <button key={d.path} type="button" className="pv-tile folder" data-kind="folder" style={{ width: tile, height: tile }} title={d.name} onClick={() => onFolder?.(d.path)}>
          <span className="pv-tile-icon"><Icon name="folder" size={Math.max(22, Math.round(tile * 0.28))} /></span>
          <FolderCount shell={shell} path={d.path} />
          <span className="pv-tile-name">{d.name}</span>
        </button>
      );
    } else {
      const f = files[i - folders.length];
      items.push(<Tile key={f.path} file={f} active={f.path === current} size={tile} rating={marks?.[f.path]?.rating || 0} onOpen={() => onOpen(f)} onMenu={onMenu} shell={shell} />);
    }
  }

  return (
    <div className={`pv-grid-scroll${browse ? ' browse' : ''}`} ref={ref} data-drawn={items.length} data-count={count}>
      {busy ? <div className="pv-busy" /> : null}
      <div style={{ height: w.top }} />
      <div className="pv-grid" style={{ gridTemplateColumns: `repeat(${columns}, ${tile}px)`, gap: GAP, padding: `0 ${padding}px` }}>
        {items}
      </div>
      <div style={{ height: w.bottom + padding }} />
    </div>
  );
}

/**
 * When this window last changed a picture's file (Rotate the picture), by
 * path: its picture and its tile are asked for again under a new address,
 * since the old one is cached.
 */
const stamps = new Map();
const freshUrl = (p) => fileUrl(p) + (stamps.has(p) ? `?v=${stamps.get(p)}` : '');
const freshThumb = (p) => thumbUrl(p) + (stamps.has(p) ? `&v=${stamps.get(p)}` : '');

/** Whether there is a picture in the file to copy: not a clip, a sound or a PDF. */
const isPicture = (p) => !['video', 'audio', 'pdf'].includes(kindOf(p));

/** The picture at `url` as a PNG, at its own size and upright, for the clipboard. */
async function pngOf(url) {
  const img = await loadPicture(url);
  const canvas = document.createElement('canvas');
  canvas.width = img.naturalWidth || 1024;
  canvas.height = img.naturalHeight || 1024;
  canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
  const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
  return new Uint8Array(await blob.arrayBuffer());
}

/**
 * The source that arrived for each path in this window — the platform's
 * thumbnail, or the frame the window drew — so a tile drawn again starts
 * from what worked, without a fade and without asking the platform again.
 */
const arrived = new Map();
const ICON = { video: 'video', audio: 'volume', pdf: 'pdf', still: 'picture', 'maybe-animated': 'picture' };

/**
 * The picture inside a tile: the platform's thumbnail, or a frame of a clip
 * this window drew when the platform had none, or the kind's icon.
 */
function Thumb({ file, shell }) {
  const kind = kindOf(file.path);
  const url = freshThumb(file.path);
  const [src, setSrc] = useState(() => arrived.get(file.path) || url);
  const [state, setState] = useState(() => (arrived.has(file.path) ? 'loaded' : 'loading'));
  // A picture changed here: its tile asked for again.
  const [asked, setAsked] = useState(url);
  if (asked !== url) {
    setAsked(url);
    setSrc(url);
    setState('loading');
  }
  const ref = useRef(null);
  useLayoutEffect(() => {
    // Back in view: the browser still has it, and there is nothing to fade in.
    if (ref.current?.complete && ref.current.naturalWidth > 0) setState('loaded');
  }, []);
  const onLoad = () => {
    arrived.set(file.path, src);
    setState('loaded');
  };
  const onError = () => {
    // The platform had no tile: a clip's frame, or the picture at the tile's size, drawn here.
    if ((kind === 'video' || kind === 'still' || kind === 'maybe-animated') && src === url) {
      frameOf(file.path, (bytes) => shell.thumbs.put({ path: file.path, bytes }), kind).then((frame) => {
        if (frame) setSrc(frame);
        else setState('none');
      });
    } else setState('none');
  };
  if (state === 'none') {
    return <span className="pv-tile-icon"><Icon name={ICON[kind] || 'file'} size={22} /></span>;
  }
  return <img ref={ref} className={`pv-thumb${state === 'loaded' ? ' loaded' : ''}`} src={src} alt="" decoding="async" draggable={false} onLoad={onLoad} onError={onError} />;
}

/**
 * A clip's length, read once per window and kept (durations.js) —
 * `undefined` while it is still being read, `null` when it could not be.
 */
function useClipLength(file, isMedia) {
  const kind = kindOf(file.path);
  const [seconds, setSeconds] = useState(() => (isMedia ? peekLength(file.path) : undefined));
  useEffect(() => {
    if (!isMedia) return undefined;
    const known = peekLength(file.path);
    if (known !== undefined) {
      setSeconds(known);
      return undefined;
    }
    let alive = true;
    durationOf(file.path, kind).then((value) => {
      if (alive) setSeconds(value);
    });
    return () => { alive = false; };
  }, [file.path, isMedia, kind]);
  return seconds;
}

/** The length badge a clip's tile, and its filmstrip item, both show. */
function LengthBadge({ file }) {
  const kind = kindOf(file.path);
  const isMedia = kind === 'video' || kind === 'audio';
  const seconds = useClipLength(file, isMedia);
  if (!isMedia || !Number.isFinite(seconds)) return null;
  return <span className="pv-length">{formatLength(seconds)}</span>;
}

const Tile = React.memo(function Tile({ file, active, size, rating = 0, onOpen, onMenu, shell }) {
  const kind = kindOf(file.path);
  return (
    <button type="button" className={`pv-tile${active ? ' active' : ''}`} data-kind={kind} data-name={file.name} style={{ width: size, height: size }} onClick={onOpen} onContextMenu={(e) => onMenu?.(e, file)} title={file.name}>
      <Thumb file={file} shell={shell} />
      {kind === 'video' || kind === 'audio' ? (
        <span className="pv-tile-badge"><Icon name={kind === 'audio' ? 'volume' : 'play'} size={11} /></span>
      ) : kind === 'pdf' ? (
        <span className="pv-tile-badge text">PDF</span> // words-ok: a format's name
      ) : null}
      <LengthBadge file={file} />
      {rating ? <span className="pv-tile-stars" data-rating={rating}>{'★'.repeat(rating)}</span> : null}
      <span className="pv-tile-name">{file.name}</span>
    </button>
  );
});

/* ── the filmstrip: the same, sideways ───────────────────────────────────── */

function Strip({ files, at, onGo, shell }) {
  const ref = useRef(null);
  const box = useScrollBox(ref);
  const w = stripWindow({ count: files.length, itemWidth: STRIP_ITEM, gap: STRIP_GAP, scrollLeft: box.scrollLeft, width: box.width, overscan: 8 });

  // The open file's thumbnail is kept in the middle as the selection moves.
  useEffect(() => {
    const el = ref.current;
    if (!el || at < 0 || !box.width) return;
    el.scrollTo({ left: stripCentre({ index: at, itemWidth: STRIP_ITEM, gap: STRIP_GAP, width: box.width }), behavior: 'smooth' });
  }, [at, box.width]);

  const items = [];
  for (let i = w.first; i < w.last; i++) {
    const f = files[i];
    items.push(
      <button key={f.path} type="button" className={`pv-strip-item${i === at ? ' active' : ''}`} onClick={() => onGo(i)} title={f.name}>
        <Thumb file={f} shell={shell} />
        <LengthBadge file={f} />
      </button>
    );
  }
  return (
    <div className="pv-strip" ref={ref} data-drawn={items.length} data-count={files.length}>
      <div style={{ width: w.left, flex: 'none' }} />
      {items}
      <div style={{ width: w.right, flex: 'none' }} />
    </div>
  );
}

/* ── the stage ───────────────────────────────────────────────────────────── */

function Stage({ current, shown, src, failedWhy, kind, failed, playing, zoom, setZoom, rotation, natural, frozen, imgRef, freezeRef, mediaRef, onEnded, onMediaError, onMenu, text }) {
  const ref = useRef(null);
  const isMedia = kind === 'video' || kind === 'audio';
  // A zoomed picture is dragged about with the mouse, as well as scrolled.
  const drag = useRef(null);
  const onMouseDown = (e) => {
    // With Copy Text shown, a press on a line of words selects them; anywhere else on the picture drags it.
    if (!zoom || e.button !== 0 || e.target.closest?.('.ocr-line, .ocr-bar')) return;
    drag.current = { x: e.clientX, y: e.clientY, left: ref.current.scrollLeft, top: ref.current.scrollTop };
    e.preventDefault();
  };
  const onMouseMove = (e) => {
    const d = drag.current;
    if (!d) return;
    ref.current.scrollLeft = d.left - (e.clientX - d.x);
    ref.current.scrollTop = d.top - (e.clientY - d.y);
  };
  const stopDrag = () => { drag.current = null; };
  // Ctrl and the wheel zooms the picture. Listened for here rather than
  // with onWheel, whose listener is passive: the stage scrolled as well.
  const zoomTo = useRef(setZoom);
  zoomTo.current = setZoom;
  useEffect(() => {
    const el = ref.current;
    if (!el) return undefined;
    const onWheel = (e) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      zoomTo.current((z) => Math.max(0.05, Math.min(12, (z || 1) * (e.deltaY < 0 ? 1.1 : 0.9))));
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, []);
  const waiting = current && !isMedia && kind !== 'pdf' && shown !== current && failed !== current;
  const box = zoom && natural?.w ? zoomedBox(natural, zoom, rotation) : null;

  return (
    <div
      ref={ref}
      className={`pv-stage viewing${zoom ? ' zoomed' : ''}`}
      onDoubleClick={(e) => { if (!e.target.closest?.('.ocr-layer, .ocr-bar')) setZoom((z) => (z ? 0 : 1)); }}
      onMouseDown={onMouseDown}
      onMouseMove={onMouseMove}
      onMouseUp={stopDrag}
      onMouseLeave={stopDrag}
      onContextMenu={onMenu}
    >
      {waiting ? <div className="pv-loading" /> : null}
      {failed === current ? (
        <Empty icon="pictures" title={t('common.file-could-not')}>
          {isMedia
            ? t('pictures.name-not-video', { name: basename(current) })
            : failedWhy || t('pictures.name-could-not', { name: basename(current) })}
        </Empty>
      ) : kind === 'pdf' ? (
        <embed src={fileUrl(current)} type="application/pdf" className="pv-pdf" />
      ) : isMedia ? (
        /*
          Video and audio play here rather than sending you to another app.
          `ended` advances the slideshow, so a folder of pictures and clips
          plays through as one sequence instead of stalling on the first
          clip.
        */
        <video
          ref={mediaRef}
          key={current}
          className={kind === 'audio' ? 'pv-audio' : 'pv-video'}
          src={fileUrl(current)}
          controls
          autoPlay={playing}
          onEnded={onEnded}
          onError={onMediaError}
        />
      ) : shown ? (
        <>
          {(() => {
            const picture = (
              <img
                ref={imgRef}
                className={`pv-image${zoom ? ' zoomed' : ''}${frozen ? ' hidden' : ''}`}
                src={src || freshUrl(shown)}
                alt={basename(shown)}
                style={box ? {
                  transform: `rotate(${rotation}deg)`,
                  width: `${box.image.width}px`, height: `${box.image.height}px`, left: `${box.image.left}px`, top: `${box.image.top}px`,
                } : { transform: `rotate(${rotation}deg)` }}
                draggable={false}
              />
            );
            const over = text?.state && text.state.key === shown && !frozen ? <PictureTextOver imgRef={imgRef} natural={natural} rotation={rotation} zoom={zoom} text={text} /> : null;
            // Zoomed: in a box the size of what is seen, turned or not, centred only while it fits (B88).
            return box
              ? <div className="pv-zoom-box" style={{ width: `${box.width}px`, height: `${box.height}px` }}>{picture}{over}</div>
              : <>{picture}{over}</>;
          })()}
          {/* The held frame of an animation, drawn once and shown in its place. */}
          <canvas ref={freezeRef} className={`pv-image${frozen ? '' : ' hidden'}`} style={{ transform: `rotate(${rotation}deg)` }} />
          {text && (text.busy || (text.state && text.state.key === shown)) ? <PictureTextBar text={text} /> : null}
        </>
      ) : null}
    </div>
  );
}

/**
 * The words read from the picture on the stage, laid exactly over it: the
 * picture's own box measured as it is drawn (fitted, zoomed, scrolled or
 * turned), and the recognised lines placed in it as invisible text.
 */
function PictureTextOver({ imgRef, natural, rotation, zoom, text }) {
  const [box, setBox] = useState(null);
  useLayoutEffect(() => {
    const img = imgRef.current;
    if (!img) return undefined;
    const measure = () => setBox({ left: img.offsetLeft, top: img.offsetTop, width: img.offsetWidth, height: img.offsetHeight });
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(img);
    if (img.parentElement) ro.observe(img.parentElement);
    return () => ro.disconnect();
  }, [imgRef, zoom, natural]);
  if (!box || !natural?.w) return null;
  return (
    <div className="pv-text-over" style={{ left: box.left, top: box.top, width: box.width, height: box.height, transform: `rotate(${rotation}deg)` }}>
      <TextOverLayer result={text.state.result} pixelScale={text.state.pixelScale} scale={box.width / natural.w} showLines />
    </div>
  );
}

const CSS = `
/* ── the folder ── */
.pv-browse { flex: 1; min-height: 0; display: flex; flex-direction: column; background: var(--window); }
.pv-browse-head {
  display: flex; align-items: center; gap: 10px; padding: 8px 12px 6px; flex-wrap: wrap;
  border-bottom: 1px solid var(--line-soft); background: var(--chrome);
}
.pv-browse-name { font-weight: 600; font-size: 13px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 260px; }
.pv-browse-head .pv-tools { flex: 1; }
.pv-library { height: 100%; display: flex; flex-direction: column; min-height: 0; }
.pv-library .pv-tools { padding: 8px 10px 6px; }

.pv-tools { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; min-width: 0; }
.pv-tools .rw-search { flex: 1; min-width: 140px; max-width: 320px; }
.pv-tools.stacked { flex-direction: column; align-items: stretch; gap: 6px; }
.pv-tools.stacked .rw-search { max-width: none; }
.pv-kinds { display: flex; gap: 4px; flex-wrap: wrap; }
.pv-kinds[hidden] { display: none; }
.pv-kind {
  border: 1px solid var(--line); background: var(--surface); color: var(--ink-2); font: inherit; font-size: 11.5px;
  padding: 2px 8px 2px 9px; border-radius: 999px; display: inline-flex; align-items: center; gap: 5px; cursor: pointer;
  transition: background var(--fast), color var(--fast), border-color var(--fast);
}
.pv-kind:hover { background: var(--hover); color: var(--ink); }
.pv-kind[aria-pressed='true'] { background: var(--selected); color: var(--accent-text); border-color: var(--accent-line); }
.pv-kind-n { font-size: 10.5px; color: var(--ink-3); font-variant-numeric: tabular-nums; }
.pv-kind[aria-pressed='true'] .pv-kind-n { color: var(--accent-text); opacity: 0.8; }
.pv-order { display: flex; align-items: center; gap: 6px; margin-left: auto; }
.pv-tools.stacked .pv-order { margin-left: 0; justify-content: space-between; }

.pv-sizes { display: inline-flex; gap: 1px; background: var(--surface-2); border: 1px solid var(--line); border-radius: var(--r-2); padding: 1px; }
.pv-size { border: 0; background: transparent; width: 24px; height: 20px; border-radius: 5px; display: grid; place-items: center; cursor: pointer; color: var(--ink-3); }
.pv-size i { display: block; background: currentColor; border-radius: 2px; }
.pv-size[data-size='s'] i { width: 7px; height: 7px; }
.pv-size[data-size='m'] i { width: 10px; height: 10px; }
.pv-size[data-size='l'] i { width: 13px; height: 13px; }
.pv-size:hover { background: var(--hover); color: var(--ink); }
.pv-size[aria-pressed='true'] { background: var(--surface); color: var(--accent-text); box-shadow: var(--shadow-1); }

/* ── the grid ── */
.pv-grid-scroll { flex: 1; min-height: 0; overflow-y: auto; overflow-x: hidden; position: relative; padding-top: 8px; scrollbar-width: thin; }
.pv-grid-scroll.browse { padding-top: 12px; }
.pv-grid { display: grid; justify-content: start; }
.pv-busy {
  position: sticky; top: 0; height: 2px; margin: -8px 0 6px; z-index: 2;
  background: linear-gradient(90deg, transparent, var(--accent), transparent); background-size: 50% 100%;
  animation: pv-busy 1.1s linear infinite;
}
@keyframes pv-busy { from { background-position: -50% 0; } to { background-position: 150% 0; } }
.pv-tile {
  border: 0; border-radius: var(--r-2); background: var(--sunken); padding: 0; cursor: pointer;
  overflow: hidden; display: flex; flex-direction: column; position: relative; box-sizing: border-box;
  box-shadow: inset 0 0 0 1px rgba(15, 20, 30, 0.06);
  transition: box-shadow var(--fast), transform var(--fast);
}
.pv-tile:hover { box-shadow: inset 0 0 0 1px var(--line-strong), var(--shadow-1); }
.pv-tile:focus-visible { outline: 2px solid var(--accent); outline-offset: 1px; }
.pv-tile.active { box-shadow: inset 0 0 0 2px var(--accent), 0 0 0 2px var(--accent-soft); }
.pv-tile.folder { background: var(--surface-2); }
.pv-tile.folder .pv-tile-icon { color: var(--accent-text); opacity: 0.85; }
.pv-tile.folder .pv-tile-name { color: var(--ink); background: none; font-weight: 600; text-align: center; }
.pv-thumb {
  width: 100%; height: 100%; object-fit: cover; display: block; background: var(--sunken);
  opacity: 0; transition: opacity 180ms ease-out;
}
.pv-thumb.loaded { opacity: 1; }
.pv-tile-icon { flex: 1; display: grid; place-items: center; color: var(--ink-3); }
.pv-tile-badge {
  position: absolute; top: 5px; right: 5px; height: 18px; min-width: 18px; padding: 0 4px; border-radius: 9px;
  background: rgba(0, 0, 0, 0.58); color: #fff; display: grid; place-items: center; font-size: 9px; font-weight: 700; letter-spacing: 0.04em;
  backdrop-filter: blur(3px);
}
.pv-tile-name {
  position: absolute; left: 0; right: 0; bottom: 0; padding: 14px 6px 4px; font-size: 10.5px; line-height: 1.2;
  color: #fff; background: linear-gradient(transparent, rgba(0, 0, 0, 0.7)); text-align: left;
  overflow: hidden; text-overflow: ellipsis; white-space: nowrap; pointer-events: none;
}
.pv-grid-scroll.browse .pv-tile-name { font-size: 11.5px; padding: 18px 8px 6px; }

/* ── the stage ── */
/* One bounded track each way: an auto track would grow to the picture's own
   size and the stage would scroll by the few pixels it did not fit by. */
.pv-stage {
  flex: 1; min-height: 0; overflow: auto; display: grid; place-items: center;
  grid-template-columns: minmax(0, 1fr); grid-template-rows: minmax(0, 1fr);
  background: var(--sunken); padding: 16px; position: relative; scrollbar-width: thin;
}
.pv-stage > * { min-width: 0; min-height: 0; }
.pv-text-over { position: absolute; z-index: 3; }
/* With a picture open, the stage keeps almost nothing back from it — and is
   dark, whatever the theme, because a photograph reads best against near-black. */
.pv-stage.viewing { padding: 4px; background: #15171b; }
.pv-stage.viewing .rw-empty { color: #c8ccd3; }
.pv-stage.zoomed { cursor: grab; }
.pv-stage.zoomed:active { cursor: grabbing; }
/* Copy Text over a zoomed picture: its lines select, the rest of it drags. */
.pv-stage.zoomed .ocr-layer { cursor: grab; }
.pv-stage.zoomed .ocr-layer .ocr-line { cursor: text; }
.pv-image { max-width: 100%; max-height: 100%; object-fit: contain; display: block; image-orientation: from-image; }
.pv-image.zoomed { max-width: none; max-height: none; }
/* A zoomed picture's box (zoom-layout.js): auto margins centre it while it fits and put it at the start
   when it does not, so every edge can be scrolled to; the picture turns inside it about its middle. */
.pv-zoom-box { position: relative; margin: auto; flex: none; }
.pv-zoom-box > .pv-image { position: absolute; }
.pv-image.hidden { display: none; }
.pv-loading {
  position: absolute; left: 0; right: 0; top: 0; height: 2px; z-index: 2; opacity: 0;
  background: linear-gradient(90deg, transparent, var(--accent), transparent); background-size: 50% 100%;
  animation: pv-busy 1.1s linear infinite, pv-appear 0.1s 0.25s forwards;
}
@keyframes pv-appear { to { opacity: 1; } }
.pv-video { max-width: 100%; max-height: 100%; display: block; background: #000; }
.pv-audio { width: min(560px, 90%); }
.pv-pdf { width: 100%; height: 100%; border: 0; }

.pv-nav {
  display: flex; align-items: center; gap: 4px; padding: 5px 10px;
  background: var(--chrome); border-top: 1px solid var(--line);
}
.pv-scrub { flex: 1; accent-color: var(--accent); margin: 0 8px; }
.pv-counter {
  font-size: 11.5px; color: var(--ink-2); font-variant-numeric: tabular-nums;
  min-width: 70px; text-align: center;
}

/* ── the filmstrip ── */
.pv-strip {
  display: flex; gap: ${STRIP_GAP}px; padding: 6px 10px; overflow-x: auto; overflow-y: hidden;
  background: var(--surface); border-top: 1px solid var(--line-soft); scrollbar-width: thin;
}
.pv-strip-item {
  flex: none; width: ${STRIP_ITEM}px; height: 54px; border: 0; border-radius: var(--r-2);
  overflow: hidden; padding: 0; background: var(--sunken); cursor: pointer; position: relative;
  box-shadow: inset 0 0 0 1px rgba(15, 20, 30, 0.06); transition: box-shadow var(--fast);
}
.pv-strip-item:hover { box-shadow: inset 0 0 0 1px var(--line-strong); }
.pv-strip-item.active { box-shadow: inset 0 0 0 2px var(--accent), 0 0 0 2px var(--accent-soft); }
.pv-strip-item .pv-tile-icon { height: 100%; }

/* ── the details ── */
.pv-details { padding: 4px 12px 14px; display: flex; flex-direction: column; gap: 12px; }
.pv-stars { display: flex; gap: 2px; }
.pv-star { background: none; border: 0; padding: 0 2px; font-size: 18px; line-height: 1; color: var(--ink-3); cursor: pointer; }
.pv-star.on { color: #e3a008; }
.pv-tags { display: flex; flex-wrap: wrap; gap: 4px; align-items: center; }
.pv-tag { display: inline-flex; align-items: center; gap: 2px; font-size: 11.5px; padding: 1px 4px 1px 8px; border-radius: 10px; background: var(--surface-2, rgba(127,127,127,.15)); }
.pv-tag button { background: none; border: 0; color: inherit; cursor: pointer; opacity: .7; padding: 0 2px; }
.pv-tag-input { flex: 1; min-width: 80px; font-size: 11.5px; padding: 2px 6px; }
.pv-tile-stars { position: absolute; left: 6px; bottom: 24px; font-size: 12px; color: #e3a008; text-shadow: 0 1px 2px rgba(0,0,0,.6); pointer-events: none; }
.pv-folder-count { position: absolute; left: 0; right: 0; bottom: 7px; text-align: center; font-size: 10.5px; color: var(--ink-3); pointer-events: none; }
.pv-tile.folder:has(.pv-folder-count) .pv-tile-name { padding-bottom: 22px; }
.pv-deep { font: inherit; font-size: 11.5px; padding: 3px 8px; border-radius: 6px; border: 1px solid var(--line); background: none; color: inherit; cursor: pointer; }
.pv-deep[aria-pressed="true"] { border-color: var(--accent); color: var(--accent-text); }
.pv-detail-name { font-weight: 600; font-size: 12.5px; word-break: break-all; }
.pv-detail-wait { font-size: 11.5px; color: var(--ink-3); }
.pv-details dl { display: grid; grid-template-columns: auto 1fr; gap: 4px 10px; margin: 0; font-size: 11.5px; }
.pv-details dt { color: var(--ink-3); }
.pv-details dd { margin: 0; word-break: break-word; }

/* ── a clip's length, on its tile and in the strip ── */
.pv-length {
  position: absolute; right: 5px; bottom: 4px; padding: 1px 5px; border-radius: 4px;
  background: rgba(0, 0, 0, 0.62); color: #fff; font-size: 9.5px; font-weight: 700;
  letter-spacing: 0.02em; font-variant-numeric: tabular-nums; pointer-events: none; z-index: 1;
}

/* ── the slideshow: fills the window, on black, fading one picture into the next ── */
.pv-show {
  position: fixed; inset: 0; background: #000; z-index: 500;
  display: grid; place-items: center; cursor: pointer; overflow: hidden;
}
.pv-show-layer {
  position: absolute; inset: 0; width: 100%; height: 100%; object-fit: contain;
  opacity: 0; transition: opacity 600ms ease; pointer-events: none;
}
.pv-show-layer.on { opacity: 1; }
.pv-show-media { max-width: 100%; max-height: 100%; object-fit: contain; display: block; background: #000; }
.pv-show-hint {
  position: absolute; bottom: 16px; left: 50%; transform: translateX(-50%); padding: 4px 12px; border-radius: 999px;
  background: rgba(0, 0, 0, 0.6); color: #fff; font-size: 11.5px; pointer-events: none;
  animation: pv-show-hint 4s ease forwards;
}
@keyframes pv-show-hint { 0%, 70% { opacity: 1; } 100% { opacity: 0; } }
.pv-show-chip {
  position: absolute; top: 16px; left: 16px; padding: 4px 10px; border-radius: 999px;
  background: rgba(0, 0, 0, 0.6); color: #fff; font-size: 11.5px; font-weight: 600; letter-spacing: 0.02em;
  backdrop-filter: blur(3px);
}
`;
