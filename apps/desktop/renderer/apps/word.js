// Documents (Rutba Word until 1.29).
//
// The page is a view of a model that lives in the backend, and every keystroke
// becomes a named operation on it. The surface is contenteditable — that is the
// only way to get a native caret, native text selection, an IME that works for
// Chinese or Arabic, and the platform's own spell checker — but the browser is
// never allowed to actually change the text. Every `beforeinput` is cancelled
// and turned into an operation, the engine applies it, and the page re-renders
// from what came back.
//
// That inversion is what makes undo, formatting, tables and the file format all
// behave consistently: there is one model, and the DOM is only ever a picture
// of it.

import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { Button, Icon, Spacer, Chip, Empty, Spinner, ZoomSlider, Panel, useToast, useMenu, useCommands, useWheelZoom, menuItems, formatWhen, t, tn } from '@rutba/office-ui';
import { StartPage, START_PAGE_CSS, wantsStart } from '../start-page.js';
import { shownPath } from '../place.js';
import { AppFrame, useAppMenu, pickOpen, pickSave, pickSaveTemplate, pickSaveOtherForm, otherFormLabel, confirmDiscard, useFileDrop, openInApp , useDirtyGuard, useWindowFile, askFileFree, arrangeWindows } from '../shell.js';
import { TemplateHelp } from '../template-help.js';
import { SITE, APPS } from '@rutba/office-formats/registry';
import WordRibbon from './word/ribbon.js';
import { editInImage } from './edit-in-image.js';
import { NavigationPane, installWordStyles } from './word/panes.js';
import { Ruler, TableGrips, installRulerStyles } from './word/ruler.js';
import { selectionToSend, selectAllKey, samePosition } from './word/caret.js';
import { PrintDialog, defaultPrintOptions } from '../print.js';
import { usePasswordGate, openProtected, LockedAction, useProtection } from '../protect.js';
import { sayIfSetAside } from './set-aside.js';
import { RestrictPane, StartEnforcingDialog, UnprotectDialog, RESTRICT_CSS, refusalSentence } from './word/restrict.js';
import { geometryOf, layPages, clearPages, sliceRuns, pageOfElement, columnBoxesOf, pageTopOf, pageHeightOf, pageIndexAt, gridOf, setPageGrid, layGrid, gridLaid, pageAtPoint, pointOf as pagePoint, PAGE_GAP, DESK_SIDE } from './word/pages.js';

installWordStyles();
installRulerStyles();
import {
  LinkDialog, TableDialog, TablePropertiesDialog, BandDialog, CommentDialog, CommentsDialog, FindDialog, WordCountDialog,
  DateTimeDialog, SymbolDialog, PropertiesDialog, ShortcutsDialog, TrackedDialog, NoteDialog, WatermarkDialog,
  BookmarkDialog, CrossReferenceDialog, CaptionDialog, HyphenationDialog, ManualHyphenationDialog,
} from './word/dialogs.js';
import { DefineListDialog } from './word/list-dialog.js';
import { ModifyStyleDialog } from './word/style-dialog.js';
import { lineBoxes, rectOf, zoomOf } from './word/pages.js';
import { MathRun, mathHostOf, EQUATION_CSS, EquationDialog, clipOf, CLIP_TYPE } from '../equations.js';
import { copyAndSay, selectionNow } from '../copy-out.js';
import { editItems, pasteable } from '../edit-menu.js';
import { useMailings, installMailingsStyles } from './word/mailings.js';
import { useEnvelopesLabels, installEnvelopeStyles } from './word/envelopes.js';
import { MERGE_KINDS } from '@rutba/ooxml/mailmerge';
import { useWordReview, selectInPage } from './word/review.js';
import { ControlRun, FormsContext, useWordForms } from './word/forms.js';
import { useRedaction } from '../redact.js';
import { InspectDialog } from '../inspect.js';
import { LanguageDialog, PromptDialog } from '@rutba/office-ui/proofing';
import { ScreenshotDialog } from '../screenshot.js';
import { IconsDialog } from '../icons-insert.js';
import { QrDialog, qrOf } from '../qrcode.js';
import { CompareDialog, COMPARE_CSS } from './word/compare.js';
import { SplitPane, SPLIT_CSS } from './word/split.js';
import { ObjectDialog, OBJECT_CSS, objectIcon, typeOfExt, appOfProgId } from '../object-insert.js';
import { SmartArtDialog, SMARTART_CSS } from '../smartart-dialog.js';
import { layoutSmartArt } from '../smartart.js';
import { InkSurface, RulerOverlay, INK_CSS, DEFAULT_PENS, PEN_COLOURS, PEN_WIDTHS, strokeLook, recognise } from '../ink.js';
import { SignatureSetupDialog, signatureLinePng, SIGNATURE_CSS } from './word/signature.js';
import {
  drawingLayer, geomOf, spacerStyles, blockCss, turnCss, TextBox, GroupBox, DrawingLayer, DrawingFrame, SelectionPane,
  measureAnchors, textBoxPresets, DRAWING_CSS,
} from './word/drawings.js';

import { hyphenPoints, breakableWord, hyphenationRules } from '@rutba/doc-view/hyphenate';
import { cellLook, tableRuled } from '@rutba/doc-view/table-look';

/** The page's geometry before a section is known — A4-ish, Word's default margins. */
const GEOM_DEFAULT = geomOf(null);
import { useReferences, installReferencesStyles } from './word/references.js';
import { useBuildingBlocks, BLOCKS_CSS } from './word/blocks.js';
import { untrackedOk } from './word/untracked.js';
import { loadModelFile, modelDrawer, pngOf, MODEL_PICTURE, DEFAULT_MODEL_VIEW } from '../model3d.js';
import { RotationDialog } from '../rotation-dialog.js';
import { createReader } from '../read-aloud/reader.js';
import { fromSource } from '../read-aloud/start.js';
import { hasWords } from '@rutba/office-shell/speech-text';
import { ReadAloudBar } from '../read-aloud/bar.js';
import { inputWhileReading, movesCaret } from '../read-aloud/keys.js';

installMailingsStyles();
installEnvelopeStyles();
installReferencesStyles();

/**
 * Character offset of a DOM position within its block element.
 *
 * A selection position is a node and an offset, and the offset means two
 * different things depending on the node. In a text node it is a character
 * index; in an element it is a *child index*. Treating the second as the first
 * is why selecting a whole paragraph and pressing Ctrl+B did nothing: the
 * anchor landed on the paragraph element with offset 0, which was read as "the
 * end of the text", collapsing the selection onto its own focus before the
 * engine ever saw it.
 */
function offsetIn(blockEl, node, offset) {
  if (!blockEl || !node) return 0;
  // The second part of a paragraph split across pages starts partway in — and
  // a part that holds only the paragraph's pictures starts past its text,
  // where the caret has no business: it goes to the end of the words.
  const at = offsetWithin(blockEl, node, offset) + Number(blockEl.dataset?.from || 0);
  const length = Number(blockEl.dataset?.length);
  return Number.isFinite(length) ? Math.min(at, length) : at;
}

/** On the page a copy made in Documents puts beside its words, so that a paste here knows it and which copy it was. */
const ownMark = (token) => `<!--rutba-documents:${token}-->`;
const OWN_COPY = /<!--rutba-documents(?::([\w-]+))?-->/;

/**
 * What the page draws that is not the document's words: the soft hyphens
 * automatic hyphenation puts between a word's letters, a list item's number,
 * and a tracked deletion's struck-out words. Every count of characters here
 * passes over them. Counting the number put Tab at the start of "2." two
 * letters into the item, and every letter typed on the line with it.
 */
const DRAWN_ONLY = '.wd-shy, .wd-marker, .wd-del';
const drawnOnly = (textNode) => Boolean(textNode.parentElement?.closest(DRAWN_ONLY));
const WORDS_ONLY = { acceptNode: (n) => (drawnOnly(n) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) };
const textLength = (node) => {
  if (!node) return 0;
  if (node.nodeType === Node.TEXT_NODE) return drawnOnly(node) ? 0 : node.nodeValue.length;
  if (node.matches?.(DRAWN_ONLY)) return 0;
  return [...node.childNodes].reduce((n, child) => n + textLength(child), 0);
};

function offsetWithin(blockEl, node, offset) {
  // A point outside this block: clamp to the block's end rather than guess.
  if (!blockEl.contains(node)) return textLength(blockEl);
  // Within the node: letters up to the point, or the children before it. A
  // point inside drawn-only text (a deletion, a list number) is where that
  // text stands, not the end of the block.
  let total = node.nodeType === Node.TEXT_NODE
    ? (drawnOnly(node) ? 0 : offset)
    : [...node.childNodes].slice(0, offset).reduce((n, child) => n + textLength(child), 0);
  // Then everything ahead of the node, on the way up to the block.
  for (let at = node; at && at !== blockEl; at = at.parentNode) {
    for (let before = at.previousSibling; before; before = before.previousSibling) total += textLength(before);
  }
  return total;
}

/** The DOM position for a character offset inside a block. */
function pointIn(blockEl, offset) {
  if (!blockEl) return null;
  const walker = document.createTreeWalker(blockEl, NodeFilter.SHOW_TEXT, WORDS_ONLY);
  let seen = 0;
  let node = walker.nextNode();
  while (node) {
    const len = node.nodeValue.length;
    if (seen + len >= offset) {
      const at = Math.max(0, Math.min(len, offset - seen));
      // An equation's one character is not drawn (its MathML is, in the
      // host's shadow), so the caret goes beside the host instead: before it
      // at its start, after it at its end.
      const host = mathHostOf(node);
      if (host && host.parentNode) {
        const index = [...host.parentNode.childNodes].indexOf(host);
        return { node: host.parentNode, offset: index + (at > 0 ? 1 : 0) };
      }
      return { node, offset: at };
    }
    seen += len;
    node = walker.nextNode();
  }
  return { node: blockEl, offset: blockEl.childNodes.length };
}

/**
 * The element that draws a block at a character offset. One element for
 * most paragraphs; a paragraph split across pages has one per page, each
 * marked with the offset it starts at, and the caret goes in the part that
 * holds the offset — the second part when the offset is exactly the split,
 * which is the head of the next page, as in Word.
 */
function partFor(page, index, offset) {
  let best = null;
  let bestFrom = -1;
  for (const el of page.querySelectorAll(`[data-block="${index}"]`)) {
    const from = Number(el.dataset.from || 0);
    if (from <= offset && from > bestFrom) {
      best = el;
      bestFrom = from;
    }
  }
  return best;
}

/**
 * Put the selection back where the engine says it is.
 *
 * A *range*, not a caret. Restoring only the focus point collapsed whatever the
 * reader had selected, so selecting a sentence and pressing Ctrl+B bolded
 * nothing: the selection was destroyed by the act of telling the engine about
 * it, and the engine then applied the format to an empty caret.
 */
function placeSelection(page, anchor, focus) {
  if (!page || !focus) return;
  const focusEl = partFor(page, focus.block, focus.offset);
  if (!focusEl) return;
  const anchorEl = anchor ? partFor(page, anchor.block, anchor.offset) : focusEl;

  const within = (el, offset) => pointIn(el, offset - Number(el.dataset?.from || 0));
  const start = within(anchorEl || focusEl, (anchor ?? focus).offset);
  const end = within(focusEl, focus.offset);
  if (!start || !end) return;

  const sel = window.getSelection();
  sel.removeAllRanges();
  const range = document.createRange();
  range.setStart(start.node, start.offset);
  range.setEnd(end.node, end.offset);
  // A backwards selection has its end before its start, which a Range refuses.
  if (range.collapsed && (start.node !== end.node || start.offset !== end.offset)) {
    range.setStart(end.node, end.offset);
    range.setEnd(start.node, start.offset);
  }
  sel.addRange(range);
}

const HEADING_SIZES = { Title: 28, Heading1: 21, Heading2: 17, Heading3: 15, Heading4: 14 };
/** A heading style's paragraph is a heading at its level to a screen reader (the Title a first-level one), as Word's are. */
const headingRole = (style) => {
  const m = /^(?:Heading\s?(\d)|(Title))$/i.exec(style || '');
  return m ? { role: 'heading', 'aria-level': m[2] ? 1 : Number(m[1]) } : {};
};

/**
 * Word's highlighter colours are named, and half the names are not CSS names.
 * The ones that are — yellow, green, cyan, magenta, red, blue — pass through.
 */
const HIGHLIGHT_CSS = {
  darkBlue: '#00008b', darkCyan: '#008b8b', darkGreen: '#006400', darkMagenta: '#8b008b',
  darkRed: '#8b0000', darkYellow: '#8b8b00', darkGray: '#a9a9a9', lightGray: '#d3d3d3', black: '#000000',
};

/**
 * The lines already in a header or footer, ready to edit.
 *
 * OOXML has three of each — default, first page and even pages — and stores
 * them as parts full of paragraphs. The dialog edits the default one, which is
 * the one every document has and the only one most documents want.
 */
function bandLines(model, band, fallback = []) {
  const part = model?.bands?.[band === 'header' ? 'headers' : 'footers']?.default;
  if (!part) return fallback;
  // A page number field reads back as the {PAGE} or {PAGES} that wrote it.
  const token = (r) => (r.field === 'PAGE' ? '{PAGE}' : r.field === 'NUMPAGES' ? '{PAGES}' : r.text ?? '');
  const lines = (part.paragraphs || []).map((p) => ((p.runs || []).some((r) => r.field) ? p.runs.map(token).join('') : p.text ?? (p.runs || []).map(token).join('')));
  return lines.length ? lines : fallback;
}

export default function Word({ app, shell, boot }) {
  const toast = useToast();
  const [doc, setDoc] = useState(null);
  const [model, setModel] = useState(null);
  // The model as it is now, for a picture coming back from Image after it changed.
  const modelRef = useRef(null);
  modelRef.current = model;
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState(null);
  // A protected file whose Password dialog was cancelled: its name.
  const [lockedOut, setLockedOut] = useState(null);
  const gate = usePasswordGate();
  const [tab, setTab] = useState('home');
  // One name at a time, the way the spreadsheet does it.
  const [dialog, setDialog] = useState(null);
  const [languageDialog, setLanguageDialog] = useState(null);
  const [shotOpen, setShotOpen] = useState(false);
  const [iconsOpen, setIconsOpen] = useState(false);
  // Insert > QR Code: {} for a new one, { block, image, initial } for one double-clicked.
  const [qrDialog, setQrDialog] = useState(null);
  /** Layout → Rotate → More Rotation Options…: the drawings and the first one's angle, or null. */
  const [rotationOpen, setRotationOpen] = useState(null);
  const [signatureOpen, setSignatureOpen] = useState(false);
  // The equation editor: null, or what it opened on — a new equation, or
  // one being edited at `block`/`offset`.
  const [equation, setEquation] = useState(null);
  // How much of the flow is mounted. A specification of three thousand
  // paragraphs and two thousand table cells reached the engine in half a
  // second and then took six more to mount, all before the first paint.
  // The first screens mount at once and the rest follows in slices while
  // the person is already reading; block indices are stable, so nothing
  // moves under the caret.
  const [mounted, setMounted] = useState(MOUNT_FIRST);

  // The note dialog carries its own state: which kind, and — when editing —
  // which note and its current words.
  const [noteDialog, setNoteDialog] = useState(null);
  // Home → Styles → right-click → Modify: which style, { id, name }.
  const [styleDialog, setStyleDialog] = useState(null);

  // What was selected when a dialog opened. Read at the moment of the press,
  // because a dialog takes focus and a selection read after that is empty.
  const selectionText = useRef('');
  const openDialog = useCallback((name) => {
    selectionText.current = window.getSelection()?.toString() || '';
    setDialog(name);
  }, []);

  // A picture from a file on disk: the bytes, its type from the extension, and
  // a size that fits a page. The engine takes the bytes and writes the part.
  const insertPictureRef = useRef(null);

  /**
   * How the page is shown. None of this is in the document: the view mode,
   * the panes, the marks, whether the system's spell checker underlines, and
   * whether the format painter is loaded. Word keeps the same things outside
   * the file, which is why they live here and not in the engine.
   */
  const [view, setView] = useState({
    mode: 'print', marks: false, ruler: true, navigation: false, focus: false, spell: true, reading: false, painting: null, zoom: 1,
    // How tracked changes are shown — a VIEW preference, never saved in the
    // file (only whether recording is ON is, in settings.xml). Word's own
    // default for a document that already carries changes is Simple Markup:
    // final text, with a change bar in the margin, not every insertion and
    // deletion inline.
    markupMode: 'simple',
    // Review → Restrict Editing: the pane, and whether the regions this
    // person may edit are highlighted (Word's default: they are).
    restrict: false,
    restrictHighlight: true,
  });
  const patchView = useCallback((patch) => setView((v) => ({ ...v, ...(typeof patch === 'function' ? patch(v) : patch) })), []);
  const actRef = useRef(null);
  const [find, setFind] = useState(null);
  // Read Aloud (read-aloud/reader.js): the shared reader, and what it is reading.
  const readerRef = useRef(null);
  const [readState, setReadState] = useState(null);
  const reader = () => (readerRef.current ||= createReader({ shell, onState: setReadState }));
  useEffect(() => () => readerRef.current?.stop(), []);
  // The sentence being read is the selection on the page. While it is the reader's own, the keyboard
  // changes no word of it (read-aloud/keys.js); once the person has put the caret somewhere, it is theirs.
  const readMark = useRef(false);
  const readingRef = useRef(null);
  readingRef.current = view.reading ? { paused: Boolean(readState?.paused) } : null;
  // The picture the reader clicked — the one Wrap Text and Position act on.
  // A click on a picture says so through a DOM event from the memoised
  // paragraph; a caret move takes the pick away, as in Word.
  const [picked, setPicked] = useState(null);
  // Insert → 3D Models: each model read and its pictures decoded once, by its paragraph and place.
  const model3dDrawers = useRef(new Map());
  // Draw: the tool in hand (null for Select), a document's pens (a pen and a highlighter), the Ruler, Ink to Shape, Draw with Touch.
  const [ink, setInk] = useState({ tool: null, penId: 'pen', pens: DEFAULT_PENS.filter((p) => p.tool !== 'pencil'), ruler: null, toShape: false, touch: true });
  useEffect(() => {
    if (!ink.tool) return undefined;
    const onKey = (e) => { if (e.key === 'Escape') setInk((v) => ({ ...v, tool: null })); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [ink.tool]);
  // True while a picture handle is being dragged: the mouseup that ends
  // the drag lands wherever the pointer is, and must not take the pick away.
  const pictureDrag = useRef(false);
  const pageRef = useRef(null);
  const pendingCaret = useRef(null);
  // Mailings → Preview Results is on: the page is a record's words.
  const previewRef = useRef(false);
  previewRef.current = Boolean(model?.mailMerge?.preview);
  // The caret as this editor last left it: sent with an edit whose answer is
  // not painted yet, and placed from the engine's answer. A keystroke that
  // finds the caret exactly there does not resend it — see word/caret.js.
  const sentCaret = useRef(null);
  const placedCaret = useRef(null);
  // How many edits are with the engine, their answers not in yet.
  const inFlight = useRef(0);
  const menu = useMenu();
  const openFileRef = useRef(null);
  // File → Info → Check for Issues: the Document Inspector (inspect.js), and Check Accessibility.
  const [inspecting, setInspecting] = useState(false);
  const reviewRef = useRef(null);
  // File → Info: the Protect Document card and Encrypt with Password.
  const protection = useProtection({
    issues: [
      { id: 'inspect', icon: 'find', label: t('common.inspect-document'), detail: t('word.check-document-hidden'), run: () => setInspecting(true) },
      { id: 'a11y', icon: 'shield', label: t('common.check-accessibility'), detail: t('word.check-document-content'), run: () => reviewRef.current?.openAccessibility?.() },
    ],
    app: 'word',
    shell,
    doc,
    setDoc,
    toast,
    items: [{ id: 'restrict', icon: 'shield', label: t('word.restrict'), detail: t('word.control-types-changes'), run: () => actRef.current?.('restrictPane', true) }],
    notes: model?.protection?.enforced ? [t('word.only-certain-kinds')] : [],
  });
  // Review → Restrict Editing's two dialogs: the settings waiting on Start
  // Enforcing Protection, and the password Stop Protection asks for.
  const [enforcing, setEnforcing] = useState(null);
  const [unprotecting, setUnprotecting] = useState(null);
  const protectionRef = useRef(null);
  protectionRef.current = model?.protection || null;
  // File → Save as Template, from the menu made before `save` is.
  const saveRef = useRef(null);
  const appMenu = useAppMenu({
    shell,
    appKey: 'word',
    onNew: () => shell.win.create({ app: 'word' }),
    onOpen: () => openFileRef.current?.(),
    // The ways to save a copy: under a new name, in the file's other form, as a template.
    saveAs: doc ? [
      { label: t('common.save-as-4'), icon: 'save', key: 'Ctrl+Shift+S', run: () => saveRef.current?.(true) },
      // Strict Open XML beside the usual form, as Word offers it; a Strict file offers the usual form.
      { label: otherFormLabel('word', doc), icon: 'save', run: async () => { const picked = await pickSaveOtherForm(shell, 'word', doc); if (picked) saveRef.current?.(true, picked.target, picked.conformance); } },
      { label: t('common.save-as-template'), icon: 'save', run: async () => { const target = await pickSaveTemplate(shell, 'word', doc?.name); if (target) saveRef.current?.(true, target); } },
    ] : null,
    own: doc ? [protection.menuItem].filter(Boolean) : [],
  });

  const apply = useCallback(
    async (...ops) => {
      if (!doc) return null;
      // A selection sync is a statement about where the caret already is; it
      // must not then be put back, because that collapses a range the reader
      // has just made.
      const movesCaret = ops.some((op) => op.op !== 'setSelection');
      // Counted while it is with the engine, so the caret sent with a later edit is not forgotten when this one's answer is painted.
      inFlight.current += 1;
      let answered = false;
      const settle = () => { if (!answered) { answered = true; inFlight.current -= 1; } };
      try {
        const next = await shell.doc.apply({ id: doc.id, ops });
        settle();
        setDoc(next);

        if (next.patch) {
          // A splice, not a replacement: the blocks that did not change keep
          // their identity, so React re-renders the one paragraph that did.
          const { from, removed, blocks: inserted, ...rest } = next.patch;
          setModel((current) => {
            if (!current) return current;
            const blocks = current.blocks.slice();
            blocks.splice(from, removed, ...inserted);
            // Block indices are positions; renumber whatever the splice moved.
            for (let i = from; i < blocks.length; i++) {
              if (blocks[i].index !== i) blocks[i] = { ...blocks[i], index: i };
            }
            return { ...current, ...rest, blocks };
          });
          pendingCaret.current = movesCaret ? next.patch.selection ?? null : null;
        } else {
          setModel(next.model);
          pendingCaret.current = movesCaret ? next.model?.selection ?? null : null;
        }
        return next;
      } catch (err) {
        settle();
        // An error paints no answer, so the layout effect does not run: the caret sent is forgotten here once nothing is in flight.
        if (inFlight.current === 0) sentCaret.current = null;
        toast(err.message, { tone: 'bad' });
        return null;
      }
    },
    [doc, shell, toast]
  );

  /* ── opening and saving ──────────────────────────────────────────────── */

  // The entry page: New, the starter templates and this app's recent files.
  const [startPage] = useState(wantsStart);
  useEffect(() => {
    // Opened as the app with nothing asked of it: the entry page, and no document yet.
    if (startPage) return undefined;
    const template = new URLSearchParams(location.search).get('template');
    // A template of one's own from File → New: a new document made from it.
    const templateFile = new URLSearchParams(location.search).get('templateFile');
    const run = async () => {
      setBusy(true);
      try {
        // A recovery copy the launcher offered: opened as the document it
        // came from, dirty, because what is on screen is not what is on disk.
        const recover = new URLSearchParams(location.search).get('recover');
        // Finish & Merge → Edit Individual Documents: the merged letters are
        // a session already, made for this window to take over.
        const adopt = new URLSearchParams(location.search).get('session');
        // A password-protected file (or the encrypted copy of one) asks
        // for its password in this window before anything opens.
        const opened = adopt
          ? await shell.doc.adopt({ id: adopt })
          : recover
          ? await openProtected((password) => shell.doc.recover({ file: recover, password }), gate)
          : boot.file
            ? await openProtected((password) => shell.doc.open({ path: boot.file, kind: 'doc', password }), gate)
            : templateFile
              ? await shell.doc.new({ kind: 'word', templateFile })
            : await shell.doc.new({
              kind: 'word',
              template: template && template !== 'blank' ? template : 'doc',
              // Design → Set as Default: a blank document starts in the design set as the default.
              design: template && template !== 'blank' ? null : await Promise.resolve(shell.store.get({ key: DEFAULT_DESIGN_KEY, fallback: null })).catch(() => null),
            });
        if (recover) toast(t('common.recovered-unsaved-work'), { ms: 6000 });
        sayIfSetAside(opened, toast);
        setDoc(opened);
        setModel(opened.model);
        // A document Word protected opens with the Restrict Editing pane,
        // saying what may be done and where.
        if (opened.model?.protection?.enforced) patchView({ restrict: true });
        if (opened.path) shell.app.addRecent({ path: opened.path, app: 'word' }).catch(() => {});
        // What saving will actually do, which is not one answer: a .md, .rtf,
        // .odt, .txt or .html file opened here saves back in its own format, and
        // an old .doc cannot be written, so Save as writes a .docx.
        if (opened.converted?.from) {
          const was = opened.converted.from.toUpperCase();
          toast(
            opened.converted.writesBack
              ? t('word.opened-format-saving', { format: was })
              : t('word.opened-format-build', { format: was }),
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
    // A window an earlier build zoomed stays zoomed across restarts — the
    // level is kept per origin — and the page carries the zoom now, so the
    // window itself goes back to 100%.
    shell.win.zoom({ reset: true }).catch(() => {});
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const save = useCallback(
    async (as = false, given = null, conformance = null) => {
      if (!doc) return false;
      let target = given || doc.path;
      if (!given && (as || !target)) {
        target = await pickSave(shell, 'word', doc.path || doc.name, doc.conformance);
        // A cancelled Save As is not a save; the caller must know.
        if (!target) return false;
      }
      try {
        if (target !== doc.path) await askFileFree(shell, target);
        // `conformance` is a Save As's choice of form; left out, the file keeps its own.
        const saved = await shell.doc.save({ id: doc.id, path: target, ...(conformance ? { conformance } : {}) });
        // Only a save that leaves the document in its file answers with the document: a PDF is a
        // copy made, and the window keeps its own file and its unsaved mark. The mark is the
        // service's own, so words typed while a slow save ran stay marked unsaved.
        if (saved.id) setDoc((d) => ({ ...d, ...saved }));
        shell.app.addRecent({ path: saved.path, app: 'word' }).catch(() => {});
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
    [doc, shell, toast]
  );

  saveRef.current = save;
  // Closing a window with unsaved work must ask, not discard.
  useWindowFile(shell, doc?.path);
  useDirtyGuard({ shell, dirty: doc?.dirty, name: doc?.name, onSave: () => save(false) });
  const openFile = useCallback(async () => {
    const file = await pickOpen(shell, 'word');
    if (file) openInApp(shell, file, 'word');
  }, [shell]);
  openFileRef.current = openFile;

  const exportAs = useCallback(
    async (format, options = null) => {
      if (!doc) return;
      const target = await shell.dialog.save({
        title: t('common.export-as-format', { format: format.toUpperCase() }),
        defaultPath: (doc.path || doc.name).replace(/\.[^.]+$/, `.${format}`),
        filters: [{ name: format.toUpperCase(), extensions: [format] }],
      });
      // A cancelled Save As is not a save; the caller must know.
      if (!target) return false;
      try {
        // A PDF is a print job: the page setup decides where the pages fall,
        // and a workbook or a deck must be laid out before it is one. The
        // same door for all three, so what is printed and what is exported
        // can never drift apart.
        let made = null;
        if (format === 'pdf') await shell.print.pdf({ id: doc.id, path: target, options: options || defaultPrintOptions('doc') });
        else made = await shell.doc.export({ id: doc.id, format, path: target });
        toast(t('common.exported-name', { name: target.split(/[\\/]/).pop() }), { tone: 'good' });
        // The document has a password and the copy holds none (B215).
        const plain = format === 'pdf' ? doc.holdsPassword && 'PDF' : made?.noPassword;
        if (plain) toast(t('common.format-cannot-hold-password', { format: plain }), { ms: 6000 });
      } catch (err) {
        toast(err.message, { tone: 'bad' });
        return false;
      }
    },
    [doc, shell, toast]
  );

  useFileDrop(useCallback((files) => files.forEach((f) => openInApp(shell, f, 'word')), [shell]));

  /* ── the editing surface ─────────────────────────────────────────────── */

  const blockOf = (node) => {
    let el = node?.nodeType === 3 ? node.parentElement : node;
    while (el && !el.dataset?.block) el = el.parentElement;
    return el;
  };

  /**
   * A DOM selection end as a block position. Inside a paragraph it is the
   * character offset. A selection dragged into the margin, a triple-click or
   * Ctrl+A ends on the page itself (or a sheet behind the words) with a child
   * index, not in any paragraph — and reading that as no position at all
   * meant the engine never learnt the range: Delete took one character and a
   * paste landed at the old caret, with the selected words untouched. Such an
   * end is the start of the first paragraph at or after that index, or the
   * end of the last paragraph before it.
   */
  const pointOf = (node, offset) => {
    const el = blockOf(node);
    if (el) return { block: Number(el.dataset.block), offset: offsetIn(el, node, offset) };
    if (!node || node.nodeType !== Node.ELEMENT_NODE || !pageRef.current) return null;
    const blocks = [...pageRef.current.querySelectorAll('[data-block]')];
    if (!blocks.length) return null;
    const marker = node.childNodes[offset] || null;
    if (marker) {
      const after = blocks.find((b) => marker === b || marker.contains(b) || Boolean(marker.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING));
      if (after) return { block: Number(after.dataset.block), offset: Number(after.dataset.from || 0) };
    }
    const before = [...blocks].reverse().find((b) => node.contains(b) ? Boolean(node.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_CONTAINED_BY) && (!marker || Boolean(marker.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_PRECEDING)) : Boolean(node.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_PRECEDING));
    if (before) return { block: Number(before.dataset.block), offset: offsetIn(before, before, before.childNodes.length) };
    return { block: Number(blocks[0].dataset.block), offset: 0 };
  };

  const currentPosition = useCallback(() => {
    const sel = window.getSelection();
    if (!sel || !sel.focusNode) return null;
    const focus = pointOf(sel.focusNode, sel.focusOffset);
    if (!focus) return null;
    return {
      anchor: sel.anchorNode ? pointOf(sel.anchorNode, sel.anchorOffset) : null,
      focus,
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /**
   * The caret moved. This is deliberately *not* sent to the backend on every
   * key release: an edit carries its own position, so the only reason to tell
   * the engine separately is a click or an arrow key, and doing it per keystroke
   * doubled the round trips for no gain.
   */
  const syncSelection = useCallback(() => {
    setPicked(null);
    // While a record is previewed the words on the page are the record's,
    // not the file's, and a caret measured in them would land in the wrong
    // place: the engine keeps the caret it had.
    if (previewRef.current) return;
    const pos = currentPosition();
    if (!pos?.focus) return;
    const ops = [{ op: 'setSelection', anchor: pos.anchor || pos.focus, focus: pos.focus }];

    // The format painter: a loaded brush is applied to whatever is selected
    // next, then put down. The value properties are set; the toggles are
    // toggled only where the target differs, because a toggle on text that is
    // already bold would make it plain.
    const brush = view.painting;
    const selected = pos.anchor && (pos.anchor.block !== pos.focus.block || pos.anchor.offset !== pos.focus.offset);
    if (brush && selected) {
      const here = model?.format || {};
      ops.push({ op: 'setRunFormat', delta: {
        fontName: brush.fontName ?? null, fontSize: brush.fontSize ?? null, fontColour: brush.fontColour ?? null, highlight: brush.highlight ?? null,
        outline: Boolean(brush.outline), shadow: Boolean(brush.shadow), glow: brush.glow ?? null,
      } });
      for (const key of ['bold', 'italic', 'underline', 'strike']) {
        if (Boolean(brush[key]) !== Boolean(here[key])) ops.push({ op: 'toggleFormat', tag: key });
      }
      patchView({ painting: null });
    } else if (samePosition(pos, sentCaret.current)) {
      // Home or End tells the engine a moment after the key. When a letter was
      // typed in that moment the page's caret still stands where the letter was
      // sent from, and saying so would put the next one ahead of it.
      return;
    }
    apply(...ops);
  }, [apply, currentPosition, view.painting, model, patchView]);

  /** Restrict Editing: whether the words at `pos` may be changed by this person. */
  const allowedAt = useCallback((pos) => {
    const guard = protectionRef.current;
    if (!(guard?.enforced && guard.edit !== 'trackedChanges' && guard.edit !== 'none' && pos?.focus)) return true;
    const a = (pos.anchor || pos.focus).block;
    const b = pos.focus.block;
    return guard.edit !== 'forms' && guard.regions.some((r) => Math.min(a, b) >= r.from && Math.max(a, b) <= r.to);
  }, []);

  /* ── Cut, Copy and Paste from the ribbon and the right-click ─────────── */

  const holdsSelection = useCallback(() => {
    const sel = window.getSelection();
    return Boolean(sel && !sel.isCollapsed && pageRef.current?.contains(sel.anchorNode) && pageRef.current.contains(sel.focusNode));
  }, []);
  const mayChange = useCallback(() => Boolean(pageRef.current?.isContentEditable) && allowedAt(currentPosition()), [allowedAt, currentPosition]);

  /** Paste as Ctrl+V does: the page's own handler reads the clipboard. */
  const pasteWords = useCallback(() => {
    const page = pageRef.current;
    if (!page) return;
    if (page.contains(window.getSelection()?.anchorNode)) page.focus({ preventScroll: true });
    page.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', cancelable: true }));
  }, []);
  /** Paste Text Only: the same way in, the next paste being words alone. */
  const wordsOnly = useRef(false);
  const pasteTextOnly = useCallback(() => {
    wordsOnly.current = true;
    try { pasteWords(); } finally { wordsOnly.current = false; }
  }, [pasteWords]);

  // What the ribbon's three buttons can act on, as the page stands.
  const [edits, setEdits] = useState({ cut: false, copy: false, paste: true });
  useEffect(() => {
    const look = () => {
      const copy = holdsSelection();
      const paste = mayChange();
      const cut = copy && paste;
      setEdits((was) => (was.cut === cut && was.copy === copy && was.paste === paste ? was : { cut, copy, paste }));
    };
    look();
    document.addEventListener('selectionchange', look);
    return () => document.removeEventListener('selectionchange', look);
  }, [model, view.immersive, holdsSelection, mayChange]);

  // A paste's words come from the clipboard service, the one every other paste
  // in the suite reads (the system clipboard for a person; a check run's own
  // under the gate), not from the browser's copy of the system one on the
  // event. With no words there, a picture another program put there goes in as
  // Insert Picture puts one, no wider than the text.
  //
  // What another program copied as a page keeps its formatting: the page goes
  // to the engine as text, is read there, and is never drawn or run here. A
  // copy made in Documents is the engine's own to put back: it holds the last
  // one whole, and the page here says only which that was. A paste asked for
  // as words only brings the words.
  const pasteFromClipboard = useCallback(async (ahead, { plain = false, pictures = true } = {}) => {
    const { text, html } = plain ? { text: await shell.clipboard.readText() } : await shell.clipboard.read();
    const own = OWN_COPY.exec(html || '');
    const page = own ? '' : html;
    // A picture copied by itself comes with a page that only gives its address, and at most a blank line of words.
    const picture = !pictures || text?.trim() ? null : await shell.clipboard.readImage?.();
    if (!picture) {
      if (own?.[1]) return apply(...ahead, { op: 'pasteOwn', token: own[1], text: text || '' });
      if (page) return apply(...ahead, { op: 'pasteHtml', html: page, text: text || '' });
      return text ? apply(...ahead, { op: 'pasteText', text }) : null;
    }
    const section = modelRef.current?.section;
    const room = section ? section.widthPx - section.margins.left - section.margins.right : 600;
    const k = Math.min(1, room / picture.width);
    return apply(...ahead, { op: 'insertImage', name: 'Picture.png', contentType: 'image/png', data: picture.bytes, widthPx: Math.max(1, Math.round(picture.width * k)), heightPx: Math.max(1, Math.round(picture.height * k)) });
  }, [shell, apply]);

  const handleBeforeInput = useCallback(
    (e) => {
      // A form field's own words are typed in the field and given to the engine whole (word/forms.js).
      if (e.target?.closest?.('.wd-cc')) return;
      // Nothing the browser does to the DOM is kept; the engine decides.
      e.preventDefault();
      if (previewRef.current) {
        toast(t('word.preview-results'), { ms: 4500 });
        return;
      }
      // Read Aloud: a key pressed while listening does not take the sentence being read off the page.
      const listening = inputWhileReading({ reading: Boolean(readingRef.current), own: readMark.current, kind: e.inputType, data: e.data });
      if (listening === 'pause') {
        if (readingRef.current.paused) readerRef.current?.resume();
        else readerRef.current?.pause();
        return;
      }
      if (listening === 'keep') {
        toast(t('word.stop-reading-change'), { ms: 4000 });
        return;
      }
      if (listening === 'stop') {
        readerRef.current?.stop();
        patchView({ reading: false });
      }
      const pos = currentPosition();
      // Restrict Editing, enforced: nothing typed outside a region this
      // person may edit (the service refuses it too; this spares the trip).
      if (!allowedAt(pos)) {
        toast(refusalSentence(protectionRef.current), { ms: 4500 });
        return;
      }
      const ops = [];
      const selection = selectionToSend(pos, { sent: sentCaret.current, placed: placedCaret.current });
      if (selection) ops.push(selection);

      switch (e.inputType) {
        case 'insertText':
        case 'insertCompositionText':
          if (e.data) ops.push({ op: 'insertText', text: e.data });
          break;
        case 'insertParagraph':
        case 'insertLineBreak':
          ops.push({ op: 'splitParagraph' });
          break;
        case 'deleteContentBackward':
          ops.push({ op: 'deleteBackward' });
          break;
        case 'deleteContentForward':
          ops.push({ op: 'deleteForward' });
          break;
        case 'deleteByCut':
          ops.push({ op: 'deleteSelection' });
          break;
        case 'insertFromPaste': {
          if (selection) sentCaret.current = pos;
          // The window menu's own Paste as Plain Text offers the words and no page.
          const offered = e.dataTransfer ? [...e.dataTransfer.types] : null;
          const bare = Boolean(offered?.includes('text/plain') && !offered.includes('text/html'));
          pasteFromClipboard([...ops], { plain: wordsOnly.current || bare, pictures: !wordsOnly.current }).catch((err) => toast(err.message, { tone: 'bad' }));
          return;
        }
        case 'insertFromDrop': {
          // A drop carries its words on `dataTransfer`; one with none reads the clipboard.
          const text = e.dataTransfer?.getData('text/plain');
          if (text) ops.push({ op: 'pasteText', text });
          else {
            shell.clipboard.readText().then((clip) => clip && apply({ op: 'pasteText', text: clip })).catch((err) => toast(err.message, { tone: 'bad' }));
            return;
          }
          break;
        }
        case 'insertReplacementText': {
          // A spell-check correction: the engine replaces the current word.
          const text = e.dataTransfer?.getData('text/plain') || e.data;
          if (text) ops.push({ op: 'insertText', text });
          break;
        }
        case 'formatBold':
          ops.push({ op: 'toggleFormat', tag: 'bold' });
          break;
        case 'formatItalic':
          ops.push({ op: 'toggleFormat', tag: 'italic' });
          break;
        case 'formatUnderline':
          ops.push({ op: 'toggleFormat', tag: 'underline' });
          break;
        default:
          return;
      }
      if (ops.some((op) => op.op !== 'setSelection')) {
        sentCaret.current = pos;
        apply(...ops);
      }
    },
    [apply, currentPosition, toast, patchView, pasteFromClipboard]
  );

  /**
   * The caret to send ahead of an edit a key or a button makes, by the rule
   * typing follows (word/caret.js): none when the reader has not moved it
   * from where this editor last left it, because the engine's own is then
   * ahead of the page. Remembered as sent until the answer is painted, so a
   * second press before that does not send the stale one.
   */
  const caretAhead = useCallback(() => {
    const pos = currentPosition();
    const selection = selectionToSend(pos, { sent: sentCaret.current, placed: placedCaret.current });
    if (pos?.focus) sentCaret.current = pos;
    return selection ? [selection] : [];
  }, [currentPosition]);

  /**
   * `beforeinput` is attached natively, not through React.
   *
   * React's `onBeforeInput` is not this event. It is a synthetic event
   * react-dom assembles from `keypress`, `textInput` and `compositionend` — a
   * polyfill older than the standard — and it carries no `inputType`. An editor
   * wired to it cancels the browser's insertion and then asks what to do about
   * `undefined`, which is nothing: typing does absolutely nothing, silently.
   * Backspace never arrives at all, because `keypress` does not fire for it.
   *
   * The native event carries `inputType` and is cancellable, which is the whole
   * mechanism this editor runs on. `word-input.test.js` pins it.
   */
  useEffect(() => {
    const el = pageRef.current;
    if (!el) return undefined;
    el.addEventListener('beforeinput', handleBeforeInput);
    return () => el.removeEventListener('beforeinput', handleBeforeInput);
  }, [handleBeforeInput, model]);
  useEffect(() => {
    const el = pageRef.current;
    if (!el) return undefined;
    const pick = (e) => {
      const d = e.detail || {};
      const id = d.id ?? null;
      // The page takes the keyboard, so Delete, the arrows and Escape reach
      // the drawing: a floating drawing's press keeps the focus where it was.
      if (document.activeElement !== el) el.focus({ preventScroll: true });
      setPicked((was) => {
        if (d.add && was?.ids?.length && id != null) {
          const ids = was.ids.includes(id) ? was.ids.filter((x) => x !== id) : [...was.ids, id];
          return ids.length ? { ...was, ids } : null;
        }
        return { block: d.block ?? null, image: d.image ?? null, id, kind: d.kind || 'picture', ids: id != null ? [id] : [] };
      });
    };
    el.addEventListener('wd-pick', pick);
    return () => el.removeEventListener('wd-pick', pick);
  }, [busy, model === null]);

  // The engine's caret is authoritative; after every render the DOM caret is
  // put back where the engine says it is.
  useLayoutEffect(() => {
    // Once the answer to the last edit sent has been painted, nothing is in
    // flight, whether or not the answer moved the caret. Clearing it only when
    // it did left a stale position standing after a formatting edit, and a
    // keystroke that happened to land on exactly that spot then sent no
    // selection at all. Not before: a click's selection answered while the
    // letters typed after it were still with the engine cleared it, the DOM
    // caret was still where they began, and the next letter was sent there,
    // ahead of them ("Tea" typed as "aTe", 12 Nov gate).
    if (inFlight.current === 0) sentCaret.current = null;
    const target = pendingCaret.current;
    if (!target || !pageRef.current) return;
    placeSelection(pageRef.current, target.anchor, target.focus);
    placedCaret.current = target;
    pendingCaret.current = null;
  }, [model]);

  // An equation drawn in a shadow root takes no part in the browser's own
  // selection highlight, so one inside the engine's selection is marked by
  // hand — the blue Word puts over a selected equation.
  useLayoutEffect(() => {
    const page = pageRef.current;
    if (!page) return;
    const s = model?.selection;
    const before = (a, b) => a.block < b.block || (a.block === b.block && a.offset <= b.offset);
    for (const host of page.querySelectorAll('.wd-math')) {
      const block = Number(host.closest('[data-block]')?.dataset.block);
      const at = Number(host.dataset.at);
      const on = Boolean(s && !s.collapsed && Number.isFinite(block) && Number.isFinite(at)
        && before(s.from, { block, offset: at }) && before({ block, offset: at + 1 }, s.to));
      host.classList.toggle('sel', on);
    }
  }, [model]);

  /**
   * Have the engine keep what is selected, whole, for a paste in Documents.
   * Answers the token that paste asks for it by. Asked for beside `apply`,
   * which would put the selection back as if it had been edited.
   */
  const keepOwn = () => {
    const pos = previewRef.current ? null : currentPosition();
    const token = crypto.randomUUID();
    const kept = pos ? shell.doc.takeCopy({ id: doc.id, token, version: doc.version, anchor: pos.anchor, focus: pos.focus }).catch(() => false) : Promise.resolve(false);
    return { token, kept };
  };

  /**
   * Copy (or cut) what is selected on the page, through the copy service. A
   * cut takes the words out only once the clipboard has them, and by way of
   * the engine, as the browser's own cut would have asked it to.
   */
  const copyWords = async (e, cut) => {
    // A form field's words are its own (word/forms.js).
    if (e.target?.closest?.('.wd-cc')) return;
    const held = selectionNow(document);
    if (!held) return;
    e.preventDefault();
    const { token, kept } = keepOwn();
    const made = await copyAndSay(toast, async () => {
      await kept;
      await shell.clipboard.write(held.html ? { text: held.text, html: held.html + ownMark(token) } : { text: held.text });
    });
    if (made && cut && held.editable && held.same()) pageRef.current?.dispatchEvent(new InputEvent('beforeinput', { inputType: 'deleteByCut', cancelable: true }));
  };

  /**
   * Copy (or cut) a selection that holds an equation: plain text for other
   * programs, with each equation in its linear form, and the equations
   * themselves on a clipboard type of the suite's own for a paste here, which
   * only the event itself can carry.
   */
  const copyEquations = (e, cut) => {
    const pos = currentPosition();
    if (!pos?.focus || !model?.blocks) return;
    const a = pos.anchor || pos.focus;
    const b = pos.focus;
    const [from, to] = a.block < b.block || (a.block === b.block && a.offset <= b.offset) ? [a, b] : [b, a];
    if (from.block === to.block && from.offset === to.offset) return;
    const clip = clipOf(model.blocks, from, to);
    if (!clip.hasMath) return void copyWords(e, cut);
    e.preventDefault();
    e.clipboardData.setData('text/plain', clip.text);
    e.clipboardData.setData(CLIP_TYPE, JSON.stringify({ lines: clip.lines, token: keepOwn().token }));
    if (cut) apply({ op: 'setSelection', anchor: from, focus: to }, { op: 'deleteSelection' });
  };

  /* ── commands ────────────────────────────────────────────────────────── */

  const format = model?.format || {};
  const section = model?.section;

  /* ── pages ─────────────────────────────────────────────────────────── */
  //
  // Print layout draws the flow on sheets. Which sheet each block lands on
  // is decided by measuring the drawn page after every commit — see
  // word/pages.js — and the split points that decision produces are the
  // only part of it React needs to know: a split paragraph renders as parts.
  const [pages, setPages] = useState(NO_PAGES);
  const pagesRef = useRef(pages);
  pagesRef.current = pages;
  /** Line numbers, measured from the drawn lines after every layout: [{ top, height, n }], page-relative. */
  const [lineNos, setLineNos] = useState(null);
  const lineNosKey = useRef('');
  const paged = (view.mode || 'print') === 'print' && Boolean(section) && !view.immersive;
  // An envelope in front of the letter (Mailings → Envelopes) is the first
  // sheet, at the envelope's own size — see pages.js `geometryOf`.
  const envelopeKey = model?.envelope ? `${model.envelope.widthPx}:${model.envelope.heightPx}:${model.envelope.endsAt}:${JSON.stringify(model.envelope.margins)}` : '';
  const geo = useMemo(() => geometryOf(section, model?.envelope || null), [section, envelopeKey]);
  // The tallest a picture may be drawn on a page: the sheet's inside, less a
  // little for the paragraph's own spacing.
  const inner = paged && geo ? geo.H - geo.top - geo.bottom - 12 : null;
  // Layout → Columns: the editable page is ONE contenteditable flow — the
  // caret, the IME, the spell checker all depend on that — and cannot show
  // true side-by-side columns without a different editor entirely. So on
  // screen it does what Word's own Draft view does: lay the single flow at
  // the width of the FIRST column, narrower than the page, and be honest
  // about the difference in the status bar. Print and PDF flow the words
  // into the real columns — see paginate.js — because those are not typed
  // into live.
  const columnBoxes = useMemo(() => columnBoxesOf(section), [section]);
  const multiColumn = Boolean(columnBoxes && columnBoxes.length > 1);
  const passes = useRef(0);
  const repaginate = useCallback(() => {
    const page = pageRef.current;
    if (!page) return;
    const state = pagesRef.current;
    if (!paged || !geo) {
      clearPages(page);
      if (state !== NO_PAGES) setPages(NO_PAGES);
      return;
    }
    // A layout that will not settle — a paragraph that fits only when it is
    // not split, say — stops here rather than looping. Sixteen is far more
    // than any document has needed; the count resets with every edit.
    if (passes.current > 16) return;
    const laid = layPages(page, geo, state);
    const focus = model?.selection?.focus;
    const at = focus ? pageOfElement(partFor(page, focus.block, focus.offset), geo) + 1 : 1;
    if (laid.changed) {
      passes.current += 1;
      // Synchronously, so the parts are drawn before the browser paints the
      // frame; otherwise the unsplit paragraph shows over the gap for a frame.
      flushSync(() => setPages({ splits: laid.splits, tableSplits: laid.tableSplits, notes: laid.notes, frames: laid.frames, count: laid.count, at }));
    } else if (laid.count !== state.count || at !== state.at) {
      setPages({ ...state, count: laid.count, at });
    }
    // The pushes moved elements from page to page: with pages side by side,
    // each is drawn where its page now stands.
    layGrid(page);
  }, [paged, geo, model]);
  const repaginateRef = useRef(repaginate);
  repaginateRef.current = repaginate;
  useLayoutEffect(() => {
    passes.current = 0;
  }, [model, mounted, paged, geo]);
  // Every commit of the page lays it out again — after the tab widths, which
  // are a microtask queued during the commit, and before the paint.
  useLayoutEffect(() => {
    let live = true;
    queueMicrotask(() => {
      if (live) repaginateRef.current();
    });
    return () => {
      live = false;
    };
  }, [model, mounted, paged, geo, pages.splits, pages.tableSplits, pages.notes, pages.frames]);
  // The numbers down the margin, from the line boxes the browser drew — after
  // the layout pass, in the same commit. Only the body's paragraphs count,
  // as in Word: not a table's cells, not the notes.
  useLayoutEffect(() => {
    const page = pageRef.current;
    const spec = section?.lineNumbers;
    if (!page || !spec) {
      if (lineNosKey.current !== '') { lineNosKey.current = ''; setLineNos(null); }
      return;
    }
    const pageTop = rectOf(page).top;
    const stride = paged && geo ? geo.H + geo.G : Infinity;
    const pageAt = (top) => (paged && geo ? pageIndexAt(geo, top) : 0);
    const items = [];
    let n = spec.start || 1;
    let lastPage = 0;
    for (const el of page.querySelectorAll(':scope > .wd-block')) {
      for (const box of lineBoxes(el)) {
        const top = box.top - pageTop;
        const k = Number.isFinite(stride) ? pageAt(top) : 0;
        if (spec.restart === 'newPage' && k !== lastPage) { n = spec.start || 1; lastPage = k; }
        const mine = n++;
        if (mine % spec.countBy === 0) items.push({ top: Math.round(top), height: Math.max(8, Math.round(box.bottom - box.top)), n: mine });
      }
    }
    const key = JSON.stringify(items);
    if (key !== lineNosKey.current) { lineNosKey.current = key; setLineNos(items); }
  }, [model, mounted, paged, geo, pages, section]);
  // Pictures that arrive and fonts that load change heights without a render.
  const hasPage = Boolean(!busy && model);
  useEffect(() => {
    const page = pageRef.current;
    if (!page || typeof ResizeObserver === 'undefined') return undefined;
    let raf = 0;
    const ro = new ResizeObserver(() => {
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => repaginateRef.current());
    });
    ro.observe(page);
    // A picture's bytes arrive after the pass that placed its paragraph, and
    // the picture grows where the pass left it — over the page's edge when
    // the paragraph sat near the foot. Its load is a fresh start for the
    // passes, whatever the observer saw meanwhile.
    const loaded = (e) => {
      if (!e.target?.classList?.contains('wd-image')) return;
      passes.current = 0;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => repaginateRef.current());
    };
    page.addEventListener('load', loaded, true);
    return () => {
      ro.disconnect();
      page.removeEventListener('load', loaded, true);
      cancelAnimationFrame(raf);
    };
  }, [hasPage]);

  // Pages side by side, as Word lays them once the window has room: as many
  // across as fit at the zoom, or all in one row for View, Page Movement,
  // Side to Side (see pages.js `gridOf`). The desk's width is watched, so a
  // wider window or a closed pane lays the rows again.
  const [desk, setDesk] = useState({ w: 0, h: 0 });
  useEffect(() => {
    const scroll = pageRef.current?.parentElement;
    if (!scroll || typeof ResizeObserver === 'undefined') return undefined;
    // The scrollbar's room is kept out whether or not one shows, so a row
    // that makes the scrollbar come or go does not lay the rows again.
    const read = () => setDesk((d) => {
      const w = Math.max(0, scroll.offsetWidth - 16);
      const h = scroll.clientHeight;
      return d.w === w && d.h === h ? d : { w, h };
    });
    read();
    const ro = new ResizeObserver(read);
    ro.observe(scroll);
    return () => ro.disconnect();
  }, [hasPage, view.split]);
  const side = view.movement === 'side';
  const pageW = section ? Math.round(section.widthPx) : 794;
  // A right-to-left document lays its pages from the right, as Word does.
  const docRtl = Boolean(section?.rtl || model?.resolvedStyles?.['*default*']?.rtl);
  // One Page and Multiple Pages say how many go across at the zoom they chose.
  const across = view.across && Math.abs((view.across.zoom ?? 0) - (view.zoom ?? 1)) < 0.001 ? view.across.n : Infinity;
  const grid = useMemo(
    () => (paged && geo && !ink.tool && !ink.ruler
      ? gridOf({ geo, count: pages.count, W: pageW, zoom: view.zoom ?? 1, desk: desk.w, side, rtl: docRtl, most: across })
      : null),
    [paged, geo, ink.tool, ink.ruler, pages.count, pageW, view.zoom, desk.w, side, docRtl, across]
  );
  const gridRef = useRef(grid);
  gridRef.current = grid;
  useLayoutEffect(() => {
    const page = pageRef.current;
    if (!page) return undefined;
    setPageGrid(page, grid, geo);
    if (!grid) return undefined;
    // The page element is the rows' height now, so its own size no longer
    // says when the words grew (a zoom that breaks the lines elsewhere, a
    // font arriving): each paragraph and table is watched instead, and a
    // change lays the pages again, as the page's own observer does in a column.
    let raf = 0;
    const sized = new ResizeObserver(() => {
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => repaginateRef.current());
    });
    const watched = new WeakSet();
    const watchFlow = () => {
      for (const el of page.children) {
        if (watched.has(el) || !(el.classList.contains('wd-block') || el.classList.contains('wd-table'))) continue;
        watched.add(el);
        sized.observe(el);
      }
    };
    watchFlow();
    // Whatever is drawn over the page later (a table's grips, a picture's
    // handles, the box being drawn, a page added) goes to its page as well.
    const watch = new MutationObserver(() => {
      layGrid(page);
      watchFlow();
    });
    watch.observe(page, { childList: true, subtree: true, attributes: true, attributeFilter: ['style'] });
    return () => {
      watch.disconnect();
      sized.disconnect();
      cancelAnimationFrame(raf);
    };
  }, [grid, geo, hasPage]);
  // A new zoom breaks the lines afresh: the passes start counting again.
  useLayoutEffect(() => {
    passes.current = 0;
  }, [view.zoom]);
  // When the pages go into rows or out of them, the page with the caret stays in sight.
  const gridShape = grid ? `${grid.cols}:${grid.side}` : '';
  const lastShape = useRef(gridShape);
  useEffect(() => {
    if (lastShape.current === gridShape) return;
    lastShape.current = gridShape;
    const page = pageRef.current;
    const sheet = page?.querySelectorAll(':scope > .wd-sheet')[Math.max(0, (pagesRef.current.at || 1) - 1)];
    sheet?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }, [gridShape]);
  // Side to Side: the wheel moves through the pages sideways, a page a notch,
  // as Word turns them. Ctrl with the wheel is left to the zoom.
  useEffect(() => {
    const scroll = pageRef.current?.parentElement;
    if (!scroll || !side) return undefined;
    let pending = 0;
    const onWheel = (e) => {
      if (e.ctrlKey || e.metaKey) return;
      const d = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
      if (!d) return;
      e.preventDefault();
      const g = gridRef.current;
      const page = pageRef.current;
      if (!g || !page) return;
      pending += e.deltaMode === 1 ? d * 40 : d;
      if (Math.abs(pending) < 40) return;
      const dir = Math.sign(pending) * (g.rtl ? -1 : 1);
      pending = 0;
      const z = view.zoom ?? 1;
      const pitch = (g.W + g.gap) * z;
      const origin = page.getBoundingClientRect().left - scroll.getBoundingClientRect().left + scroll.scrollLeft;
      const now = Math.round((scroll.scrollLeft + DESK_SIDE - origin) / pitch);
      const next = Math.max(0, Math.min(g.cols - 1, now + dir));
      scroll.scrollTo({ left: Math.max(0, origin + next * pitch - DESK_SIDE), behavior: 'smooth' });
    };
    scroll.addEventListener('wheel', onWheel, { passive: false });
    return () => scroll.removeEventListener('wheel', onWheel);
  }, [side, hasPage, view.zoom]);
  // A press on a page beside the first, off its words: the page element's
  // own box is the first column only, so the press would land on the desk.
  // It goes to the words nearest the press on that page, as on the first.
  useEffect(() => {
    const scroll = pageRef.current?.parentElement;
    if (!scroll || !grid) return undefined;
    const down = (e) => {
      const page = pageRef.current;
      if (e.button !== 0 || !page || page.contains(e.target) || !gridLaid(page)) return;
      const z = view.zoom ?? 1;
      const p = page.getBoundingClientRect();
      const g = gridLaid(page);
      const k = pageAtPoint(g, (e.clientX - p.left) / z, (e.clientY - p.top) / z);
      const at = g.places[k];
      const left = p.left + (at.x + (section?.margins.left ?? 96) + 2) * z;
      const right = p.left + (at.x + pageW - (section?.margins.right ?? 96) - 2) * z;
      const top = p.top + (at.y + geo.top + 2) * z;
      const bottom = p.top + (at.y + pageHeightOf(geo, k) - geo.bottom - 2) * z;
      if (e.clientX < p.left + (at.x - 4) * z || e.clientX > p.left + (at.x + pageW + 4) * z || e.clientY < p.top + (at.y - 4) * z || e.clientY > p.top + (at.y + pageHeightOf(geo, k) + 4) * z) return;
      const x = Math.max(left, Math.min(right, e.clientX));
      const y = Math.max(top, Math.min(bottom, e.clientY));
      let hit = document.caretRangeFromPoint?.(x, y);
      if (!hit || !page.contains(hit.startContainer) || !hit.startContainer.parentElement?.closest('.wd-block')) {
        // Below the last line on the page: the end of the paragraph above the press.
        const ly = (y - p.top) / z - at.dy;
        const from = pageTopOf(geo, k);
        let el = null;
        for (const b of page.querySelectorAll(':scope > .wd-block')) {
          if (b.offsetTop < from - 1) continue;
          if (b.offsetTop > ly && el) break;
          el = b;
          if (b.offsetTop >= from + pageHeightOf(geo, k)) break;
        }
        if (!el) return;
        hit = document.createRange();
        hit.selectNodeContents(el);
        hit.collapse(el.offsetTop > ly);
      }
      e.preventDefault();
      page.focus({ preventScroll: true });
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(hit);
      page.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: x, clientY: y }));
    };
    scroll.addEventListener('mousedown', down);
    return () => scroll.removeEventListener('mousedown', down);
  }, [grid, geo, section, pageW, view.zoom]);

  const flowItems = useMemo(() => (model?.blocks ? groupTables(model.blocks) : []), [model?.blocks]);
  // A new document starts with the first screens; the rest mounts in slices
  // once the browser has painted, and a document already fully mounted stays
  // so through every edit.
  useEffect(() => {
    setMounted(MOUNT_FIRST);
  }, [doc?.id]);
  useEffect(() => {
    if (mounted >= flowItems.length) return undefined;
    const schedule = window.requestIdleCallback || ((fn) => setTimeout(fn, 16));
    const cancel = window.cancelIdleCallback || clearTimeout;
    const handle = schedule(() => setMounted((m) => Math.min(flowItems.length, m + MOUNT_STEP)));
    return () => cancel(handle);
  }, [mounted, flowItems.length]);


  const insertPicture = useCallback(async () => {
    const [file] = await shell.dialog.open({
      title: t('common.insert-picture'),
      filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp'] }],
    });
    if (!file) return;
    const { bytes, stat } = await shell.fs.read({ path: file });
    const ext = String(stat?.ext || file.split('.').pop()).replace('.', '').toLowerCase();
    const contentType = { png: 'image/png', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp' }[ext] || 'image/jpeg';
    // Sized to the text width and a sensible height; the engine keeps the
    // aspect from the bytes if it can read them, and this is the fallback.
    const page = model?.section;
    const width = page ? Math.round(page.widthPx - page.margins.left - page.margins.right) : 600;
    await apply({ op: 'insertImage', name: stat?.name || file.split(/[\\/]/).pop(), contentType, data: bytes, widthPx: Math.min(width, 480), heightPx: Math.round(Math.min(width, 480) * 0.66) });
  }, [shell, apply, model]);
  insertPictureRef.current = insertPicture;

  // The ruler and the grips on a table: where the caret is, which table
  // that is in, and what a dragged border asks of the engine.
  const at = model?.selection?.focus?.block ?? 0;
  const tableAt = useMemo(() => {
    const key = /^(t\d+):r(\d+):c(\d+)$/.exec(String(model?.blocks?.[at]?.container || ''));
    if (!key) return null;
    const group = flowItems.find((item) => item.table?.id === key[1]);
    // Its row and column at the caret and its direction too, for the Table Layout tab.
    return group?.table?.gridPx ? { id: key[1], gridPx: group.table.gridPx, row: Number(key[2]), col: Number(key[3]), rtl: Boolean(group.table.look?.rtl) } : null;
  }, [model, at, flowItems]);
  const resizeColumn = useCallback((id, k, dx) => {
    const grid = flowItems.find((item) => item.table?.id === id)?.table?.gridPx;
    if (!grid || !(k >= 1 && k <= grid.length)) return;
    // The column at the left of the border grows by the drag and the one at
    // its right shrinks by it, so the table keeps its width, as in Word; the
    // last border moves only the last column, and the table with it.
    const MIN = 20;
    const left = k - 1;
    const right = k < grid.length ? k : null;
    const d = Math.max(-(grid[left] - MIN), right != null ? Math.min(grid[right] - MIN, dx) : dx);
    const widths = { [left]: Math.round((grid[left] + d) * 15) };
    if (right != null) widths[right] = Math.round((grid[right] - d) * 15);
    apply({ op: 'setTableColumnWidths', table: Number(id.slice(1)), widths });
  }, [flowItems, apply]);
  const resizeRow = useCallback((id, row, heightPx) => {
    apply({ op: 'setTableRowHeight', table: Number(id.slice(1)), row, twips: Math.round(heightPx * 15) });
  }, [apply]);

  /* ── drawings: text boxes, floating pictures, shapes and groups ─────────── */
  //
  // Where each floating drawing stands is worked out from its anchor and the
  // page (word/drawings.js); the paragraphs that anchor one are measured
  // after every layout pass, since a pass moves them from sheet to sheet.
  const geom = useMemo(() => geomOf(section, columnBoxes), [section, columnBoxes]);
  // Layout → Hyphenation → Automatic: the rules every paragraph not left whole breaks its words by.
  const hyphKey = JSON.stringify(model?.hyphenation || null);
  // Immersive Reader's Syllables: every long word broken at its syllables,
  // which the page then shows as dots, whatever the document's own hyphenation.
  const syllables = Boolean(view.immersive?.syllables);
  const hyph = useMemo(() => (syllables ? { auto: true, caps: true, zonePx: 0, limit: 0 } : model?.hyphenation?.auto ? hyphenationRules(model.hyphenation) : null), [hyphKey, syllables]);
  const [anchors, setAnchors] = useState({});
  const anchorsKey = useRef('');
  useLayoutEffect(() => {
    const next = measureAnchors(pageRef.current, model?.blocks, geo, paged, geom);
    const key = JSON.stringify(next);
    if (key === anchorsKey.current) return;
    anchorsKey.current = key;
    setAnchors((was) => {
      const out = {};
      for (const [k, v] of Object.entries(next)) out[k] = was[k] && JSON.stringify(was[k]) === JSON.stringify(v) ? was[k] : v;
      return out;
    });
  }, [model, mounted, paged, geo, pages, geom]);

  // A text box's words are blocks of the edit space; each anchor is handed
  // its boxes' blocks, the same arrays while they are unchanged so a
  // keystroke elsewhere does not draw the anchor again.
  const kidsCache = useRef(new Map());
  const boxKids = useMemo(() => {
    const out = new Map();
    const cache = kidsCache.current;
    const next = new Map();
    const blocks = model?.blocks || [];
    for (const b of blocks) {
      const boxes = [...(b.textBoxes || []), ...(b.groups || []).flatMap((grp) => grp.members || [])].filter((x) => x.blocks);
      if (!boxes.length) continue;
      const kids = {};
      for (const box of boxes) {
        const key = box.blocks.join(',');
        const list = box.blocks.map((i) => blocks[i]).filter(Boolean);
        const prev = cache.get(key);
        kids[key] = prev && prev.length === list.length && prev.every((x, i) => x === list[i]) ? prev : list;
        next.set(key, kids[key]);
      }
      const prevObj = cache.get(`@${b.index}`);
      const same = prevObj && Object.keys(prevObj).length === Object.keys(kids).length && Object.entries(kids).every(([k, v]) => prevObj[k] === v);
      next.set(`@${b.index}`, same ? prevObj : kids);
      out.set(b.index, same ? prevObj : kids);
    }
    kidsCache.current = next;
    return out;
  }, [model?.blocks]);
  const kidsOf = useCallback((box) => (box?.blocks ? kidsCache.current.get(box.blocks.join(',')) || null : null), [boxKids]);
  const renderBlock = useCallback(
    (b) => <Block key={b.index} block={b} labels={model?.listLabels} styles={model?.resolvedStyles} markupMode={view.markupMode || 'simple'} hyph={b.noHyphens ? null : hyph} />,
    [model?.listLabels, model?.resolvedStyles, view.markupMode, hyph]
  );
  const renderLite = useCallback((paragraphs) => <LiteParagraphs paragraphs={paragraphs} styles={model?.resolvedStyles} />, [model?.resolvedStyles]);

  // The text box the caret is typing in: it wears a dashed frame and handles.
  const editingBox = useMemo(() => {
    const f = model?.selection?.focus;
    const b = f ? model.blocks?.[f.block] : null;
    if (!b?.box) return null;
    const anchor = model.blocks[b.box.anchor];
    return (anchor?.textBoxes || []).find((t) => t.blocks?.includes(b.index))?.id ?? null;
  }, [model]);

  // The one drawing the Shape Format tab and the size boxes speak about: the
  // one selected, or the box being typed in — with its look from its block.
  const selectedDrawing = useMemo(() => {
    const ids = picked?.ids || [];
    const id = ids.length === 1 ? ids[0] : ids.length ? null : editingBox;
    if (id == null) return null;
    const d = (model?.drawings || []).find((x) => x.id === id);
    if (!d) return null;
    const b = model.blocks?.[d.block];
    const look = [...(b?.textBoxes || []), ...(b?.images || []), ...(b?.groups || [])].find((x) => x.id === id) || null;
    return { ...d, look, editing: id === editingBox && !ids.length };
  }, [picked, editingBox, model]);

  /** A drawing's unturned box on the page (page px), measured from what is drawn. */
  const drawnBox = useCallback((id) => {
    const page = pageRef.current;
    const el = page?.querySelector(`.wd-drawing[data-drawing="${id}"]`);
    if (!page || !el) return null;
    const p = rectOf(page);
    const r = rectOf(el);
    const w = el.offsetWidth || r.width;
    const h = el.offsetHeight || r.height;
    return { left: r.left - p.left + r.width / 2 - w / 2, top: r.top - p.top + r.height / 2 - h / 2, width: w, height: h };
  }, []);

  /** The top of a body paragraph's first part, on the page. */
  const paragraphTop = useCallback((index) => {
    const page = pageRef.current;
    const el = page?.querySelector(`:scope > .wd-block[data-block="${index}"]:not([data-part="1"])`);
    return page && el ? rectOf(el).top - rectOf(page).top : null;
  }, []);

  /**
   * The paragraph a drawing at `top` belongs to — the last body paragraph
   * starting at or above it, as Word moves a dragged drawing's anchor —
   * and that paragraph's top.
   */
  const paragraphAt = useCallback((top) => {
    const page = pageRef.current;
    if (!page) return null;
    const pageTop = rectOf(page).top;
    let hit = null;
    for (const el of page.querySelectorAll(':scope > .wd-block[data-block]')) {
      if (el.dataset.part === '1' || el.classList.contains('wd-frame')) continue;
      const t = rectOf(el).top - pageTop;
      if (!hit || t <= top + 1) hit = { block: Number(el.dataset.block), top: t };
      if (t > top + 1) break;
    }
    return hit;
  }, []);

  /**
   * Where a drawing whose box stands at `box` (page px) is, in its anchor's
   * terms: across from the column, down from the paragraph `at` — less the
   * room a drawing beside the words keeps above itself, which the page adds.
   */
  const offsetsFor = useCallback((d, box, at) => {
    const beside = drawingLayer(d) === 'beside';
    return {
      h: { rel: 'column', offsetPx: Math.round(box.left - geom.marginLeftPx) },
      v: { rel: 'paragraph', offsetPx: Math.round(box.top - at.top - (beside ? d.dist?.t || 0 : 0)) },
    };
  }, [geom]);

  /** A floating drawing dragged to a new place: its anchor follows it to the paragraph it now stands by. */
  const moveDrawing = useCallback((id, box) => {
    const d = (model?.drawings || []).find((x) => x.id === id);
    const at = paragraphAt(box.top);
    if (!d || !at) return;
    const change = { id, ...offsetsFor(d, box, at) };
    if (at.block !== d.block) change.block = at.block;
    apply({ op: 'updateDrawings', changes: [change] });
  }, [model, paragraphAt, offsetsFor, apply]);

  /** A drawing sized by a handle; one taken by its left or top edge moves too. */
  const resizeDrawing = useCallback((id, box, { moved }) => {
    const d = (model?.drawings || []).find((x) => x.id === id);
    if (!d) return;
    const change = { id, widthPx: box.width, heightPx: box.height };
    if (moved && d.anchored) {
      const top = paragraphTop(d.block);
      if (top != null) Object.assign(change, offsetsFor(d, box, { top }));
    }
    apply({ op: 'updateDrawings', changes: [change] });
  }, [model, paragraphTop, offsetsFor, apply]);

  // Layout → Hyphenation → Manual: the words that begin a line while the
  // line before them ends further from the margin than the zone — the ones
  // a hyphen would pull back — each with the places it may break and the
  // last of them that fits the room.
  const [manual, setManual] = useState(null);
  const hyphenCandidates = useCallback(() => {
    const page = pageRef.current;
    if (!page || !model) return [];
    const z = zoomOf(page) || 1;
    const zonePx = (model.hyphenation?.zoneTwips ?? 360) / 15;
    const out = [];
    for (const el of page.querySelectorAll(':scope > .wd-block[data-block]')) {
      const block = Number(el.dataset.block);
      const b = model.blocks[block];
      if (!b || b.structural || b.noHyphens) continue;
      const cs = getComputedStyle(el);
      const right = el.getBoundingClientRect().right - parseFloat(cs.paddingRight || '0');
      let lineTop = null;
      let lineRight = null;
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.parentElement?.closest('.wd-shy, .wd-marker, .wd-textbox, .wd-float-spacer') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        for (const m of node.nodeValue.matchAll(/[^\s\u00AD]+/g)) {
          const r = document.createRange();
          r.setStart(node, m.index);
          r.setEnd(node, m.index + m[0].length);
          const box = r.getBoundingClientRect();
          if (!box.width) continue;
          if (lineTop !== null && box.top > lineTop + 2) {
            // A new line: its first word, and the room left on the line above.
            const room = (right - lineRight) / z;
            const letters = /^([^A-Za-z]*)([A-Za-z]{6,})/.exec(m[0]);
            const prev = node.nodeValue[m.index - 1];
            if (letters && room > zonePx && prev !== '\u00AD') {
              const points = hyphenPoints(letters[2]).map((p) => p + letters[1].length);
              if (points.length) {
                const fits = points.filter((p) => {
                  const q = document.createRange();
                  q.setStart(node, m.index);
                  q.setEnd(node, m.index + p);
                  return q.getBoundingClientRect().width / z + 6 <= room;
                });
                if (fits.length) out.push({ key: `${block}:${offsetIn(el, node, m.index)}`, block, offset: offsetIn(el, node, m.index), word: m[0], points, proposed: fits[fits.length - 1] });
              }
            }
          }
          if (lineTop === null || box.top > lineTop + 2) lineTop = box.top;
          lineRight = box.right;
        }
      }
    }
    return out;
  }, [model]);
  // Each answer changes the page: the next word is found again, after the last one asked about.
  useEffect(() => {
    if (!manual || manual.candidate !== null) return;
    const next = hyphenCandidates().find((c) => (c.block > manual.after.block || (c.block === manual.after.block && c.offset > manual.after.offset)) && !manual.declined.includes(c.key));
    setManual((m) => (m ? { ...m, candidate: next || false } : m));
  }, [manual, hyphenCandidates]);

  // Insert → Text Box → Draw Text Box: the next drag on the page is the box.
  const [drawBox, setDrawBox] = useState(null);
  useEffect(() => {
    const page = pageRef.current;
    if (!page || !view.drawBox) return undefined;
    const down = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      // The page's own mouseup must not read this drag as a caret move.
      pictureDrag.current = true;
      const { x: x0, y: y0 } = pagePoint(page, e.clientX, e.clientY);
      let box = { left: x0, top: y0, width: 0, height: 0 };
      setDrawBox(box);
      const move = (ev) => {
        const { x, y } = pagePoint(page, ev.clientX, ev.clientY);
        box = { left: Math.min(x, x0), top: Math.min(y, y0), width: Math.abs(x - x0), height: Math.abs(y - y0) };
        setDrawBox(box);
      };
      const up = (ev) => {
        window.removeEventListener('mousemove', move, true);
        window.removeEventListener('mouseup', up, true);
        // The box ends where the button was let go, not only where the last move left it (B78).
        if (Number.isFinite(ev?.clientX) && Number.isFinite(ev?.clientY)) move(ev);
        setDrawBox(null);
        patchView({ drawBox: false });
        setTimeout(() => { pictureDrag.current = false; }, 0);
        // A click with no drag draws Word's own default, an inch and a bit each way.
        if (box.width < 8 || box.height < 8) box = { left: x0, top: y0, width: 192, height: 96 };
        const at = paragraphAt(box.top);
        if (!at) return;
        apply({ op: 'insertTextBox', spec: {
          block: at.block, name: undefined, widthPx: Math.round(box.width), heightPx: Math.round(box.height),
          h: { rel: 'column', offsetPx: Math.round(box.left - geom.marginLeftPx) },
          v: { rel: 'paragraph', offsetPx: Math.round(box.top - at.top) },
          paragraphs: [{ text: '' }], select: false,
        } });
      };
      window.addEventListener('mousemove', move, true);
      window.addEventListener('mouseup', up, true);
    };
    page.addEventListener('mousedown', down, true);
    return () => page.removeEventListener('mousedown', down, true);
  }, [view.drawBox, view.zoom, geom, paragraphAt, apply, patchView]);

  // Table Layout → Draw Table and Eraser: the pen's line down a cell splits it
  // into two columns where it was drawn, across one into two rows; the
  // eraser's click on a cell's line joins the cells either side of it.
  // Outside a table the pen draws a new one, the box it is dragged out to.
  useEffect(() => {
    const page = pageRef.current;
    const mode = view.tableDraw;
    if (!page || !mode) return undefined;
    const down = (e) => {
      if (e.button !== 0) return;
      const td = e.target.closest?.('table.wd-table td');
      if (td?.closest('tr[data-repeat]')) return;
      if (!td || !page.contains(td)) {
        if (mode !== 'pen') return;
        e.preventDefault();
        e.stopPropagation();
        pictureDrag.current = true;
        const { x: x0, y: y0 } = pagePoint(page, e.clientX, e.clientY);
        let box = { left: x0, top: y0, width: 0, height: 0 };
        setDrawBox(box);
        const move = (ev) => {
          const { x, y } = pagePoint(page, ev.clientX, ev.clientY);
          box = { left: Math.min(x, x0), top: Math.min(y, y0), width: Math.abs(x - x0), height: Math.abs(y - y0) };
          setDrawBox(box);
        };
        const done = () => {
          window.removeEventListener('mousemove', move, true);
          window.removeEventListener('mouseup', done, true);
          setDrawBox(null);
          setTimeout(() => { pictureDrag.current = false; }, 0);
          if (box.width < 20 || box.height < 10) return;
          const para = paragraphAt(box.top);
          if (!para) return;
          // 15 twips to a pixel.
          apply({ op: 'setSelection', anchor: { block: para.block, offset: 0 }, focus: { block: para.block, offset: 0 } }, { op: 'drawTable', widthTwips: Math.round(box.width * 15), heightTwips: Math.round(box.height * 15) });
        };
        window.addEventListener('mousemove', move, true);
        window.addEventListener('mouseup', done, true);
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      pictureDrag.current = true;
      const x0 = e.clientX;
      const y0 = e.clientY;
      const up = (ev) => {
        window.removeEventListener('mouseup', up, true);
        setTimeout(() => { pictureDrag.current = false; }, 0);
        const block = Number(td.querySelector('[data-block]')?.dataset.block);
        if (!Number.isFinite(block)) return;
        const r = td.getBoundingClientRect();
        const caret = { op: 'setSelection', anchor: { block, offset: 0 }, focus: { block, offset: 0 } };
        if (mode === 'eraser') {
          const near = { left: x0 - r.left, right: r.right - x0, top: y0 - r.top, bottom: r.bottom - y0 };
          let side = Object.keys(near).reduce((a, b) => (near[b] < near[a] ? b : a));
          // A table that runs from the right counts its cells from the right.
          if (getComputedStyle(td).direction === 'rtl' && (side === 'left' || side === 'right')) side = side === 'left' ? 'right' : 'left';
          apply(caret, { op: 'tableOp', kind: 'erase', arg: { side } });
          return;
        }
        const dx = ev.clientX - x0;
        const dy = ev.clientY - y0;
        if (Math.max(Math.abs(dx), Math.abs(dy)) < 6) return;
        if (Math.abs(dy) >= Math.abs(dx)) {
          let at = ((x0 + ev.clientX) / 2 - r.left) / r.width;
          if (getComputedStyle(td).direction === 'rtl') at = 1 - at;
          apply(caret, { op: 'tableOp', kind: 'splitInto', arg: { columns: 2, at } });
        } else {
          apply(caret, { op: 'tableOp', kind: 'splitInto', arg: { rows: 2 } });
        }
      };
      window.addEventListener('mouseup', up, true);
    };
    page.addEventListener('mousedown', down, true);
    return () => page.removeEventListener('mousedown', down, true);
  }, [view.tableDraw, view.zoom, paragraphAt, apply]);

  /**
   * The on-screen page (1-based) of each heading, in the order given — what
   * `insertTableOfContents`/`updateTableOfContents` send as `pages`, since
   * the engine cannot paginate the screen itself (see `pages.js`). A heading
   * not currently drawn (view mode without pages, or the block not yet
   * painted) gets `undefined`, which the engine reads as "leave it blank".
   */
  /**
   * The page (1-based) every paragraph was laid on — a paragraph split over
   * two pages counts as its first — and how many pages there are: what an
   * index, a table of figures and a PAGE field take their numbers from. Null
   * pages in a view without pages.
   */
  const blockLayout = useCallback(() => {
    const page = pageRef.current;
    if (!page || !paged || !geo) return { pages: null, count: null };
    const map = {};
    for (const el of page.querySelectorAll('[data-block]')) {
      const i = Number(el.dataset.block);
      if (!Number.isFinite(i)) continue;
      const at = pageOfElement(el, geo) + 1;
      if (!(i in map) || at < map[i]) map[i] = at;
    }
    return { pages: map, count: pagesRef.current?.count || null };
  }, [geo, paged]);

  const headingPages = useCallback(
    (headings) => headings.map((h) => {
      const el = pageRef.current?.querySelector(`[data-block="${h.index}"]`);
      return el ? pageOfElement(el, geo) + 1 : undefined;
    }),
    [geo]
  );

  /**
   * The ribbon's verbs that are not one engine operation.
   *
   * A view mode, a pane, reading aloud, the format painter, a change of case,
   * a cover page, a table of contents built from the headings — each is a few
   * operations in a row, or no operation at all, and the ribbon should not
   * have to know which. It names the verb; this does it.
   */
  const act = useCallback(
    async (name, arg) => {
      const blocks = model?.blocks || [];
      const sel = model?.selection;
      const at = sel?.focus?.block ?? 0;

      switch (name) {
        case 'mode':
          patchView({ mode: arg });
          return;
        case 'toggleMarks':
          patchView((v) => ({ marks: !v.marks }));
          return;
        case 'toggleRuler':
          patchView((v) => ({ ruler: !v.ruler }));
          return;
        case 'toggleGridlines':
          patchView((v) => ({ gridlines: !v.gridlines }));
          return;
        // Table Layout → View Gridlines: a table's faint dashes where it has no lines, on screen only — on unless turned off.
        case 'toggleTableGridlines':
          patchView((v) => ({ noTableGridlines: !v.noTableGridlines }));
          return;
        // Table Layout → Draw Table and Eraser: picked up, or put down when picked again.
        case 'tableDraw':
          patchView((v) => ({ tableDraw: v.tableDraw === arg ? null : arg }));
          if (view.tableDraw !== arg) toast(arg === 'pen' ? t('word.draw-line-down') : t('word.click-line-between'), { ms: 3500 });
          return;
        // View → Immersive Reader: open with Word's defaults on its own tab,
        // change one of its settings, or close it back to the View tab.
        case 'immersive':
          patchView({ immersive: { width: 'moderate', colour: 'none', focus: 0, spacing: true, syllables: false } });
          setTab('immersive');
          return;
        case 'immersiveSet':
          patchView((v) => ({ immersive: v.immersive ? { ...v.immersive, ...arg } : v.immersive }));
          return;
        case 'immersiveClose':
          patchView({ immersive: null });
          setTab('view');
          return;
        case 'toggleNavigation':
          patchView((v) => ({ navigation: !v.navigation }));
          return;
        case 'toggleSpell':
          patchView((v) => ({ spell: !v.spell }));
          return;
        // Design → Set as Default: this document's theme and styles for every
        // new blank document, after asking, as Word asks.
        case 'setDefaultDesign': {
          const answer = await shell.dialog.message({
            type: 'question',
            message: t('word.set-current-theme'),
            detail: t('word.every-new-blank'),
            buttons: [t('common.yes'), t('common.no')],
            defaultId: 0,
            cancelId: 1,
          }).catch(() => null);
          if (answer?.response !== 0) return;
          const design = await shell.doc.design({ id: doc.id });
          await shell.store.set({ key: DEFAULT_DESIGN_KEY, value: { theme: design.theme, styles: design.styles } });
          toast(t('word.new-documents-start', { name: design.name || t('word.this-design') }), { tone: 'good' });
          return;
        }
        // Insert → Screenshot: a window or a screen, taken as a picture.
        case 'screenshot':
          setShotOpen(true);
          return;
        // Insert → Signature Line: Signature Setup, then the line after the caret's paragraph.
        case 'signatureLine':
          setSignatureOpen(true);
          return;
        // Insert → 3D Models: a model from a file, drawn by the suite's own renderer, as a picture at the caret.
        case 'model3d': {
          const [file] = await shell.dialog.open({ title: t('common.insert-3d-model'), filters: [{ name: t('common.3d-models-gl'), extensions: ['glb', 'gltf'] }] });
          if (!file) return;
          try {
            const glb = await loadModelFile(shell, file);
            const drawer = await modelDrawer(glb);
            const look = DEFAULT_MODEL_VIEW;
            const size = drawer.size(look, MODEL_PICTURE);
            const png = await pngOf(drawer.draw({ view: look, ...size }));
            const page = model?.section;
            const room = page ? Math.round(page.widthPx - page.margins.left - page.margins.right) : 600;
            const k = Math.min(1, Math.min(room, 360) / Math.max(size.width, size.height));
            const name = String(file).split(/[\\/]/).pop().replace(/\.[^.]+$/, '') || t('common.3d-model');
            await apply({ op: 'insertImage', name, contentType: 'image/png', data: png, widthPx: Math.round(size.width * k), heightPx: Math.round(size.height * k), model3d: { data: glb, view: look } });
            const block = (model?.selection?.focus?.block ?? 0) + 1;
            model3dDrawers.current.set(`${block}:0`, drawer);
            setPicked({ block, image: 0 });
            setTab('model3d');
          } catch (err) {
            toast(String(err?.message || err), { tone: 'warn', ms: 5000 });
          }
          return;
        }
        // 3D Model Views, Turn and Reset: the picked model drawn again at the new view, at its own size.
        case 'model3dView': {
          if (picked?.image == null) return;
          const img = blocks[picked.block]?.images?.[picked.image];
          if (!img?.model3d) return;
          const was = img.model3d.view || {};
          const wrap = (deg) => Math.round((((deg % 360) + 540) % 360 - 180) * 10) / 10;
          const look = arg === 'reset' ? DEFAULT_MODEL_VIEW
            : arg?.turn ? { yaw: wrap((was.yaw || 0) + arg.turn.yaw), pitch: Math.max(-90, Math.min(90, (was.pitch || 0) + arg.turn.pitch)), roll: was.roll || 0 }
            : { yaw: wrap(arg.yaw || 0), pitch: Math.max(-90, Math.min(90, arg.pitch || 0)), roll: arg.roll || 0 };
          try {
            const key = `${picked.block}:${picked.image}`;
            let drawer = model3dDrawers.current.get(key);
            if (!drawer) {
              const got = await shell.doc.apply({ id: doc.id, ops: [{ op: 'model3dSource', block: picked.block, image: picked.image }] });
              const src = JSON.parse(got.opResult || 'null');
              const bin = atob(src.data);
              const bytes = new Uint8Array(bin.length);
              for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
              drawer = await modelDrawer(bytes);
              model3dDrawers.current.set(key, drawer);
            }
            const k = Math.min(2, 1400 / Math.max(img.widthPx, img.heightPx));
            const png = await pngOf(drawer.draw({ view: look, width: Math.max(1, Math.round(img.widthPx * k)), height: Math.max(1, Math.round(img.heightPx * k)) }));
            await apply({ op: 'setModel3dView', block: picked.block, image: picked.image, png, view: look });
          } catch (err) {
            toast(String(err?.message || err), { tone: 'warn', ms: 5000 });
          }
          return;
        }
        // Insert → Icons: one of the suite's own icons, as a picture at the caret.
        case 'icons':
          setIconsOpen(true);
          return;
        // Insert > QR Code: a new code at the caret, or (from a double-click) the one picked.
        case 'qrcode':
          setQrDialog(arg && arg.qr ? { block: arg.block, image: arg.image, initial: { ...arg.qr, size: arg.size } } : {});
          return;
        // Review → Language: the dialog opens on the selection's language,
        // with the document's own beside it.
        case 'language': {
          const info = await Promise.resolve(shell.doc.proof?.({ id: doc.id, action: 'language' })).catch(() => null);
          setLanguageDialog({ defaultLang: info?.default || null, documentLang: info?.document || null });
          return;
        }
        case 'focus': {
          const on = !view.focus;
          patchView({ focus: on });
          shell.win.fullscreen({ on }).catch(() => {});
          return;
        }
        case 'zoom': {
          // The page alone is scaled, with CSS zoom on the page element. It
          // used to be the window's zoom — the ribbon, the status bar and
          // the slider under the pointer all grew with the page, which made
          // the slider unusable (owner, 2026-09-24). The paginator, the ruler
          // and the picture handles read their rects through pages.js, which
          // divides them by the level, so the layout is the same at any zoom.
          const pageWidth = model?.section?.widthPx || 794;
          const scroll = document.querySelector('.wd-scroll');
          const roomW = (scroll?.clientWidth || window.innerWidth) - 48;
          const roomH = (scroll?.clientHeight || window.innerHeight) - 60;
          const pageHeight = model?.section?.heightPx || 1123;
          // Multiple Pages: the zoom at which two whole pages stand side by
          // side, as tall as the window lets them be. The desk keeps its
          // room at each side, and the gap between the two is the widest a
          // gap gets (the one below a page).
          const deskW = (scroll?.offsetWidth || window.innerWidth) - 16 - 2 * DESK_SIDE;
          const twoUp = Math.min((deskW - PAGE_GAP) / (2 * pageWidth), (roomH - (view.ruler ? 34 : 0)) / pageHeight);
          const target = arg === 'width' ? roomW / pageWidth : arg === 'page' ? roomH / pageHeight : arg === 'pages' ? Math.floor(twoUp * 100) / 100 : Number(arg) || 1;
          const level = Math.round(Math.max(0.3, Math.min(3, target)) * 100) / 100;
          // One Page shows one page across and Multiple Pages two, at the
          // zoom they chose; any other zoom lays as many across as fit.
          const n = arg === 'page' ? 1 : arg === 'pages' ? 2 : null;
          patchView({ zoom: level, across: n ? { n, zoom: level } : null });
          return;
        }
        // View, Page Movement: Vertical, the pages one under another (in
        // rows when the zoom leaves room), or Side to Side, all in one row
        // moved through sideways. Side to Side zooms to a whole page's
        // height, as Word does, and Vertical gives back the zoom it had.
        case 'movement': {
          if ((arg === 'side') === (view.movement === 'side')) return;
          if (arg === 'side') {
            const scroll = pageRef.current?.parentElement;
            const roomH = (scroll?.clientHeight || window.innerHeight) - 66 - 16 - (view.ruler ? 34 : 0);
            const fit = Math.floor(Math.max(0.3, Math.min(1, roomH / (model?.section?.heightPx || 1123))) * 100) / 100;
            patchView({ movement: 'side', zoomBefore: view.zoom ?? 1, zoom: fit, across: null });
          } else {
            patchView({ movement: 'vertical', zoom: view.zoomBefore ?? view.zoom ?? 1, zoomBefore: undefined, across: null });
          }
          return;
        }
        // View → Window: Arrange All stacks this app's windows, Side by Side
        // puts this one beside the one used before it.
        case 'arrange':
          await arrangeWindows(shell, toast, arg);
          return;
        case 'newWindow':
          if (!doc?.path) return toast(t('word.save-document-first'), { ms: 5000 });
          shell.win.create({ app: 'word', file: doc.path });
          return;
        case 'open': {
          const urls = { help: SITE.help, contact: SITE.contact, releases: SITE.releases };
          if (arg === 'about') shell.win.create({ app: 'home', query: { about: 1 } });
          else shell.shell.openExternal({ url: urls[arg] || SITE.home });
          return;
        }
        case 'readAloud': {
          // From the caret, a paragraph a piece, each sentence selected as it is read (C8).
          if (view.reading) {
            readMark.current = false;
            reader().stop();
            patchView({ reading: false });
            return;
          }
          // With words selected, from the first selected word on to the end (S25).
          const picked = sel && !sel.collapsed ? (sel.from ?? sel.anchor) : null;
          const first = picked ? picked.block : at;
          const pieces = blocks.slice(first).map((b, i) => ({
            text: b.text || (b.runs || []).map((r) => r.text).join(''),
            source: { block: first + i },
            language: (b.runs || []).find((r) => r.lang)?.lang || null,
          })).filter((p) => hasWords(p.text));
          if (!pieces.length) return toast(t('word.nothing-read'));
          patchView({ reading: true });
          reader().read(pieces, {
            from: picked ? fromSource(pieces, (s) => s.block === picked.block, picked.offset) : null,
            onSentence: (it) => {
              const { block } = it.source;
              readMark.current = true;
              // The engine is told, and the page is too: a selection op alone moves nothing a reader can see,
              // so the sentence was read with no mark on it.
              Promise.resolve(apply({ op: 'setSelection', anchor: { block, offset: it.start }, focus: { block, offset: it.end } })).catch(() => {}).then(() => {
                requestAnimationFrame(() => selectInPage(pageRef.current, block, it.start, it.end));
              });
            },
            onEnd: () => { readMark.current = false; patchView({ reading: false }); },
          });
          return;
        }
        case 'formatPainter': {
          if (view.painting) return patchView({ painting: null });
          const f = model?.format || {};
          patchView({ painting: {
            bold: f.bold, italic: f.italic, underline: f.underline, strike: f.strike, fontName: f.fontName, fontSize: f.fontSize, fontColour: f.fontColour, highlight: f.highlight,
            outline: f.outline, shadow: f.shadow, glow: f.glow,
          } });
          toast(t('word.formatting-copied-select'), { ms: 4000 });
          return;
        }
        case 'changeCase': {
          if (!sel || sel.collapsed) return toast(t('word.select-some-words'));
          const from = sel.from ?? sel.anchor;
          const to = sel.to ?? sel.focus;
          if (from.block !== to.block) return toast(t('word.change-case-works'));
          const text = (blocks[from.block]?.text || '').slice(from.offset, to.offset);
          if (!text) return;
          const cased = {
            upper: text.toUpperCase(),
            lower: text.toLowerCase(),
            title: text.replace(/\b(\p{L})(\p{L}*)/gu, (_, a, b) => a.toUpperCase() + b.toLowerCase()),
            sentence: text.toLowerCase().replace(/(^\s*\p{L}|[.!?]\s+\p{L})/gu, (m) => m.toUpperCase()),
            toggle: [...text].map((c) => (c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase())).join(''),
          }[arg] ?? text;
          await apply({ op: 'deleteSelection' }, { op: 'insertText', text: cased }, { op: 'setSelection', anchor: from, focus: { block: from.block, offset: from.offset + cased.length } });
          return;
        }
        /* ── drawings: Insert → Text Box, Arrange, Shape Format ─────────── */
        case 'textBox': {
          // A built-in box, its words selected so typing replaces them.
          const spec = textBoxPresets(geom)[arg];
          if (!spec) return;
          const next = await apply({ op: 'insertTextBox', spec });
          if (next?.opResult != null) setPicked(null);
          return;
        }
        case 'hyphenation': {
          // Layout → Hyphenation: None, Automatic, Manual, Hyphenation
          // Options, and this paragraph left whole.
          if (arg === 'none' || arg === 'auto') { await apply({ op: 'setHyphenation', spec: { auto: arg === 'auto' } }); return; }
          if (arg === 'options') { setDialog('hyphenation'); return; }
          if (arg === 'paragraph') { await apply({ op: 'setParagraphFormat', delta: { noHyphens: !model?.format?.noHyphens } }); return; }
          if (arg === 'manual') {
            setDialog(null);
            setManual({ after: { block: -1, offset: -1 }, declined: [], candidate: null });
            return;
          }
          return;
        }
        // Draw: the tool in hand, a pen's colour and thickness, Add, the Ruler, Ink to Shape, Draw with Touch.
        case 'inkTool':
          if (arg != null && !paged) { toast(t('word.ink-goes-page'), { ms: 3500 }); return; }
          setPicked(null);
          setInk((v) => (arg == null ? { ...v, tool: null } : arg === 'eraser' || arg === 'lasso' ? { ...v, tool: arg } : { ...v, tool: 'pen', penId: arg }));
          return;
        case 'inkPen': setInk((v) => ({ ...v, pens: v.pens.map((p) => (p.id === arg.id ? { ...p, ...arg } : p)) })); return;
        case 'inkAdd': setInk((v) => {
          const used = new Set(v.pens.map((p) => p.color));
          const pen = { id: `${arg}-${v.pens.length + 1}`, tool: arg, color: PEN_COLOURS.find((c) => !used.has(c)) || PEN_COLOURS[3], width: PEN_WIDTHS[arg][1] };
          return { ...v, pens: [...v.pens, pen], tool: paged ? 'pen' : v.tool, penId: pen.id };
        }); return;
        case 'inkRuler': setInk((v) => ({ ...v, ruler: v.ruler ? null : { x: (pageRef.current?.offsetWidth || 816) / 2, y: (pageRef.current?.parentElement?.scrollTop || 0) + 300, angle: 0, depth: 64 } })); return;
        case 'inkToShape': setInk((v) => ({ ...v, toShape: !v.toShape })); return;
        case 'inkTouch': setInk((v) => ({ ...v, touch: !v.touch })); return;
        // A finished stroke: on the page it was begun on, page-relative, anchored in the first paragraph of the body there.
        case 'inkStroke': {
          if (!geo) return;
          const k = pageIndexAt(geo, arg.points[0][1]);
          const top = pageTopOf(geo, k);
          const local = arg.points.map(([x, y]) => [Math.round(x * 10) / 10, Math.round((y - top) * 10) / 10]);
          const where = blockLayout().pages || {};
          const onPage = blocks.map((b, i) => i).filter((i) => where[i] === k + 1);
          const anchor = onPage.find((i) => !blocks[i]?.container && !blocks[i]?.box && !blocks[i]?.structural) ?? onPage[0] ?? 0;
          const pen = ink.pens.find((p) => p.id === ink.penId) || ink.pens[0];
          const shape = ink.toShape && pen.tool !== 'highlighter' ? recognise(local) : null;
          if (shape) await apply({ op: 'insertFloatingShape', block: anchor, preset: shape.preset, x: shape.x, y: shape.y, width: shape.w, height: shape.h, colour: pen.color, widthPt: pen.width });
          else await apply({ op: 'insertInk', block: anchor, strokes: [{ points: local, ...strokeLook(pen) }] });
          return;
        }
        // Review → Compare: the Compare Documents box.
        case 'compare': setDialog('compare'); return;
        // View → Split: the document in two panes, one over the other, or back to one.
        case 'toggleSplit': patchView((v) => ({ split: !v.split })); return;
        // Insert → Object: the box, then the document (or a blank one) embedded as its icon.
        case 'insertObject': setDialog('object'); return;
        // Insert → SmartArt: the box, then the layout's shapes as one group after the caret's paragraph, the column's width.
        case 'insertSmartArt': setDialog('smartart'); return;
        case 'placeSmartArt': {
          const w = Math.round(Math.min(geom.columnWidthPx, 640));
          await apply({ op: 'insertDiagram', name: arg.name, shapes: layoutSmartArt(arg.layout, arg.items, { x: 0, y: 0, w, h: Math.round(w * 0.56) }) });
          return;
        }
        case 'placeObject': {
          const type = typeOfExt(arg.ext);
          if (!type) { toast(t('common.only-word-excel'), { ms: 3000 }); return; }
          const data = arg.file ? (await shell.fs.read({ path: arg.file })).bytes : null;
          await apply({ op: 'insertObject', ext: type.ext, name: arg.name, data, icon: await objectIcon(type, arg.name) });
          return;
        }
        // Picture Format → Edit in Image: the picture opened in Image, and put
        // back here, at its place and width, when Image saves it.
        case 'editInImage': {
          if (picked?.image == null) return;
          const id = picked.id;
          const img = blocks[picked.block]?.images?.[picked.image];
          if (!img || img.model3d || img.object || img.vml) return;
          await editInImage({
            shell,
            docId: doc.id,
            sourceOp: { op: 'pictureSource', block: picked.block, image: picked.image },
            name: doc.name,
            toast,
            onBack: async ({ bytes, contentType, width, height }) => {
              // Found again by its id: the words round it may have moved since.
              const now = modelRef.current?.blocks || [];
              let block = -1;
              let image = -1;
              now.forEach((b, bi) => (b.images || []).forEach((im, ii) => { if (block < 0 && im.id === id) { block = bi; image = ii; } }));
              if (block < 0) { toast(t('word.picture-no-longer'), { tone: 'bad' }); return; }
              const was = now[block].images[image];
              const widthPx = Math.max(1, Math.round(was.widthPx));
              const heightPx = width > 0 && height > 0 ? Math.max(1, Math.round((widthPx * height) / width)) : Math.round(was.heightPx);
              await apply({ op: 'replacePicture', block, image, data: bytes, contentType, widthPx, heightPx });
              toast(t('common.picture-edited-image'), { tone: 'good' });
            },
          }).catch((err) => toast(String(err?.message || err), { tone: 'bad' }));
          return;
        }
        // An embedded document, double-clicked: a copy of it opened in its own app.
        case 'openObject': {
          const app = appOfProgId(arg?.progId);
          if (!app || !arg?.part) { toast(t('word.object-kept-document'), { ms: 3000 }); return; }
          const out = await shell.doc.objectFile({ id: doc.id, part: arg.part });
          await shell.win.create({ app, file: out.path });
          return;
        }
        case 'wordArt': {
          // WordArt: big words of their own in a box with no fill and no
          // line, centred over the column, their effects the ones Home → Text
          // Effects writes — so they can be changed the same way after.
          const spec = {
            name: 'WordArt', widthPx: Math.round(Math.min(geom.columnWidthPx, 460)), heightPx: 76, autoFit: true,
            fill: null, line: null, wrap: 'topAndBottom', h: { rel: 'margin', align: 'center' }, v: { rel: 'paragraph', offsetPx: 0 },
            insets: { l: 4.8, t: 2.4, r: 4.8, b: 2.4 },
            paragraphs: [{ text: t('common.your-words-here'), bold: true, sizePt: 36, colour: arg?.colour || '2B5FD9', align: 'center' }],
          };
          await apply({ op: 'insertTextBox', spec }, { op: 'setRunFormat', delta: arg?.effects || {} });
          return;
        }
        case 'pictureWatermark': {
          // Design → Watermark → Picture: a picture from this computer behind every page, washed out, as Word's.
          const [file] = await shell.dialog.open({ title: t('word.picture-watermark'), filters: [{ name: t('common.pictures'), extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'] }] });
          if (!file) return;
          const { bytes } = await shell.fs.read({ path: file });
          // Kept as a PNG, at most 2,000 pixels across, so the page, the PDF and Word all draw it.
          const png = await asPng(bytes, 2000).catch(() => null);
          if (!png) { toast(t('common.picture-could-not'), { ms: 4000 }); return; }
          await apply({ op: 'setPictureWatermark', data: png, washout: true, name: file.split(/[\\/]/).pop() });
          return;
        }
        case 'drawTextBox':
          setPicked(null);
          patchView({ drawBox: !view.drawBox });
          if (!view.drawBox) toast(t('word.drag-page-draw'), { ms: 3500 });
          return;
        case 'wrap':
        case 'position': {
          // Wrap Text and Position, for any drawing: pictures, shapes, text
          // boxes, groups. A drawing leaving the line keeps its place on the
          // page, as Word keeps it.
          const ids = picked?.ids?.length ? picked.ids : editingBox != null ? [editingBox] : [];
          if (!ids.length) {
            if (picked?.image != null) {
              const img = blocks[picked.block]?.images?.[picked.image];
              if (name === 'wrap') await apply({ op: 'setImageLayout', block: picked.block, image: picked.image, wrap: arg, hAlign: img?.hAlign || 'left' });
              else await apply({ op: 'setImageLayout', block: picked.block, image: picked.image, wrap: arg === 'center' ? 'topAndBottom' : 'square', hAlign: arg });
              return;
            }
            return toast(name === 'wrap' ? t('word.click-picture-shape-text') : t('word.click-picture-shape'), { ms: 4500 });
          }
          const changes = ids.map((id) => {
            const d = (model?.drawings || []).find((x) => x.id === id);
            if (!d) return null;
            if (name === 'wrap') {
              const change = { id, wrap: arg };
              if (!d.anchored && arg !== 'inline') {
                const box = drawnBox(id);
                const top = paragraphTop(d.block);
                if (box && top != null) Object.assign(change, offsetsFor({ ...d, anchored: true, wrap: arg === 'behind' || arg === 'front' ? 'none' : arg, behind: arg === 'behind' }, box, { top }));
              }
              return change;
            }
            // Position: Left, Centre and Right — or one of the nine places on
            // the page Word's gallery offers — with the words round it.
            const [v, h] = String(arg).includes('-') ? String(arg).split('-') : [null, arg];
            const floating = d.anchored && d.wrap !== 'none' ? d.wrap : null;
            const wrap = !v && h === 'center' ? 'topAndBottom' : floating && floating !== 'topAndBottom' ? floating : 'square';
            const change = { id, wrap, h: { rel: 'margin', align: h } };
            if (v) {
              change.v = { rel: 'margin', align: v === 'middle' ? 'center' : v };
              // Placed on the page, it is anchored to the page's first paragraph, where a float can reach.
              const page = paragraphTop(d.block);
              if (page != null && geo) {
                const k = pageIndexAt(geo, page + 1);
                const first = paragraphAt(pageTopOf(geo, k) + 1);
                if (first && first.block !== d.block) change.block = first.block;
              }
            }
            return change;
          }).filter(Boolean);
          if (changes.length) await apply({ op: 'updateDrawings', changes });
          return;
        }
        case 'order': {
          // Bring Forward, Bring to Front, Send Backward, Send to Back — and
          // In Front of Text / Behind Text, which are wraps.
          const ids = picked?.ids?.length ? picked.ids : editingBox != null ? [editingBox] : [];
          if (!ids.length) return toast(t('word.select-drawing-first'), { ms: 4000 });
          if (arg === 'inFront' || arg === 'behind') {
            await apply({ op: 'updateDrawings', changes: ids.map((id) => ({ id, wrap: arg === 'behind' ? 'behind' : 'front' })) });
            return;
          }
          if (!(model?.drawings || []).some((d) => ids.includes(d.id) && d.anchored)) return toast(t('word.drawing-line-text'), { ms: 5000 });
          await apply({ op: 'orderDrawings', ids, how: arg });
          return;
        }
        case 'align':
        case 'distribute': {
          // Align to the margin or the page, or the selected drawings to one
          // another; Distribute spaces three or more evenly.
          const ids = (picked?.ids || []).filter((id) => (model?.drawings || []).some((d) => d.id === id && d.anchored));
          if (!ids.length) return toast(t('word.select-one-more'), { ms: 4500 });
          const to = arg?.to || (ids.length > 1 ? 'selected' : 'margin');
          const edge = arg?.edge;
          const ds = ids.map((id) => ({ d: model.drawings.find((x) => x.id === id), box: drawnBox(id) })).filter((x) => x.d && x.box);
          if (to !== 'selected' && name === 'align') {
            const horizontal = ['left', 'center', 'right'].includes(edge);
            const changes = ds.map(({ d }) => {
              const change = { id: d.id };
              if (horizontal) change.h = { rel: to, align: edge };
              else {
                change.v = { rel: to, align: edge === 'middle' ? 'center' : edge };
                const top = paragraphTop(d.block);
                if (top != null && geo) {
                  const first = paragraphAt(pageTopOf(geo, pageIndexAt(geo, top + 1)) + 1);
                  if (first && first.block !== d.block) change.block = first.block;
                }
              }
              return change;
            });
            await apply({ op: 'updateDrawings', changes });
            return;
          }
          if (ds.length < (name === 'distribute' ? 3 : 2)) return toast(name === 'distribute' ? t('word.select-three-more') : t('word.select-two-more'), { ms: 4500 });
          const L = Math.min(...ds.map((x) => x.box.left));
          const R = Math.max(...ds.map((x) => x.box.left + x.box.width));
          const T = Math.min(...ds.map((x) => x.box.top));
          const B = Math.max(...ds.map((x) => x.box.top + x.box.height));
          const target = new Map(ds.map((x) => [x.d.id, { ...x.box }]));
          if (name === 'align') {
            for (const { d, box } of ds) {
              const t = target.get(d.id);
              if (edge === 'left') t.left = L;
              else if (edge === 'right') t.left = R - box.width;
              else if (edge === 'center') t.left = (L + R) / 2 - box.width / 2;
              else if (edge === 'top') t.top = T;
              else if (edge === 'bottom') t.top = B - box.height;
              else if (edge === 'middle') t.top = (T + B) / 2 - box.height / 2;
            }
          } else {
            const across = arg?.axis !== 'vertical';
            const sorted = [...ds].sort((a, b) => (across ? a.box.left - b.box.left : a.box.top - b.box.top));
            const total = sorted.reduce((s, x) => s + (across ? x.box.width : x.box.height), 0);
            const gap = ((across ? R - L : B - T) - total) / (sorted.length - 1);
            let at = across ? L : T;
            for (const x of sorted) {
              const t = target.get(x.d.id);
              if (across) { t.left = at; at += x.box.width + gap; } else { t.top = at; at += x.box.height + gap; }
            }
          }
          const changes = ds.map(({ d }) => {
            const top = paragraphTop(d.block);
            return top == null ? null : { id: d.id, ...offsetsFor(d, target.get(d.id), { top }) };
          }).filter(Boolean);
          await apply({ op: 'updateDrawings', changes });
          return;
        }
        case 'nudge': {
          const ds = (model?.drawings || []).filter((x) => picked?.ids?.includes(x.id) && x.anchored);
          const changes = ds.map((d) => {
            const box = drawnBox(d.id);
            const top = paragraphTop(d.block);
            return box && top != null ? { id: d.id, ...offsetsFor(d, { ...box, left: box.left + arg.dx, top: box.top + arg.dy }, { top }) } : null;
          }).filter(Boolean);
          if (changes.length) await apply({ op: 'updateDrawings', changes });
          return;
        }
        case 'rotationDialog': {
          const ids = picked?.ids?.length ? picked.ids : editingBox != null ? [editingBox] : [];
          if (!ids.length) return toast(t('word.select-drawing-turn'), { ms: 4000 });
          setRotationOpen({ ids, rot: (model?.drawings || []).find((x) => x.id === ids[0])?.rot || 0 });
          return;
        }
        case 'rotate': {
          // Rotate Right 90°, Rotate Left 90°, Flip Vertical, Flip Horizontal.
          const ids = picked?.ids?.length ? picked.ids : editingBox != null ? [editingBox] : [];
          if (!ids.length) return toast(t('word.select-drawing-turn'), { ms: 4000 });
          const changes = ids.map((id) => {
            const d = (model?.drawings || []).find((x) => x.id === id);
            if (!d) return null;
            if (arg === 'flipH') return { id, flipH: !d.flipH };
            if (arg === 'flipV') return { id, flipV: !d.flipV };
            return { id, rot: (((d.rot || 0) + Number(arg || 90)) % 360 + 360) % 360 };
          }).filter(Boolean);
          await apply({ op: 'updateDrawings', changes });
          return;
        }
        case 'group': {
          const ids = picked?.ids || [];
          if (ids.length < 2) return toast(t('word.select-two-more-floating'), { ms: 4500 });
          const ds = ids.map((id) => (model?.drawings || []).find((x) => x.id === id)).filter(Boolean);
          if (ds.some((d) => !d.anchored)) return toast(t('word.drawing-line-text-cannot'), { ms: 5000 });
          const rects = ids.map((id) => { const b = drawnBox(id); return b ? { id, x: b.left, y: b.top, w: b.width, h: b.height } : null; }).filter(Boolean);
          if (rects.length < ids.length) return;
          const first = [...ds].sort((a, b) => a.block - b.block)[0];
          const top = paragraphTop(first.block);
          const L = Math.min(...rects.map((r) => r.x));
          const T = Math.min(...rects.map((r) => r.y));
          const place = top == null ? null : offsetsFor(first, { left: L, top: T }, { top });
          const next = await apply({ op: 'groupDrawings', ids: [first.id, ...ids.filter((x) => x !== first.id)], rects, place });
          if (next?.opResult != null) setPicked({ block: first.block, image: null, id: next.opResult, kind: 'group', ids: [next.opResult] });
          return;
        }
        case 'ungroup': {
          const id = picked?.ids?.length === 1 ? picked.ids[0] : null;
          const d = (model?.drawings || []).find((x) => x.id === id);
          if (!d || d.kind !== 'group') return toast(t('common.select-group-ungroup'), { ms: 4000 });
          const box = drawnBox(id);
          const top = paragraphTop(d.block);
          const place = box && top != null ? offsetsFor(d, box, { top }) : null;
          await apply({ op: 'ungroupDrawing', id, place });
          setPicked(null);
          return;
        }
        case 'selectionPane':
          patchView((v) => ({ selectionPane: !v.selectionPane }));
          return;
        case 'pickDrawing': {
          // From the Selection Pane: select it (or add it) and bring it into view.
          const d = (model?.drawings || []).find((x) => x.id === arg.id);
          if (!d) return;
          const image = (blocks[d.block]?.images || []).findIndex((img) => img.id === d.id);
          setPicked((was) => {
            if (arg.add && was?.ids?.length) {
              const ids = was.ids.includes(d.id) ? was.ids.filter((x) => x !== d.id) : [...was.ids, d.id];
              return ids.length ? { ...was, ids } : null;
            }
            return { block: d.block, image: image >= 0 ? image : null, id: d.id, kind: d.kind, ids: [d.id] };
          });
          pageRef.current?.querySelector(`.wd-drawing[data-drawing="${d.id}"]`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
          // The page takes the keyboard, so Delete reaches what was picked here.
          pageRef.current?.focus({ preventScroll: true });
          return;
        }
        case 'hideDrawing':
          await apply({ op: 'updateDrawings', changes: [{ id: arg.id, hidden: arg.hidden }] });
          return;
        case 'renameDrawing':
          if (String(arg.name || '').trim()) await apply({ op: 'updateDrawings', changes: [{ id: arg.id, name: String(arg.name).trim() }] });
          return;
        case 'showAllDrawings': {
          const changes = (model?.drawings || []).filter((d) => Boolean(d.hidden) === Boolean(arg)).map((d) => ({ id: d.id, hidden: !arg }));
          if (changes.length) await apply({ op: 'updateDrawings', changes });
          return;
        }
        case 'boxFormat': {
          // Shape Format: fill, outline, text direction, margins, alignment.
          const ids = picked?.ids?.length ? picked.ids : editingBox != null ? [editingBox] : [];
          const shapes = ids.filter((id) => ['textbox', 'shape'].includes((model?.drawings || []).find((x) => x.id === id)?.kind));
          if (!shapes.length) return toast(t('word.select-text-box'), { ms: 4000 });
          await apply({ op: 'updateDrawings', changes: shapes.map((id) => ({ id, ...arg })) });
          return;
        }
        case 'drawingSize': {
          // The Size boxes: a picture keeps its proportions, as Word's "Lock aspect ratio" does.
          const d = selectedDrawing;
          if (!d) return;
          const w = d.look?.widthPx ?? d.widthPx;
          const h = d.look?.heightPx ?? d.heightPx;
          const keep = d.kind === 'picture' || d.kind === 'group';
          const change = { id: d.id };
          if (arg.widthPx) { change.widthPx = arg.widthPx; change.heightPx = keep ? Math.round((arg.widthPx * h) / Math.max(1, w)) : h; }
          if (arg.heightPx) { change.heightPx = arg.heightPx; change.widthPx = keep ? Math.round((arg.heightPx * w) / Math.max(1, h)) : w; }
          await apply({ op: 'updateDrawings', changes: [change] });
          return;
        }
        case 'coverPage':
          // A title paragraph at the very front, on a page of its own.
          await apply(
            { op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } },
            { op: 'insertText', text: doc?.name?.replace(/\.[^.]+$/, '') || t('common.title') },
            { op: 'splitParagraph' },
            { op: 'setSelection', anchor: { block: 0, offset: 0 }, focus: { block: 0, offset: 0 } },
            { op: 'setParagraphFormat', delta: { styleId: 'Title', align: 'center' } },
            { op: 'setSelection', anchor: { block: 1, offset: 0 }, focus: { block: 1, offset: 0 } },
            { op: 'insertPageBreak' }
          );
          return;
        case 'blankPage':
          await apply({ op: 'insertPageBreak' }, { op: 'insertPageBreak' });
          return;
        case 'tableOfContents': {
          const headings = blocks.filter((b) => (b.headingLevel ?? (Number(/^Heading([1-9])$/.exec(b.style || '')?.[1]) || 9)) <= 3 && (b.text || '').trim());
          if (!headings.length) return toast(t('word.no-headings-yet'), { ms: 6000 });
          const pages = headingPages(headings);
          await apply({ op: 'insertTableOfContents', pages });
          toast(tn(headings.length, 'word.table-contents-inserted'), { ms: 6000 });
          return;
        }
        case 'updateTableOfContents': {
          if (!model?.tableOfContents) return toast(t('word.no-table-contents'), { ms: 4000 });
          const headings = blocks.filter((b) => (b.headingLevel ?? (Number(/^Heading([1-9])$/.exec(b.style || '')?.[1]) || 9)) <= 3 && (b.text || '').trim());
          const pages = headingPages(headings);
          await apply({ op: 'updateTableOfContents', pages });
          toast(t('word.table-contents-updated'), { ms: 4000 });
          return;
        }
        case 'removeTableOfContents': {
          if (!model?.tableOfContents) return;
          await apply({ op: 'removeTableOfContents' });
          return;
        }
        case 'equation': {
          // Insert → Equation. A paragraph with nothing in it takes a display
          // equation, on a line of its own; one with words takes it inline,
          // in the words — Word's own rule. A pick from the built-in gallery
          // goes straight in; otherwise the editor opens.
          const here = blocks[sel?.focus?.block ?? 0];
          const display = !here || (here.text || '').replace(/\s/g, '') === '';
          if (arg?.linear) {
            await apply({ op: 'insertEquation', linear: arg.linear, display });
            return;
          }
          setEquation({ initial: '', display, editing: false });
          return;
        }
        case 'editEquation': {
          // An equation opened again — a double-click, or Enter on a selected
          // one: the editor holds its linear form, and OK replaces it.
          const b = blocks[arg?.block];
          let o = 0;
          const run = (b?.runs || []).find((r) => { const hit = o === arg.at && r.math; o += (r.text || '').length; return hit; });
          if (!run) return;
          setEquation({ initial: run.math.linear || '', display: Boolean(run.math.display), editing: true, block: arg.block, offset: arg.at });
          return;
        }
        case 'insertNote':
          setNoteDialog({ kind: arg === 'endnote' ? 'endnote' : 'footnote' });
          return;
        case 'editNote':
          setNoteDialog(arg);
          return;
        case 'nextNote': {
          // The next paragraph carrying a footnote or endnote reference — the
          // references are in body order, so the notes are too.
          const list = blocks.filter((b) => (b.runs || []).some((r) => r.noteRef)).map((b) => b.index);
          if (!list.length) return toast(t('word.no-footnotes-document'), { ms: 4000 });
          const next = arg > 0 ? list.find((n) => n > at) ?? list[0] : [...list].reverse().find((n) => n < at) ?? list[list.length - 1];
          await apply({ op: 'setSelection', anchor: { block: next, offset: 0 }, focus: { block: next, offset: 0 } });
          pageRef.current?.querySelector(`[data-block="${next}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          return;
        }
        case 'showNotes': {
          const notes = pageRef.current?.querySelector('.wd-pagenotes .wd-notes, .wd-notes:not(.wd-notes-measure)');
          if (!notes) return toast(t('word.no-footnotes-document'), { ms: 4000 });
          notes.scrollIntoView({ block: 'start', behavior: 'smooth' });
          return;
        }
        // Review → Delete: the comment on the caret's paragraph, as Word
        // deletes the one at the selection; 'all' every comment in the
        // document; an id, the one picked in the Comments list. Replies go
        // with the comment they answer.
        case 'deleteComment': {
          const all = model?.comments || [];
          const ids = arg === 'all' ? all.map((c) => c.id)
            : arg != null ? [arg]
            : all.filter((c) => c.blockIndex === at).map((c) => c.id);
          if (!ids.length) return toast(t('word.put-caret-paragraph'), { ms: 4500 });
          const next = await apply({ op: 'deleteComments', ids });
          const gone = next?.opResult ?? 0;
          if (gone) toast(tn(gone, 'word.comment-deleted'), { tone: 'good', ms: 2500 });
          return;
        }
        case 'comment': {
          const list = (model?.comments || []).map((c) => c.blockIndex).filter((n) => Number.isFinite(n)).sort((a, b) => a - b);
          if (!list.length) return;
          const next = arg > 0 ? list.find((n) => n > at) ?? list[0] : [...list].reverse().find((n) => n < at) ?? list[list.length - 1];
          await apply({ op: 'setSelection', anchor: { block: next, offset: 0 }, focus: { block: next, offset: 0 } });
          pageRef.current?.querySelector(`[data-block="${next}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          return;
        }
        case 'goto': {
          await apply({ op: 'setSelection', anchor: { block: arg, offset: 0 }, focus: { block: arg, offset: 0 } });
          pageRef.current?.querySelector(`[data-block="${arg}"]`)?.scrollIntoView({ block: 'start', behavior: 'smooth' });
          return;
        }
        case 'restrictPane':
          patchView((v) => ({ restrict: arg ?? !v.restrict }));
          return;
        case 'nextRegion': {
          // Find Next Region I Can Edit: the region after the caret, or
          // the first, selected whole as Word selects it.
          const regions = [...(model?.protection?.regions || [])].sort((x, y) => x.from - y.from);
          if (!regions.length) return;
          const r = regions.find((x) => x.from > at) || regions[0];
          const end = blocks[r.to];
          const length = (end?.text ?? (end?.runs || []).map((run) => run.text).join('')).length;
          await apply({ op: 'setSelection', anchor: { block: r.from, offset: 0 }, focus: { block: r.to, offset: length } });
          pageRef.current?.querySelector(`[data-block="${r.from}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          return;
        }
        case 'toggleTrackChanges': {
          if (model?.protection?.lockedTracking) {
            toast(t('word.track-changes-stays'), { ms: 4500 });
            return;
          }
          const next = await apply({ op: 'toggleTrackChanges', on: !model?.trackRevisions });
          if (next && !model?.trackRevisions) toast(t('word.track-changes-typing'), { ms: 5000 });
          return;
        }
        case 'markupMode':
          // A view preference only — never saved in the file (see view.js).
          patchView({ markupMode: arg });
          return;
        case 'acceptChanges':
          await apply({ op: 'acceptChanges', all: arg === 'all' });
          return;
        case 'rejectChanges':
          await apply({ op: 'rejectChanges', all: arg === 'all' });
          return;
        case 'nextChange': {
          // The engine selects the next change itself, one change at a time,
          // so This Change acts on it; the page shows it selected.
          if (!blocks.some((b) => b.tracked)) return toast(t('word.no-tracked-changes'), { ms: 4000 });
          // Pressed again before the change it selected is painted, the page
          // still shows the caret from before; sent, Next would find that
          // same change again (07.0250, 2.26.0 record 1).
          const answer = await apply(...caretAhead(), { op: 'nextChange', direction: arg > 0 ? 1 : -1 });
          const next = answer?.result?.block ?? answer?.model?.selection?.focus?.block ?? answer?.patch?.selection?.focus?.block ?? null;
          if (next != null) pageRef.current?.querySelector(`[data-block="${next}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          return;
        }
        default:
          return;
      }
    },
    [model, view, apply, caretAhead, shell, toast, doc, patchView, picked, headingPages, geom, geo, editingBox, selectedDrawing, drawnBox, paragraphTop, paragraphAt, offsetsFor, ink, paged, blockLayout]
  );
  // An embedded document double-clicked on the page (Insert → Object) opens in its own app.
  useEffect(() => {
    const el = pageRef.current;
    if (!el) return undefined;
    const open = (e) => act('openObject', e.detail || null);
    el.addEventListener('wd-open-object', open);
    return () => el.removeEventListener('wd-open-object', open);
  }, [act, busy, model === null]);
  // A QR Code double-clicked on the page opens its dialog again.
  useEffect(() => {
    const el = pageRef.current;
    if (!el) return undefined;
    const open = (e) => act('qrcode', e.detail || null);
    el.addEventListener('wd-edit-qr', open);
    return () => el.removeEventListener('wd-edit-qr', open);
  }, [act, busy, model === null]);
  actRef.current = act;

  // A contextual tab goes when what it formats is no longer selected.
  useEffect(() => {
    if ((tab === 'shapeFormat' || tab === 'pictureFormat') && !selectedDrawing && !picked?.ids?.length) setTab('home');
    if ((tab === 'tableLayout' || tab === 'tableDesign') && !tableAt) setTab('home');
  }, [tab, selectedDrawing, picked, tableAt]);

  /** Stop Protection: the whole model back, or the dialog told the password was wrong. */
  const stopProtection = useCallback(
    async (password) => {
      if (!doc) return;
      try {
        const next = await shell.doc.apply({ id: doc.id, ops: [{ op: 'stopProtection', password }], delta: false });
        setDoc(next);
        if (next.model) setModel(next.model);
        setUnprotecting(null);
        toast(t('word.protection-is-off'), { tone: 'good' });
      } catch (err) {
        const said = String(err?.message || err);
        // Decided by the engine's own English, which an Urdu window shows translated.
        if (/password is not right/i.test(String(err?.original || said))) setUnprotecting({ error: t('common.password-not-right') });
        else toast(said, { tone: 'bad' });
      }
    },
    [doc, shell, toast]
  );

  // Restrict Editing's regions on the page: a yellow wash and brackets on
  // the paragraphs Everyone may edit, as Word marks them. Classes set after
  // each render, since a region changes no paragraph's own drawing.
  const permMarked = useRef(false);
  useLayoutEffect(() => {
    const page = pageRef.current;
    if (!page) return;
    const p = model?.protection;
    const regions = p?.regions || [];
    page.classList.toggle('wd-locked', Boolean(p?.enforced && p.edit !== 'trackedChanges' && p.edit !== 'none'));
    if (!regions.length && !permMarked.current) return;
    const show = regions.length > 0 && view.restrictHighlight !== false;
    page.classList.toggle('wd-perm-show', show);
    for (const el of page.querySelectorAll('.wd-block[data-block]')) {
      const i = Number(el.dataset.block);
      const r = regions.find((x) => i >= x.from && i <= x.to);
      el.classList.toggle('wd-perm', Boolean(r));
      el.classList.toggle('wd-perm-first', Boolean(r) && i === r.from && el.dataset.part !== '1');
      el.classList.toggle('wd-perm-last', Boolean(r) && i === r.to && (el.dataset.part === undefined || el.dataset.part === '1'));
    }
    permMarked.current = regions.length > 0;
  });

  // Mailings: envelopes and labels (word/envelopes.js), and the merge's
  // verbs and dialogs (word/mailings.js), which the first join.
  const readSelection = useCallback(() => window.getSelection()?.toString() || '', []);
  const envelopes = useEnvelopesLabels({ shell, doc, model, apply, toast, selectionText: readSelection });
  const mailings = useMailings({ shell, doc, model, apply, toast, extra: envelopes.extra });
  // Review → Check Accessibility and Spelling (word/review.js).
  const review = useWordReview({ shell, doc, model, apply, toast, pageRef, setPicked, view, patchView, menu });
  reviewRef.current = review;
  // Developer → content controls and legacy form fields (word/forms.js).
  const forms = useWordForms({ shell, model, apply, toast, pageRef, view, patchView });
  // Review → Redact (redact.js): the page's words and pictures as the marks find them.
  const redactAdapter = useMemo(() => ({
    pageRoot: () => pageRef.current,
    selectionText: () => window.getSelection()?.toString() || '',
    pictureEls: () => [...(pageRef.current?.querySelectorAll('img.wd-image') || [])],
    pictureAt: (el) => {
      const block = Number(el.closest('[data-block]')?.dataset.block);
      const image = model?.blocks?.[block]?.images?.[Number(el.dataset.image)];
      if (!image?.part || !image.href) return null;
      return { part: image.part, href: image.href, type: image.href.slice(5, image.href.indexOf(';')), name: image.name || image.part.split('/').pop() };
    },
    version: model,
  }), [model]);
  const redaction = useRedaction({ app: 'word', shell, doc, toast, adapter: redactAdapter });
  // References → Citations & Bibliography (word/references.js).
  const references = useReferences({ shell, doc, model, apply, toast, layout: blockLayout, patchView });
  // Insert → Quick Parts: the building block galleries, kept by the suite.
  const blocks = useBuildingBlocks({ shell, apply, toast });

  const commands = useMemo(
    () => ({
      'file.new': { label: t('common.new'), icon: 'new', key: 'Mod+N', run: () => shell.win.create({ app: 'word' }) },
      'file.open': { label: t('common.open-2'), icon: 'open', key: 'Mod+O', run: openFile },
      'file.save': { label: t('common.save'), icon: 'save', key: 'Mod+S', global: true, run: () => save(false) },
      // Page numbers, dates and file names in the body are worked out again
      // first, as Word does before it prints.
      'file.print': { label: t('common.print-2'), icon: 'print', key: 'Mod+P', global: true, run: async () => { await references.beforePrint(); setDialog('print'); } },
      'file.saveAs': { label: t('common.save-as-4'), icon: 'save', key: 'Mod+Shift+S', global: true, run: () => save(true) },
      'file.pdf': { label: t('common.export-as-pdf'), icon: 'pdf', run: () => exportAs('pdf') },
      'edit.undo': { label: t('common.undo'), icon: 'undo', key: 'Mod+Z', global: true, run: async () => { const n = await shell.doc.undo({ id: doc.id }); setDoc(n); setModel(n.model); } },
      'edit.redo': { label: t('common.redo'), icon: 'redo', key: 'Mod+Y', global: true, run: async () => { const n = await shell.doc.redo({ id: doc.id }); setDoc(n); setModel(n.model); } },
      'edit.cut': { label: t('common.cut'), icon: 'cut', when: () => holdsSelection() && mayChange(), run: () => document.execCommand('cut') },
      'edit.copy': { label: t('common.copy'), icon: 'copy', when: holdsSelection, run: () => document.execCommand('copy') },
      'edit.paste': { label: t('common.paste'), icon: 'paste', when: mayChange, run: pasteWords },
      'edit.pasteText': { label: t('word.paste-text-only'), icon: 'paste', key: 'Mod+Shift+V', global: true, when: () => mayChange() && !document.activeElement?.closest?.('input, textarea, .wd-cc'), run: pasteTextOnly },
      'edit.find': { label: t('word.find-and-replace'), icon: 'find', key: 'Mod+F', global: true, run: () => setFind({ find: '', replace: '' }) },
      'format.bold': { label: t('common.bold'), icon: 'bold', key: 'Mod+B', global: true, run: () => apply({ op: 'toggleFormat', tag: 'bold' }) },
      'format.italic': { label: t('common.italic'), icon: 'italic', key: 'Mod+I', global: true, run: () => apply({ op: 'toggleFormat', tag: 'italic' }) },
      'format.underline': { label: t('common.underline'), icon: 'underline', key: 'Mod+U', global: true, run: () => apply({ op: 'toggleFormat', tag: 'underline' }) },
      // Word's alignment keys, the ones the buttons' tooltips name.
      'format.alignLeft': { label: t('common.align-left-2'), icon: 'alignLeft', key: 'Mod+L', global: true, run: () => apply({ op: 'setParagraphFormat', delta: { align: 'left' } }) },
      'format.alignCenter': { label: t('common.centre'), icon: 'alignCenter', key: 'Mod+E', global: true, run: () => apply({ op: 'setParagraphFormat', delta: { align: 'center' } }) },
      'format.alignRight': { label: t('common.align-right-2'), icon: 'alignRight', key: 'Mod+R', global: true, run: () => apply({ op: 'setParagraphFormat', delta: { align: 'right' } }) },
      'format.justify': { label: t('common.justify'), icon: 'alignJustify', key: 'Mod+J', global: true, run: () => apply({ op: 'setParagraphFormat', delta: { align: 'both' } }) },
      'format.clear': { label: t('common.clear-formatting'), icon: 'close', run: () => apply({ op: 'clearFormat' }) },
      'insert.table': { label: t('common.table'), icon: 'table', run: () => apply({ op: 'insertTable', rows: 3, cols: 3 }) },
      'insert.break': { label: t('word.page-break'), icon: 'file', run: () => apply({ op: 'insertPageBreak' }) },
      'insert.image': { label: t('common.picture-3'), icon: 'picture', run: () => insertPictureRef.current?.() },
      // References → Update Fields, or F9: every REF's words refreshed from
      // its bookmark. The count comes back as `opResult` (documents.js's
      // `apply`), which is the only way this toast can say how many.
      // References → Mark Entry, Word's own shortcut.
      'references.markEntry': { label: t('word.mark-entry'), icon: 'flag', key: 'Alt+Shift+X', global: true, run: () => references.act('markEntry') },
      // References → Mark Citation, Word's own shortcut.
      'references.markCitation': { label: t('word.mark-citation'), icon: 'flag', key: 'Alt+Shift+I', global: true, run: () => references.act('markCitation') },
      'field.update': {
        label: t('word.update'), icon: 'refresh', key: 'F9', global: true,
        run: async () => {
          // A table of contents is a field too (see `Document#refreshRefFields`);
          // updateFields runs first so its numeric count — the only thing
          // `opResult` carries back — is not shadowed by the second op's `this`.
          const ops = [{ op: 'updateFields' }];
          if (model?.tableOfContents) ops.push({ op: 'updateTableOfContents' });
          // The index, tables of figures and fields in the body too, with the
          // pages as this window lays them.
          const refs = model?.references;
          if (refs?.index || refs?.figures?.length || refs?.toa?.length || refs?.docFields) ops.push({ op: 'refreshReferences', ...references.fieldContext() });
          const next = await apply(...ops);
          if (!next) return;
          const n = next.opResult ?? 0;
          toast(tn(n, 'word.count-field-updated'), { tone: 'good' });
        },
      },
    }),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [doc, apply, save, openFile, exportAs, shell, toast, model]
  );

  useCommands(commands, [doc, model]);
  // Ctrl and the wheel over the page, Ctrl+Plus, Ctrl+Minus and Ctrl+0: the
  // page's own zoom, as the slider sets it, the point under the pointer kept.
  useWheelZoom({ shell, zoom: view.zoom ?? 1, setZoom: (z) => patchView({ zoom: z }), min: 0.3, max: 3, area: '.wd-scroll', target: '.wd-page' });

  const align = (value) => apply({ op: 'setParagraphFormat', delta: { align: value } });
  const setStyle = (style) => apply({ op: 'setParagraphFormat', delta: { style: style || null } });

  if (startPage) {
    return (
      <AppFrame app={app} shell={shell} title={APPS.word.short} menu={appMenu}>
        <StartPage shell={shell} app="word" />
        <style>{START_PAGE_CSS}</style>
      </AppFrame>
    );
  }

  if (error) {
    return (
      <AppFrame app={app} shell={shell} title={APPS.word.short} menu={appMenu}>
        <Empty icon={lockedOut ? 'lock' : 'word'} title={lockedOut ? t('word.document-password') : t('common.file-could-not')} action={lockedOut ? <LockedAction /> : null}>{error}</Empty>
      </AppFrame>
    );
  }

  return (
    <FormsContext.Provider value={forms.ctx}>
    <AppFrame
      app={app}
      shell={shell}
      title={doc?.name || APPS.word.short}
      subtitle={doc?.converted ? t('common.from-format', { format: doc.converted.from.toUpperCase() }) : null}
      dirty={doc?.dirty}
      menu={appMenu}
      ribbon={
        <WordRibbon
          edits={edits}
          ink={ink}
          table={tableAt}
          tab={tab}
          setTab={setTab}
          doc={doc}
          model={model}
          dispatch={apply}
          commands={commands}
          shell={shell}
          menu={menu}
          save={save}
          openFile={openFile}
          exportAs={exportAs}
          openDialog={openDialog}
          modifyStyle={setStyleDialog}
          insertPicture={insertPicture}
          act={act}
          view={view}
          picked={picked}
          drawing={selectedDrawing}
          mailings={mailings}
          review={review}
          forms={forms}
          redaction={redaction}
          references={references}
          blocks={blocks}
        />
      }
      status={
        <>
          <span>{shownPath(doc?.path) || t('common.not-saved-yet')}</span>
          <TemplateHelp shell={shell} />
          <Spacer />
          {paged ? <Chip>{t('word.page-page-total', { page: pages.at, total: pages.count })}</Chip> : null}
          {multiColumn ? (
            <span className="wd-columns-chip">
              <Chip title={t('word.one-flow-screen')}>{tn(columnBoxes.length, 'word.count-column-laid')}</Chip>
            </span>
          ) : null}
          {model?.mailMerge?.type ? (
            <Chip title={t('word.mailings-kind-mail')}>{mergeChip(model.mailMerge)}</Chip>
          ) : null}
          {review.status}
          <Chip>{tn(model?.wordCount ?? 0, 'common.count-word')}</Chip>
          <Chip>{tn(model?.characterCount ?? 0, 'word.count-character')}</Chip>
          <Chip>{tn(model?.blocks?.length ?? 0, 'word.count-paragraph')}</Chip>
          {/* Down to 30%, where pages stand three and more across as in Word. */}
          <ZoomSlider value={view.zoom ?? 1} min={0.3} onChange={(v) => act('zoom', v)} onReset={() => act('zoom', 1)} />
        </>
      }
    >
      {busy || !model ? (
        <div style={{ flex: 1, display: 'grid', placeItems: 'center' }}>
          <Spinner style={{ width: 22, height: 22 }} />
        </div>
      ) : (
        <div className={`wd mode-${view.mode || 'print'}${view.focus ? ' focus' : ''}${view.navigation || view.restrict ? ' wd-side' : ''}${view.immersive ? ` immersive ir-${view.immersive.colour}${view.immersive.spacing ? ' ir-spacing' : ''}${view.immersive.syllables ? ' ir-syllables' : ''}` : ''}`}>
          <style>{CSS}</style>
          <style>{RESTRICT_CSS}</style>
          <style>{EQUATION_CSS}</style>
          <style>{DRAWING_CSS}</style>
          <style>{SPLIT_CSS}</style>
          {view.navigation ? (
            <NavigationPane blocks={model.blocks} at={model.selection?.focus?.block ?? -1} onGo={(i) => act('goto', i)} onClose={() => act('toggleNavigation')} />
          ) : null}
          <div className="wd-splits" style={view.split ? { '--split': `${Math.round((view.splitAt ?? 0.5) * 100)}%` } : undefined}>
          {/* A strip over the page's own column: as a child of the row it stood as a column beside the page. */}
          {view.reading ? <ReadAloudBar shell={shell} reader={reader()} state={readState} onClose={() => act('readAloud')} /> : null}
          <div className={`wd-scroll${view.split ? ' split-top' : ''}${grid ? ' wd-grid' : ''}${grid?.side ? ' wd-side' : ''}`}>
            {view.immersive?.focus ? <LineFocus lines={view.immersive.focus} page={pageRef} /> : null}
            {view.ruler ? (
              <Ruler
                section={section}
                zoom={view.zoom ?? 1}
                page={pageRef}
                model={model}
                at={at}
                tableId={tableAt?.id ?? null}
                gridPx={tableAt?.gridPx ?? null}
                onParagraph={(delta) => apply({ op: 'setParagraphFormat', delta })}
                onMargin={(side, px) => apply({ op: 'setPageSetup', spec: { margins: { [side]: Math.round(px * 15) } } })}
                onColumn={resizeColumn}
                // With pages side by side, over the page the caret is on.
                across={grid ? { x: grid.places[Math.min(grid.count, Math.max(1, pages.at || 1)) - 1]?.x || 0, width: grid.width } : null}
              />
            ) : null}
            <div
              className={`wd-page${view.drawBox ? ' drawing-box' : ''}${view.gridlines ? ' gridlines' : ''}${view.noTableGridlines ? ' wd-no-table-gridlines' : ''}${view.tableDraw ? ' wd-table-' + view.tableDraw : ''}${view.marks ? ' marks' : ''}${paged ? ' paged' : ''}${mailings.highlight ? ' wd-mm-hl' : ''}${model.mailMerge?.preview ? ' wd-mm-preview' : ''}`}
              ref={pageRef}
              role="textbox"
              aria-multiline="true"
              tabIndex={0}
              aria-label={doc?.name || APPS.word.short}
              // Immersive Reader is for reading: the words are not edited there, as in Word.
              contentEditable={!view.immersive}
              suppressContentEditableWarning
              data-f6-home=""
              spellCheck={view.spell !== false}
              onMouseDown={(e) => {
                // A press in the page puts the caret where the person wants it: no longer the reader's sentence.
                readMark.current = false;
                // A press on an equation selects it whole — the one character
                // it is — so Delete, Backspace, typing and copy all act on
                // the equation, and a second press opens it in the editor.
                const host = e.button === 0 ? e.target.closest?.('.wd-math') : null;
                if (!host) return;
                const blockEl = host.closest('[data-block]');
                const at = Number(host.dataset.at);
                if (!blockEl || !Number.isFinite(at)) return;
                e.preventDefault();
                const block = Number(blockEl.dataset.block);
                pageRef.current?.focus({ preventScroll: true });
                const range = document.createRange();
                range.setStartBefore(host);
                range.setEndAfter(host);
                const sel = window.getSelection();
                sel.removeAllRanges();
                sel.addRange(range);
                apply({ op: 'setSelection', anchor: { block, offset: at }, focus: { block, offset: at + 1 } });
                if (e.detail >= 2) act('editEquation', { block, at });
              }}
              onMouseUp={(e) => {
                // A press on a picture or its handles is a pick, not a caret move;
                // one on an equation selected it already.
                if (pictureDrag.current || e.target.closest?.('.wd-handles, .wd-frames, .wd-image, .wd-math')) return;
                if (e.target.closest?.('.wd-drawing') && !e.target.closest?.('.wd-block')) return;
                // Ctrl+click (Cmd+click on a Mac) a REF field to go to the
                // bookmark it names — Word's own way into a cross-reference.
                const field = e.target.closest?.('.wd-field');
                if (field && (e.ctrlKey || e.metaKey) && field.dataset.name) {
                  apply({ op: 'gotoBookmark', name: field.dataset.name });
                  return;
                }
                // Ctrl+click a table of contents entry the same way — its
                // hyperlink points at the heading's own `_Toc` bookmark.
                const link = e.target.closest?.('.wd-link');
                if (link && (e.ctrlKey || e.metaKey) && link.dataset.link?.startsWith('#')) {
                  apply({ op: 'gotoBookmark', name: link.dataset.link.slice(1) });
                  return;
                }
                // A triple-click selects the paragraph, as in Word: the
                // browser's own selection runs on to the start of the next
                // one, which the page then shows highlighted as well.
                if (e.detail >= 3) {
                  const pos = currentPosition();
                  const block = pos?.anchor?.block ?? pos?.focus?.block;
                  const parts = block == null ? [] : [...(pageRef.current?.querySelectorAll(`[data-block="${block}"]`) || [])].filter((el) => !el.parentElement?.closest('[data-block]'));
                  const length = model?.blocks?.[block]?.text?.length;
                  if (parts.length && Number.isFinite(length)) {
                    const range = document.createRange();
                    range.setStart(parts[0], 0);
                    range.setEnd(parts[parts.length - 1], parts[parts.length - 1].childNodes.length);
                    const sel = window.getSelection();
                    sel.removeAllRanges();
                    sel.addRange(range);
                    setPicked(null);
                    apply({ op: 'setSelection', anchor: { block, offset: 0 }, focus: { block, offset: length } });
                    return;
                  }
                }
                syncSelection();
              }}
              onKeyDown={(e) => {
                // Read Aloud: Escape stops it, an arrow key makes the caret the person's own, and Tab,
                // which would type over the sentence being read, waits as the other keys do.
                if (view.reading) {
                  if (e.key === 'Escape') {
                    e.preventDefault();
                    act('readAloud');
                    return;
                  }
                  if (movesCaret(e.key)) readMark.current = false;
                  else if (e.key === 'Tab' && readMark.current) {
                    e.preventDefault();
                    return;
                  }
                }
                // Tab walks the form fields in a document protected for filling them in.
                if (forms.pageKey(e)) return;
                // Ctrl+A, as the ribbon's Select All: the engine selects the
                // body (or the text box the caret is in) and the page shows
                // what it chose. Left to the browser, the page showed all
                // of it selected while the engine kept the old caret, so a
                // colour, Bold or a size went to the caret and the selection
                // vanished. A table cell is no different: Word's Ctrl+A takes
                // the whole document from there too.
                if (selectAllKey(e) && !previewRef.current) {
                  e.preventDefault();
                  setPicked(null);
                  apply({ op: 'selectAll' });
                  return;
                }
                // Tab and Shift+Tab, as in Word: a list item's level, the next
                // or previous cell (a new row from the last), or a tab typed.
                // The page keeps the focus; F6 moves between the window's parts.
                if (e.key === 'Tab' && !e.ctrlKey && !e.altKey && !e.metaKey && !picked && !previewRef.current) {
                  e.preventDefault();
                  // Typed among letters still with the engine, by the same caret rule as they are.
                  apply(...caretAhead(), { op: 'tabCell', back: e.shiftKey });
                  return;
                }
                // A picked picture goes with Delete or Backspace — its block
                // with it when the block held nothing else.
                if ((e.key === 'Delete' || e.key === 'Backspace') && picked) {
                  e.preventDefault();
                  const target = picked;
                  setPicked(null);
                  const d = (model?.drawings || []).find((x) => x.id === target.ids?.[0]);
                  // By its id, whatever it is — a picture, a shape, a chart: a
                  // shape or chart sent as a picture was refused ("no picture
                  // in paragraph"), and a picture after a group was miscounted.
                  // One in the line goes with its paragraph when that held
                  // nothing else; anything floating goes on its own.
                  const inline = target.image != null && (!d || !d.anchored) && target.ids?.length === 1;
                  if (target.ids?.length) apply({ op: 'removeDrawing', ids: target.ids, inline });
                  else if (target.image != null) apply({ op: 'removeImage', block: target.block, image: target.image });
                  return;
                }
                if (e.key === 'Escape' && (picked || view.drawBox || view.tableDraw)) {
                  setPicked(null);
                  if (view.drawBox) patchView({ drawBox: false });
                  if (view.tableDraw) patchView({ tableDraw: null });
                  return;
                }
                // The arrow keys nudge a selected floating drawing, as in Word:
                // a little way, or a pixel with Ctrl.
                if (/^Arrow/.test(e.key) && picked?.ids?.length && !editingBox) {
                  const ds = (model?.drawings || []).filter((x) => picked.ids.includes(x.id) && x.anchored);
                  if (ds.length) {
                    e.preventDefault();
                    const step = e.ctrlKey ? 1 : 8;
                    const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
                    const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
                    act('nudge', { dx, dy });
                    return;
                  }
                }
                // Arrow keys and Home/End move the caret without an edit, so the
                // engine is told where it landed — after the browser has moved
                // it, which is why this waits a tick.
                if (/^(Arrow|Home|End|Page)/.test(e.key)) setTimeout(syncSelection, 0);
                // Alt+= — Word's own shortcut for a new equation.
                if (e.altKey && !e.ctrlKey && (e.key === '=' || e.code === 'Equal')) {
                  e.preventDefault();
                  act('equation');
                  return;
                }
                // Enter on a selected equation opens it, as Word does.
                const s = model?.selection;
                if (e.key === 'Enter' && s && !s.collapsed && s.from.block === s.to.block && s.to.offset - s.from.offset === 1) {
                  let o = 0;
                  const hit = (model.blocks[s.from.block]?.runs || []).some((r) => { const at = o; o += (r.text || '').length; return at === s.from.offset && r.math; });
                  if (hit) {
                    e.preventDefault();
                    act('editEquation', { block: s.from.block, at: s.from.offset });
                  }
                }
              }}
              onCopy={(e) => copyEquations(e, false)}
              onCut={(e) => copyEquations(e, true)}
              onPaste={(e) => {
                // A copy made in the suite that held equations: they come back
                // as themselves, not as their linear form.
                const data = e.clipboardData?.getData(CLIP_TYPE);
                if (!data) return;
                let lines = null;
                let token = null;
                try { ({ lines, token } = JSON.parse(data)); } catch { lines = null; }
                if (!Array.isArray(lines)) return;
                e.preventDefault();
                apply(...caretAhead(), { op: 'pasteRuns', lines, token });
              }}
              onContextMenu={async (e) => {
                e.preventDefault();
                const held = holdsSelection();
                const typing = mayChange();
                const words = typing && await pasteable(shell, { pictures: true });
                review.contextMenu(e, [
                ...editItems({
                  cut: held && typing ? () => commands['edit.cut'].run() : null,
                  copy: held ? () => commands['edit.copy'].run() : null,
                  paste: words ? () => commands['edit.paste'].run() : null,
                }),
                ...(words ? menuItems(commands, ['edit.pasteText']) : []),
                '-',
                ...menuItems(commands, ['edit.undo', 'edit.redo', '-', 'format.bold', 'format.italic', 'format.underline', '-', 'edit.find']),
                // In a table, what Word's right-click offers there: rows and columns in and out, cells merged and split.
                ...(tableAt ? [
                  '-',
                  { label: t('common.insert-row-above'), icon: 'rowAbove', run: () => apply({ op: 'tableOp', kind: 'insertRowAbove' }) },
                  { label: t('common.insert-row-below'), icon: 'rowBelow', run: () => apply({ op: 'tableOp', kind: 'insertRowBelow' }) },
                  { label: t('common.insert-column-left'), icon: 'colLeft', run: () => apply({ op: 'tableOp', kind: 'insertColumnLeft' }) },
                  { label: t('common.insert-column-right'), icon: 'colRight', run: () => apply({ op: 'tableOp', kind: 'insertColumnRight' }) },
                  { label: t('common.delete-row'), icon: 'minus', run: () => apply({ op: 'tableOp', kind: 'deleteRow' }) },
                  { label: t('common.delete-column'), icon: 'minus', run: () => apply({ op: 'tableOp', kind: 'deleteColumn' }) },
                  { label: t('common.merge-cells'), icon: 'mergeCells', run: async () => { if (await untrackedOk(shell, model, 'mergeCells')) apply({ op: 'tableOp', kind: 'mergeCells' }); } },
                  { label: t('word.split-cells'), icon: 'splitCells', run: async () => { if (await untrackedOk(shell, model, 'splitCell')) apply({ op: 'tableOp', kind: 'splitCell' }); } },
                ] : []),
                ]);
              }}
              style={{
                // View → Zoom: the page scaled on its own, the window's chrome left alone.
                zoom: view.zoom && Math.abs(view.zoom - 1) > 0.001 ? view.zoom : undefined,
                // The document's own base font, from its stylesheet's defaults.
                fontFamily: model.resolvedStyles?.['*default*']?.fontName || undefined,
                fontSize: model.resolvedStyles?.['*default*']?.sizePx ? `${model.resolvedStyles['*default*'].sizePx}px` : undefined,
                width: section ? Math.round(section.widthPx) : 794,
                minHeight: paged ? pageTopOf(geo, pages.count - 1) + pageHeightOf(geo, pages.count - 1) : section ? Math.round(section.heightPx) : 1123,
                // Pages side by side: the rows' height, the flow below it
                // drawn up into the rows, and room at the right for the
                // pages beside the first, so the rows are centred as one.
                ...(grid ? { height: grid.height, minHeight: 0, marginRight: grid.width - pageW } : {}),
                // An envelope in front starts the page at the envelope's own top margin.
                paddingTop: paged && geo?.first ? geo.first.top : section?.margins.top ?? 96,
                // In print layout the single flow is laid as wide as the
                // FIRST column only — see the note above `columnBoxes` — by
                // padding out the rest of the page on the right; the real
                // right margin is folded into that padding.
                paddingRight: paged && multiColumn
                  ? Math.round(section.widthPx - section.margins.left - columnBoxes[0].widthPx)
                  : section?.margins.right ?? 96,
                paddingBottom: section?.margins.bottom ?? 96,
                paddingLeft: section?.margins.left ?? 96,
                // The page colour, on the page itself when the flow is one sheet;
                // in print layout the sheets behind the flow carry it.
                background: !paged && section?.background ? section.background : undefined,
                // Outside print layout the flow is one box with no page
                // edges to break at, so the browser is asked to flow it into
                // columns itself, the way any web page's `column-count` does.
                ...(!paged && multiColumn ? {
                  columnCount: columnBoxes.length,
                  columnGap: (section.columns?.spacePx ?? 36),
                  columnRule: section.columns?.separator ? '0.5pt solid #808080' : 'none',
                } : {}),
                // The bands read the margins too, to line up with the body.
                '--wd-margin-left': `${section?.margins.left ?? 96}px`,
                '--wd-margin-right': `${section?.margins.right ?? 96}px`,
                // View → Immersive Reader: a column of its own width, no page
                // edges, and room above and below for line focus to reach the
                // first line and the last.
                ...(view.immersive ? {
                  width: IR_COLUMN[view.immersive.width] || IR_COLUMN.moderate,
                  minHeight: 0,
                  columnCount: undefined,
                  paddingLeft: 40,
                  paddingRight: 40,
                  paddingTop: view.immersive.focus ? '42vh' : 40,
                  paddingBottom: view.immersive.focus ? '42vh' : 40,
                  background: undefined,
                } : {}),
              }}
            >
              {/*
                The sheets, behind the flow — one per page the layout pass
                counted — and on each the watermark, the header and the footer
                that page calls for, its page number resolved.
              */}
              {/* Draw: the pen surface over the pages while a pen, the Eraser or the Lasso is in hand; the Ruler on its own otherwise. */}
              {paged && (ink.tool || ink.ruler) ? (
                <div className="wd-ink-host" contentEditable={false} suppressContentEditableWarning>
                  <style>{INK_CSS}</style>
                  {ink.tool ? (
                    <InkSurface
                      size={{ width: pageRef.current?.offsetWidth || 816, height: pageRef.current?.offsetHeight || 1056 }}
                      tool={ink.tool}
                      pen={ink.pens.find((p) => p.id === ink.penId) || ink.pens[0]}
                      ruler={ink.ruler}
                      onRuler={(ruler) => setInk((v) => ({ ...v, ruler }))}
                      touch={ink.touch}
                      shapes={(() => {
                        const host = pageRef.current;
                        if (!host || ink.tool !== 'lasso') return [];
                        const r = host.getBoundingClientRect();
                        const k = r.width / (host.offsetWidth || 1);
                        return [...host.querySelectorAll('.wd-drawing')].map((n) => {
                          const b = n.getBoundingClientRect();
                          return { id: n.dataset.drawing, kind: 'shape', name: n.getAttribute('alt') || '', geometry: { x: (b.left - r.left) / k, y: (b.top - r.top) / k, w: b.width / k, h: b.height / k } };
                        });
                      })()}
                      hit={(el) => { const n = el.closest?.('.wd-drawing'); return n && /^Ink \d+$/.test(n.getAttribute('alt') || '') ? { id: n.dataset.drawing, node: n } : null; }}
                      onStroke={(points) => act('inkStroke', { points })}
                      onErase={(ids) => apply({ op: 'removeDrawing', ids: ids.map(Number) })}
                      onLasso={(found) => { const ids = found.map(Number); if (ids.length) setPicked({ block: null, image: null, id: ids[0], kind: 'shape', ids }); setInk((v) => ({ ...v, tool: null })); }}
                    />
                  ) : <RulerOverlay ruler={ink.ruler} size={{ width: pageRef.current?.offsetWidth || 816, height: pageRef.current?.offsetHeight || 1056 }} onChange={(ruler) => setInk((v) => ({ ...v, ruler }))} />}
                </div>
              ) : null}
              {paged
                ? Array.from({ length: pages.count }, (_, k) => (
                    <div key={`s${k}`} className={`wd-sheet${geo.first && k === 0 ? ' wd-envelope-sheet' : ''}`} contentEditable={false} aria-hidden="true" style={{ top: pageTopOf(geo, k), height: pageHeightOf(geo, k), ...(geo.first && k === 0 ? { left: geo.first.left, width: geo.first.W, right: 'auto' } : {}), background: section?.background || undefined }}>
                      {view.gridlines && section?.margins ? <div className="wd-gridlines" style={{ top: section.margins.top, right: section.margins.right, bottom: section.margins.bottom, left: section.margins.left }} /> : null}
                    </div>
                  ))
                : null}
              {/* Around a flow the watermark rides the one page; print layout puts it on every sheet below. */}
              {!paged && model.bands?.watermark ? <Watermark mark={model.bands.watermark} top={0} height={section?.heightPx ?? 1123} section={section} /> : null}
              {/* Line numbers, down the left margin, beside the lines the browser drew. */}
              {lineNos?.length ? (
                <div className="wd-linenos" contentEditable={false} aria-hidden="true" style={{ left: Math.max(0, (section?.margins.left ?? 96) - (section?.lineNumbers?.distancePx ?? 24) - 28) }}>
                  {lineNos.map((l) => <span key={`${l.n}-${l.top}`} style={{ top: l.top, height: l.height, lineHeight: `${l.height}px` }}>{l.n}</span>)}
                </div>
              ) : null}
              {/* The page borders: a frame on each sheet, or one around the flow. */}
              {section?.pageBorders
                ? (paged ? Array.from({ length: pages.count }, (_, k) => k) : [null]).map((k) => (
                    <div
                      key={`pb${k ?? 'flow'}`}
                      className="wd-pgborders"
                      contentEditable={false}
                      aria-hidden="true"
                      style={geo?.first && k === 0 ? { display: 'none' } : pageBordersStyle(section, k === null ? null : { top: pageTopOf(geo, k), height: pageHeightOf(geo, k) })}
                    />
                  ))
                : null}
              {paged
                ? Array.from({ length: pages.count }, (_, k) => (
                    <React.Fragment key={`b${k}`}>
                      {model.bands?.watermark && !(geo.first && k === 0) ? <Watermark mark={model.bands.watermark} top={pageTopOf(geo, k)} height={geo.H} section={section} /> : null}
                      {/* An envelope has no header or footer, and is not counted: the letter starts at page 1. */}
                      {geo.first && k === 0 ? null : <Band kind="header" bands={model.bands} section={section} page={k + 1 - (geo.first ? 1 : 0)} of={pages.count - (geo.first ? 1 : 0)} top={pageTopOf(geo, k)} height={pageHeightOf(geo, k)} onEdit={() => setDialog('header')} />}
                      {geo.first && k === 0 ? null : <Band kind="footer" bands={model.bands} section={section} page={k + 1 - (geo.first ? 1 : 0)} of={pages.count - (geo.first ? 1 : 0)} top={pageTopOf(geo, k)} height={pageHeightOf(geo, k)} onEdit={() => setDialog('footer')} />}
                      <PageNotes notes={model.footnotes} at={pages.notes} page={k} top={pageTopOf(geo, k) + geo.top} height={geo.H - geo.top - geo.bottom} styles={model.resolvedStyles} onEdit={(note) => act('editNote', { kind: 'footnote', id: note.id, initial: noteWords(note) })} />
                    </React.Fragment>
                  ))
                : null}
              {/* Drawings behind the words: over the sheets, under every paragraph. */}
              <DrawingLayer layer="behind" blocks={model.blocks} g={geom} anchors={anchors} geo={paged ? geo : null} pickedIds={picked?.ids} kidsOf={kidsOf} renderBlock={renderBlock} renderLite={renderLite} />
              {flowItems.slice(0, mounted).map((item) =>
                item.table ? (
                  <TableGroup key={`t${item.table.id}`} table={item.table} labels={model.listLabels} styles={model.resolvedStyles} tsplit={pages.tableSplits[item.table.id] || null} />
                ) : (
                  <Block
                    key={item.index} block={item} labels={model.listLabels} styles={model.resolvedStyles} split={item.frame ? null : pages.splits[item.index] || null}
                    pickedImage={picked?.block === item.index && !picked?.ids?.length ? picked.image : null} inner={inner} markupMode={view.markupMode || 'simple'} place={placeOf(item, paged ? geo : null, pages.frames)}
                    g={geom} anchorAt={anchors[item.index] || null} kids={boxKids.get(item.index) || null} renderBlock={boxKids.has(item.index) ? renderBlock : null}
                    pickedIds={picked?.ids?.length && holdsAny(item, picked.ids) ? picked.ids : null}
                    hyph={item.noHyphens ? null : hyph}
                  />
                )
              )}
              {/* Drawings beside the words, over their room in their paragraphs. */}
              <DrawingLayer layer="beside" blocks={model.blocks} g={geom} anchors={anchors} geo={paged ? geo : null} pickedIds={picked?.ids} kidsOf={kidsOf} renderBlock={renderBlock} renderLite={renderLite} />
              {/* Drawings in front of the words: over every paragraph. */}
              <DrawingLayer layer="front" blocks={model.blocks} g={geom} anchors={anchors} geo={paged ? geo : null} pickedIds={picked?.ids} kidsOf={kidsOf} renderBlock={renderBlock} renderLite={renderLite} />
              {drawBox ? <div className="wd-drawbox" style={{ left: drawBox.left, top: drawBox.top, width: drawBox.width, height: drawBox.height }} /> : null}
              {mounted < flowItems.length ? <div className="wd-mounting" aria-hidden="true">{t('word.laying-out-percent', { percent: Math.round((mounted / flowItems.length) * 100) })}</div> : null}

              {picked?.ids?.length || editingBox != null ? (
                <DrawingFrame
                  page={pageRef}
                  ids={picked?.ids || []}
                  editingId={picked?.ids?.length ? null : editingBox}
                  drawings={model.drawings || []}
                  deps={[model, pages, anchors]}
                  zoom={view.zoom ?? 1}
                  onDrag={(on) => { pictureDrag.current = on; }}
                  onMove={moveDrawing}
                  onResize={resizeDrawing}
                  onRotate={(id, deg) => apply({ op: 'updateDrawings', changes: [{ id, rot: deg }] })}
                />
              ) : null}
              {tableAt ? <TableGrips page={pageRef} zoom={view.zoom ?? 1} model={model} pages={pages} tableId={tableAt.id} gridPx={tableAt.gridPx} onColumn={resizeColumn} onRow={resizeRow} onDrag={(on) => { pictureDrag.current = on; }} /> : null}
              {/*
                In print layout the footnotes are drawn on their pages (above);
                this copy is hidden and measured. In the other layouts it is
                the footnotes, under the body. Endnotes end the document.
              */}
              <Notes notes={model.footnotes} kind="footnotes" styles={model.resolvedStyles} measure={paged} onEdit={(note) => act('editNote', { kind: 'footnote', id: note.id, initial: noteWords(note) })} />
              <Notes notes={model.endnotes} kind="endnotes" styles={model.resolvedStyles} onEdit={(note) => act('editNote', { kind: 'endnote', id: note.id, initial: noteWords(note) })} />
            </div>
          </div>
          {view.split ? <SplitPane pageRef={pageRef} version={model} onGo={(i) => act('goto', i)} onResize={(at) => patchView({ splitAt: Math.round(at * 100) / 100 })} /> : null}
          </div>
          {redaction.pane ? (
            <Panel right width={320} resizable title={t('common.redact')} actions={<Button icon="close" title={t('common.close-the-pane')} onClick={() => redaction.setOpen(false)} />}>
              {redaction.pane}
            </Panel>
          ) : null}
          {review.pane ? (
            <Panel right width={300} resizable title={review.paneTitle} actions={<Button icon="close" title={t('common.close-the-pane')} onClick={review.close} />}>
              {review.paneNode}
            </Panel>
          ) : null}
          {view.selectionPane ? (
            <SelectionPane
              drawings={model.drawings || []}
              picked={picked?.ids || []}
              onPick={(id) => act('pickDrawing', { id })}
              onToggle={(id) => act('pickDrawing', { id, add: true })}
              act={act}
              onClose={() => act('selectionPane')}
            />
          ) : null}
          {view.restrict ? (
            <RestrictPane
              protection={model.protection}
              selection={{ from: Math.min(model.selection?.anchor?.block ?? 0, model.selection?.focus?.block ?? 0), to: Math.max(model.selection?.anchor?.block ?? 0, model.selection?.focus?.block ?? 0) }}
              highlight={view.restrictHighlight !== false}
              onHighlight={(on) => patchView({ restrictHighlight: on })}
              onPermission={(on) => apply({ op: 'setPermission', on })}
              onStart={(spec) => setEnforcing(spec)}
              onStop={() => (model.protection?.hasPassword ? setUnprotecting({ error: '' }) : stopProtection(''))}
              onFindNext={() => act('nextRegion')}
              onClose={() => patchView({ restrict: false })}
            />
          ) : null}
          {menu.node}
          {find ? (
            <FindPanel
              state={find}
              onChange={setFind}
              onClose={() => setFind(null)}
              onReplaceAll={async () => {
                await apply({ op: 'replaceAll', find: find.find, replace: find.replace });
                toast(t('word.replaced'), { tone: 'good' });
              }}
            />
          ) : null}
        </div>
      )}

      {dialog === 'link' ? (
        <LinkDialog
          current={model?.format?.link || null}
          selectedText={selectionText.current || null}
          onClose={() => setDialog(null)}
          onApply={async (url) => {
            await apply({ op: 'setLink', url });
            setDialog(null);
          }}
          onRemove={async () => {
            await apply({ op: 'setLink', url: null });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'table' ? (
        <TableDialog
          onClose={() => setDialog(null)}
          onInsert={async (spec) => {
            // The table goes in with the caret in its first cell; a header row
            // asked for repeats at the top of each page.
            await apply({ op: 'insertTable', rows: spec.rows, cols: spec.cols });
            if (spec.header) await apply({ op: 'tableOp', kind: 'headerRows', arg: { on: true } });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'tableProperties' && tableAt ? (() => {
        // What the dialog starts from: the caret's table, row and column as the model has them.
        const caret = model?.blocks?.[at] || {};
        const cm = (px) => (px == null ? null : Math.round((px / (96 / 2.54)) * 100) / 100);
        const w = caret.tableWidth;
        return (
          <TablePropertiesDialog
            current={{
              width: w ? (w.type === 'pct' ? { type: 'pct', value: Math.round(w.value / 50) } : w.type === 'dxa' ? { type: 'dxa', value: Math.round((w.value / 567) * 100) / 100 } : { type: 'auto', value: 0 }) : { type: 'auto', value: 0 },
              align: caret.tableLook?.align || 'left',
              rowHeightCm: caret.rowHeightPx ? cm(caret.rowHeightPx) : '',
              cantSplit: Boolean(caret.rowCantSplit),
              header: Boolean(caret.rowHeader),
              columnWidthCm: tableAt.gridPx?.[tableAt.col] ? cm(tableAt.gridPx[tableAt.col]) : '',
              alt: caret.tableAlt || null,
            }}
            onClose={() => setDialog(null)}
            onApply={async (change) => {
              const ops = [];
              if (change.width) ops.push({ op: 'tableOp', kind: 'tableWidth', arg: change.width });
              if (change.align) ops.push({ op: 'tableOp', kind: 'align', arg: { align: change.align } });
              if ('rowHeightTwips' in change) ops.push({ op: 'setTableRowHeight', table: Number(tableAt.id.slice(1)), row: tableAt.row, twips: change.rowHeightTwips });
              if ('cantSplit' in change) ops.push({ op: 'tableOp', kind: 'rowCantSplit', arg: { on: change.cantSplit } });
              if ('header' in change) ops.push({ op: 'tableOp', kind: 'headerRows', arg: { on: change.header } });
              if (change.columnWidthCm) ops.push({ op: 'tableOp', kind: 'columnWidth', arg: { cm: change.columnWidthCm } });
              if (change.alt) ops.push({ op: 'tableOp', kind: 'altText', arg: change.alt });
              if (ops.length) await apply(...ops);
              setDialog(null);
            }}
          />
        );
      })() : null}

      {dialog === 'print' && doc ? (
        <PrintDialog
          shell={shell}
          doc={doc}
          kind="doc"
          onApply={(ops) => apply(...ops)}
          onClose={() => setDialog(null)}
          onSaveAs={(options) => exportAs('pdf', options)}
        />
      ) : null}

      {dialog === 'smartart' ? (
        <>
          <style>{SMARTART_CSS}</style>
          <SmartArtDialog onClose={() => setDialog(null)} onInsert={(spec) => { setDialog(null); act('placeSmartArt', spec); }} />
        </>
      ) : null}
      {dialog === 'object' ? (
        <>
          <style>{OBJECT_CSS}</style>
          <ObjectDialog shell={shell} onClose={() => setDialog(null)} onInsert={(spec) => { setDialog(null); act('placeObject', spec); }} />
        </>
      ) : null}
      {dialog === 'compare' ? (
        <>
          <style>{COMPARE_CSS}</style>
          <CompareDialog
            shell={shell}
            current={doc?.path || null}
            onClose={() => setDialog(null)}
            onCompare={async (spec) => {
              setDialog(null);
              try {
                const made = await shell.doc.compare(spec);
                await shell.win.create({ app: 'word', query: { session: made.id } });
                toast(tn(made.changes, 'word.name-count-change', { name: made.name }), { tone: 'good' });
              } catch (err) {
                toast(err.message || String(err), { tone: 'bad', ms: 5000 });
              }
            }}
          />
        </>
      ) : null}
      {dialog === 'hyphenation' ? (
        <HyphenationDialog
          current={model?.hyphenation}
          onClose={() => setDialog(null)}
          onManual={() => act('hyphenation', 'manual')}
          onApply={async (spec) => {
            await apply({ op: 'setHyphenation', spec });
            setDialog(null);
          }}
        />
      ) : null}

      {manual ? (
        <ManualHyphenationDialog
          candidate={manual.candidate || null}
          onClose={() => setManual(null)}
          onNo={() => setManual((m) => ({ ...m, after: { block: m.candidate.block, offset: m.candidate.offset }, declined: [...m.declined, m.candidate.key], candidate: null }))}
          onYes={async (p) => {
            const c = manual.candidate;
            const at = { block: c.block, offset: c.offset + p };
            await apply({ op: 'setSelection', anchor: at, focus: at }, { op: 'insertText', text: '\u00AD' });
            setManual((m) => (m ? { ...m, after: { block: c.block, offset: c.offset + 1 }, candidate: null } : m));
          }}
        />
      ) : null}

      {dialog === 'defineList' ? (
        <DefineListDialog
          styles={(model?.styles || []).filter((s) => s.id !== '*default*')}
          onClose={() => setDialog(null)}
          onApply={async (list) => {
            await apply({ op: 'setParagraphFormat', delta: { list } });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'watermark' ? (
        <WatermarkDialog
          current={model?.bands?.watermark?.text || ''}
          onClose={() => setDialog(null)}
          onApply={async (text) => {
            await apply({ op: 'setWatermark', text });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'header' || dialog === 'footer' ? (
        <BandDialog
          band={dialog}
          current={bandLines(model, dialog)}
          onClose={() => setDialog(null)}
          onApply={async (lines) => {
            await apply({ op: 'setBand', band: dialog, lines });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'pageNumber' ? (
        <BandDialog
          band="footer"
          current={bandLines(model, 'footer', [t('word.page-of-pages')])}
          onClose={() => setDialog(null)}
          onApply={async (lines) => {
            await apply({ op: 'setBand', band: 'footer', lines });
            setDialog(null);
          }}
        />
      ) : null}

      {noteDialog ? (
        <NoteDialog
          kind={noteDialog.kind}
          initial={noteDialog.initial || ''}
          onClose={() => setNoteDialog(null)}
          onSave={async (text) => {
            if (noteDialog.id) await apply({ op: 'setNoteText', kind: noteDialog.kind, id: noteDialog.id, text });
            else await apply({ op: 'insertNote', kind: noteDialog.kind, text });
            setNoteDialog(null);
            toast(noteDialog.id ? t('word.note-changed') : noteDialog.kind === 'endnote' ? t('word.endnote-inserted') : t('word.footnote-inserted'), { tone: 'good' });
          }}
        />
      ) : null}

      {dialog === 'comment' ? (
        <CommentDialog
          onClose={() => setDialog(null)}
          onAdd={async (text) => {
            await apply({ op: 'addComment', text });
            setDialog(null);
            toast(t('word.comment-added'), { tone: 'good' });
          }}
        />
      ) : null}

      {dialog === 'comments' ? (
        <CommentsDialog comments={model?.comments || []} onClose={() => setDialog(null)} onGoto={(c) => { setDialog(null); if (Number.isFinite(c.blockIndex)) act('goto', c.blockIndex); }} onDelete={(c) => act('deleteComment', c.id)} />
      ) : null}

      {styleDialog ? (
        <ModifyStyleDialog
          name={styleDialog.name}
          style={model?.resolvedStyles?.[styleDialog.id] || null}
          onClose={() => setStyleDialog(null)}
          onApply={async (spec) => {
            if (Object.keys(spec).length) await apply({ op: 'modifyStyle', styleId: styleDialog.id, spec });
            setStyleDialog(null);
          }}
        />
      ) : null}

      {dialog === 'bookmark' ? (
        <BookmarkDialog
          bookmarks={model?.bookmarks || []}
          onClose={() => setDialog(null)}
          onAdd={(name) => apply({ op: 'addBookmark', name })}
          onDelete={(name) => apply({ op: 'removeBookmark', name })}
          onGoto={async (name) => {
            await apply({ op: 'gotoBookmark', name });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'tableFormula' ? (
        <PromptDialog
          title={t('common.formula')}
          label={t('word.numbers-cells-like')}
          initial="=SUM(ABOVE)"
          className="wd-formula-input"
          onClose={() => setDialog(null)}
          onApply={async (text) => {
            await apply({ op: 'tableOp', kind: 'formula', arg: { formula: text.startsWith('=') ? text : '=' + text } });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'crossReference' ? (
        <CrossReferenceDialog
          bookmarks={model?.bookmarks || []}
          onClose={() => setDialog(null)}
          onInsert={async (name) => {
            await apply({ op: 'insertCrossReference', name });
            setDialog(null);
          }}
        />
      ) : null}

      {dialog === 'caption' ? (
        <CaptionDialog
          fields={model?.fields || []}
          onClose={() => setDialog(null)}
          onInsert={async (label, text) => {
            await apply({ op: 'insertCaption', label, text });
            setDialog(null);
            toast(t('word.caption-inserted'), { tone: 'good' });
          }}
        />
      ) : null}

      {dialog === 'find' ? (
        <FindDialog
          onClose={() => setDialog(null)}
          onReplaceAll={async (find, replace, matchCase, matchDiacritics) => {
            const next = await apply({ op: 'replaceAll', find, replace, matchCase, matchDiacritics });
            return next ? t('common.replaced-every') : t('common.nothing-matched');
          }}
        />
      ) : null}

      {dialog === 'wordCount' ? <WordCountDialog blocks={model?.blocks || []} onClose={() => setDialog(null)} /> : null}

      {signatureOpen ? (
        <>
          <style>{SIGNATURE_CSS}</style>
          <SignatureSetupDialog
            onClose={() => setSignatureOpen(false)}
            onInsert={async (spec) => {
              setSignatureOpen(false);
              const picture = await signatureLinePng(spec);
              await apply({ op: 'insertSignatureLine', ...spec, ...picture });
            }}
          />
        </>
      ) : null}

      {iconsOpen ? (
        <IconsDialog
          onClose={() => setIconsOpen(false)}
          onInsert={async ({ name, bytes, contentType }) => {
            setIconsOpen(false);
            // An inch square, as Word puts an icon in.
            await apply({ op: 'insertImage', name: `${name}.png`, contentType, data: bytes, widthPx: 96, heightPx: 96 });
          }}
        />
      ) : null}

      {rotationOpen ? (
        <RotationDialog
          initial={rotationOpen.rot}
          onClose={() => setRotationOpen(null)}
          onApply={(deg) => apply({ op: 'updateDrawings', changes: rotationOpen.ids.map((id) => ({ id, rot: deg })) })}
        />
      ) : null}
      {qrDialog ? (
        <QrDialog
          initial={qrDialog.initial || null}
          onClose={() => setQrDialog(null)}
          onInsert={async ({ bytes, widthPx, heightPx, contentType, name, descr, title }) => {
            const at = qrDialog;
            setQrDialog(null);
            if (at.initial) await apply({ op: 'replacePicture', block: at.block, image: at.image, data: bytes, contentType, widthPx, heightPx, alt: { descr, title } });
            else await apply({ op: 'insertImage', name, contentType, data: bytes, widthPx, heightPx, descr, title });
          }}
        />
      ) : null}

      {shotOpen ? (
        <ScreenshotDialog
          shell={shell}
          onClose={() => setShotOpen(false)}
          onPick={async (shot) => {
            setShotOpen(false);
            // As wide as the text, or the picture's own width if less.
            const page = model?.section;
            const room = page ? Math.round(page.widthPx - page.margins.left - page.margins.right) : 600;
            const w = Math.max(1, Math.min(room, shot.width));
            await apply({ op: 'insertImage', name: 'Screenshot.png', contentType: 'image/png', data: shot.bytes, widthPx: w, heightPx: Math.max(1, Math.round((w * shot.height) / shot.width)) });
          }}
        />
      ) : null}

      {languageDialog ? (
        <LanguageDialog
          current={format.lang || null}
          noProof={Boolean(format.noProof)}
          defaultLang={languageDialog.defaultLang}
          documentLang={languageDialog.documentLang}
          onClose={() => setLanguageDialog(null)}
          onApply={async ({ lang, noProof }) => {
            setLanguageDialog(null);
            await apply({ op: 'setRunFormat', delta: { lang, noProof } });
          }}
          onSetDefault={(lang) => apply({ op: 'setDefaultLanguage', lang })}
        />
      ) : null}

      {dialog === 'dateTime' ? (
        <DateTimeDialog
          onClose={() => setDialog(null)}
          onInsert={async (text) => {
            await apply({ op: 'insertText', text });
            setDialog(null);
          }}
        />
      ) : null}

      {equation ? (
        <EquationDialog
          initial={equation.initial}
          display={equation.display}
          editing={equation.editing}
          onClose={() => { setEquation(null); requestAnimationFrame(() => pageRef.current?.focus({ preventScroll: true })); }}
          onInsert={async (linear, display) => {
            const target = equation;
            setEquation(null);
            const done = target.editing
              ? await apply({ op: 'replaceEquation', block: target.block, offset: target.offset, linear, display })
              : await apply({ op: 'insertEquation', linear, display });
            requestAnimationFrame(() => pageRef.current?.focus({ preventScroll: true }));
            if (done) toast(target.editing ? t('word.equation-updated') : t('word.equation-inserted'), { tone: 'good' });
          }}
        />
      ) : null}

      {dialog === 'symbol' ? <SymbolDialog onClose={() => setDialog(null)} onInsert={(c) => apply({ op: 'insertText', text: c })} /> : null}

      {dialog === 'properties' ? <PropertiesDialog doc={doc} model={model} onClose={() => setDialog(null)} /> : null}

      {gate.node}
      {protection.node}
      {enforcing ? (
        <StartEnforcingDialog
          onClose={() => setEnforcing(null)}
          onStart={async (password) => {
            const spec = enforcing;
            // The dialog stays, its OK held, while the password is hashed.
            const next = await apply({ op: 'setProtection', edit: spec.edit, formatting: spec.formatting, password: password || null });
            setEnforcing(null);
            if (next) toast(password ? t('word.protection-password') : t('word.protection-is-on'), { tone: 'good' });
          }}
        />
      ) : null}
      {unprotecting ? <UnprotectDialog error={unprotecting.error} onClose={() => setUnprotecting(null)} onSubmit={(password) => stopProtection(password)} /> : null}

      {dialog === 'shortcuts' ? <ShortcutsDialog onClose={() => setDialog(null)} /> : null}

      {mailings.node}
      {envelopes.node}
      {review.dialogs}
      {forms.overlay}
      {redaction.overlay}
      {inspecting && doc ? (
        <InspectDialog
          app="word"
          onClose={() => setInspecting(false)}
          inspect={() => shell.doc.inspect({ id: doc.id, action: 'check' })}
          remove={async (ids) => {
            const r = await shell.doc.inspect({ id: doc.id, action: 'remove', ids });
            setModel(await shell.doc.model({ id: doc.id }));
            setDoc(await shell.doc.meta({ id: doc.id }));
            return r;
          }}
        />
      ) : null}
      {references.node}
      {blocks.node ? <><style>{BLOCKS_CSS}</style>{blocks.node}</> : null}

      {dialog === 'tracked' ? (
        <TrackedDialog
          blocks={model?.blocks || []}
          onClose={() => setDialog(null)}
          onGoto={(index) => {
            setDialog(null);
            act('goto', index);
          }}
        />
      ) : null}
    </AppFrame>
    </FormsContext.Provider>
  );
}

// Memoised: with the patch above, a keystroke changes one block, and only
// that one should re-render. Without this the saving is thrown away in
// reconciliation.
/**
 * Consecutive cell paragraphs of one table, gathered into a table.
 *
 * The engine's frame is a flat list of paragraphs, and a table's cells are
 * paragraphs whose `container` names their cell — `t1024:r2:c0`. Painting them
 * one under another is how a three-by-three table looked like nine lines and
 * "Insert table" looked broken. This groups a run of blocks that share a table
 * into rows and cells, keeping each cell paragraph as its own editable
 * [data-block] so the caret, selection and typing keep working inside it.
 */
/** The status bar's word on the mail merge: its kind and its recipients. */
function mergeChip(mm) {
  const kind = { formLetters: t('common.letters'), email: t('word.e-mail-messages'), envelopes: t('word.envelopes'), mailingLabels: t('common.labels'), catalog: t('word.directory') }[mm.type] || t('word.mail-merge');
  if (!mm.source) return t('word.kind-no-recipients', { kind });
  const who = tn(mm.source.count, 'word.kind-included-count', { kind, included: mm.included });
  return mm.preview ? t('word.kind-record-record', { kind, record: mm.record, included: mm.included }) : who;
}

/** No pages laid yet: one sheet, nothing split. */
const NO_PAGES = { splits: {}, tableSplits: {}, notes: {}, frames: {}, count: 1, at: 1 };

/** Does this paragraph anchor any of these drawings? */
const holdsAny = (b, ids) => [...(b.images || []), ...(b.textBoxes || []), ...(b.groups || [])].some((d) => d.id != null && ids.includes(d.id));

/**
 * Where a block goes when the flow does not put it: a paragraph in a frame
 * placed on the page (an envelope's delivery address) at the frame's own
 * place on its sheet; the envelope's other words moved across to its own
 * margin. Null for everything else — the flow places it.
 */
function placeOf(block, geo, frames) {
  if (!geo) return null;
  if (block.frame && !block.container) {
    const k = frames?.[block.index] ?? (geo.first && block.index <= geo.first.endsAt ? 0 : 0);
    const left = (geo.first && k === 0 ? geo.first.left : 0) + block.frame.xPx;
    return { kind: 'frame', left: Math.round(left), top: Math.round(pageTopOf(geo, k) + block.frame.yPx), width: Math.round(block.frame.widthPx || 0) || undefined, height: block.frame.exact && block.frame.heightPx ? Math.round(block.frame.heightPx) : undefined };
  }
  if (geo.first && !block.container && block.index <= geo.first.endsAt && geo.first.dx) return { kind: 'shift', dx: geo.first.dx };
  return null;
}

/** Flow items mounted before the first paint, and per slice afterwards. */
const MOUNT_FIRST = 160;
const MOUNT_STEP = 240;

function groupTables(blocks) {

  const out = [];
  let current = null;
  const flush = () => {
    if (current) out.push({ table: current });
    current = null;
  };
  for (const block of blocks) {
    // A text box's paragraphs are drawn in their box, not in the flow.
    if (block.box) continue;
    const at = /^(t\d+):r(\d+):c(\d+)$/.exec(String(block.container || ''));
    if (!at) {
      flush();
      out.push(block);
      continue;
    }
    if (!current || current.id !== at[1]) {
      flush();
      // The file's grid and width ride every paragraph in the table; a sized
      // row and a merged cell say so on their own paragraphs.
      current = { id: at[1], rows: new Map(), gridPx: block.gridPx || null, width: block.tableWidth || null, rowHeights: new Map(), rowRules: new Map(), spans: new Map(), vAligns: new Map(), merged: new Set(), headers: new Set(), borders: block.tableBorders || null, style: block.tableStyle || null, cellLooks: new Map(), look: block.tableLook || null };
    }
    const row = Number(at[2]);
    const cell = Number(at[3]);
    if (!current.rows.has(row)) current.rows.set(row, new Map());
    const cells = current.rows.get(row);
    if (!cells.has(cell)) cells.set(cell, []);
    cells.get(cell).push(block);
    if (block.rowHeightPx && !current.rowHeights.has(row)) current.rowHeights.set(row, block.rowHeightPx);
    if (block.rowRule && !current.rowRules.has(row)) current.rowRules.set(row, block.rowRule);
    if (block.cellVAlign) current.vAligns.set(`${row}:${cell}`, block.cellVAlign);
    if (block.cellDirection) (current.turns ||= new Map()).set(`${row}:${cell}`, block.cellDirection);
    if (block.cellSpan > 1) current.spans.set(`${row}:${cell}`, block.cellSpan);
    if (block.hiddenCell) current.merged.add(`${row}:${cell}`);
    if (block.rowHeader) current.headers.add(row);
    if ((block.cellBorders || block.cellFill) && !current.cellLooks.has(`${row}:${cell}`)) current.cellLooks.set(`${row}:${cell}`, { borders: block.cellBorders || null, fill: block.cellFill || null });
    if (block.cellBorders) current.anyCellBorders = true;
  }
  flush();
  return out;
}

/**
 * One page's rows of a table, each cell with how many rows it spans: a cell
 * a merge from above continues (w:vMerge) is part of the cell above it in
 * the same grid column, which reaches down over it. A continuation at the
 * top of a page's piece — its merge began on the page before — is drawn
 * there as the merge's empty top, so the piece's grid stays whole.
 */
/** One side of a cell's border as CSS: Word's style, weight and colour; none for a side set to none. */
function borderCss(b) {
  if (!b || b.widthPx === 0 || b.style === 'none' || b.style === 'nil') return 'none';
  const style = b.style === 'double' ? 'double' : /dot/.test(b.style) ? 'dotted' : /dash/.test(b.style) ? 'dashed' : 'solid';
  const width = style === 'double' ? Math.max(3, Math.round(b.widthPx * 3)) : Math.max(1, Math.round(b.widthPx));
  return `${width}px ${style} ${b.colour || '#000000'}`;
}

function mergedRows(slice, table) {
  const open = new Map(); // grid column → the drawn cell a continuation below joins
  return slice.map(([r, cells]) => {
    const drawn = [];
    let column = 0;
    for (const [c, paragraphs] of [...cells.entries()].sort((a, b) => a[0] - b[0])) {
      const span = table.spans?.get(`${r}:${c}`) || 1;
      const above = open.get(column);
      if (table.merged?.has(`${r}:${c}`) && above) {
        above.rowSpan += 1;
      } else {
        const cell = { c, paragraphs, rowSpan: 1, column, span, row: r };
        drawn.push(cell);
        open.set(column, cell);
        for (let k = 1; k < span; k++) open.delete(column + k);
      }
      column += span;
    }
    return [r, drawn];
  });
}

function TableGroup({ table, labels, styles, tsplit }) {
  const rows = [...table.rows.entries()].sort((a, b) => a[0] - b[0]);
  // One table, or — split across pages at the rows the layout pass chose —
  // one per page, each knowing which row it starts at.
  const cuts = (tsplit || []).filter((r) => r > 0 && r < rows.length);
  const bounds = [0, ...cuts, rows.length];
  // The file's grid: each column its share of the table, and the table the
  // width the file gives it — a share of the text width, a fixed one, or
  // the grid's own sum. A file with no grid keeps the text width.
  const grid = table.gridPx;
  const sum = grid ? grid.reduce((a, b) => a + b, 0) : 0;
  const width = grid && sum > 0
    ? table.width?.type === 'pct' ? `${Math.min(100, Math.round(table.width.value / 50))}%`
      : table.width?.type === 'dxa' ? Math.round(table.width.value / 15)
      : Math.round(sum)
    : undefined;
  // The header rows (w:tblHeader) — the run of them from the top — are drawn
  // again at the head of each later piece, as Word repeats them, and are not
  // typed in there: the caret stays in the first.
  let headerCount = 0;
  while (headerCount < rows.length && table.headers?.has(rows[headerCount][0])) headerCount += 1;
  // The table's lines, shading and words as the file gives them — the cell's
  // own, its table style's parts by where it stands, the table's sides (see
  // @rutba/doc-view/table-look, which the PDF draws from too). A table that
  // gives no lines has none — only View Gridlines' faint dashes.
  const columnCount = grid?.length || Math.max(1, ...rows.map(([, cells]) => [...cells.keys()].reduce((n, c) => n + (table.spans?.get(`${rows[0][0]}:${c}`) || 1), 0)));
  const ruled = tableRuled({ borders: table.borders, style: table.style, anyCellBorders: table.anyCellBorders });
  const lookOf = (drawn) => {
    const look = cellLook({
      style: table.style, borders: table.borders, own: table.cellLooks?.get(`${drawn.row}:${drawn.c}`) || null, ruled,
      at: { row: rows.findIndex(([r]) => r === drawn.row), column: drawn.column, span: drawn.span, rowSpan: drawn.rowSpan, rows: rows.length, columns: columnCount },
    });
    const { bold, italic, colour } = look.text;
    return {
      // Left and right as the table runs: a right-to-left table's first column is at the right.
      sides: look.sides ? { borderTop: borderCss(look.sides.top), borderBottom: borderCss(look.sides.bottom), borderInlineStart: borderCss(look.sides.left), borderInlineEnd: borderCss(look.sides.right) } : null,
      fill: look.fill,
      text: { ...(bold !== undefined ? { fontWeight: bold ? 700 : 400 } : {}), ...(italic !== undefined ? { fontStyle: italic ? 'italic' : 'normal' } : {}), ...(colour ? { color: colour } : {}) },
    };
  };
  const drawRow = ([r, cells], repeat) => (
    <tr key={repeat ? `h${r}` : r} className={repeat ? 'wd-repeat' : undefined} data-repeat={repeat ? 1 : undefined} contentEditable={repeat ? false : undefined} style={table.rowHeights?.has(r) ? { height: table.rowHeights.get(r) } : undefined}>
      {cells.map((drawn) => {
        const { c, paragraphs, rowSpan } = drawn;
        // A row held to its height (a label's) is exactly that tall: its
        // words sit in a box of that height, centred if the cell says so.
        const exact = table.rowRules?.get(r) === 'exact' && table.rowHeights?.get(r);
        const v = table.vAligns?.get(`${r}:${c}`);
        const m = table.look?.cellMarginPx;
        const { sides, fill, text } = lookOf(drawn);
        // Words turned to read upwards or downwards (w:textDirection) stand in a box written down the cell.
        const turn = table.turns?.get(`${r}:${c}`);
        const words = paragraphs.map((block) => <Block key={block.index} block={block} labels={labels} styles={styles} />);
        const blocks = turn ? <div className="wd-cell-turned" style={{ writingMode: 'vertical-rl', transform: turn === 'up' ? 'rotate(180deg)' : undefined }}>{words}</div> : words;
        return (
          <td key={c} colSpan={table.spans?.get(`${r}:${c}`) || undefined} rowSpan={rowSpan > 1 ? rowSpan : undefined} style={m || v || sides || fill || Object.keys(text).length ? { ...(m ? { padding: `${m.top}px ${m.right}px ${m.bottom}px ${m.left}px` } : {}), ...(v ? { verticalAlign: v === 'center' ? 'middle' : v } : {}), ...(sides || {}), ...(fill ? { background: fill } : {}), ...text } : undefined}>
            {exact ? (
              <div className="wd-cell-exact" style={{ height: table.rowHeights.get(r) - (m ? m.top + m.bottom : 0), justifyContent: v === 'center' ? 'center' : v === 'bottom' ? 'flex-end' : 'flex-start' }}>{blocks}</div>
            ) : blocks}
          </td>
        );
      })}
    </tr>
  );
  return (
    <>
      {bounds.slice(0, -1).map((from, j) => (
        <table key={j} className={`wd-table${table.look?.bare || !ruled ? ' wd-table-bare' : ''}`} dir={table.look?.rtl ? 'rtl' : undefined} data-table={table.id} data-part={cuts.length ? j : undefined} data-row-from={from > 0 ? from : undefined} style={width || table.look?.fixed || table.look?.align ? { width, ...(table.look?.fixed ? { tableLayout: 'fixed' } : {}), ...(table.look?.align === 'center' ? { marginLeft: 'auto', marginRight: 'auto' } : table.look?.align === 'right' ? { marginLeft: 'auto', marginRight: 0 } : {}) } : undefined}>
          {grid && sum > 0 ? <colgroup>{grid.map((w, i) => <col key={i} style={{ width: `${(w / sum) * 100}%` }} />)}</colgroup> : null}
          <tbody>
            {from > 0 && from >= headerCount ? mergedRows(rows.slice(0, headerCount), table).map((row) => drawRow(row, true)) : null}
            {mergedRows(rows.slice(from, bounds[j + 1]), table).map((row) => drawRow(row, false))}
          </tbody>
        </table>
      ))}
    </>
  );
}

/**
 * The header or footer of one page, drawn in the margin where Word draws it
 * and greyed the way Word greys it while the body has the caret. Which band
 * depends on the page: the first-page band on page 1 when the section asks
 * for one (and nothing at all when the file defines none, which is how a
 * cover page has no header), the even band on even pages when it asks for
 * that, the default otherwise. A PAGE field says this page's number; the
 * count is what the layout pass counted. Not editable in place — a
 * double-click opens the band's dialog, as in Word.
 */
function Band({ kind, bands, section, onEdit, page = 1, of = null, top = 0, height = null }) {
  const set = bands?.[kind === 'header' ? 'headers' : 'footers'];
  if (!set) return null;
  const band = page === 1 && section?.titlePage
    ? set.first ?? null
    : page % 2 === 0 && section?.evenAndOdd && set.even
      ? set.even
      : set.default || set.even || set.first;
  const paragraphs = band?.paragraphs || [];
  if (!paragraphs.length) return null;
  const count = of || section?.pageCount || null;
  // w:pgMar's header/footer distance: from the page edge to the band, 48 px by default.
  const distance = Math.round(section?.margins?.[kind] ?? 48);
  const place = kind === 'header'
    ? { top: top + distance }
    : height
      ? { top: top + height - distance, transform: 'translateY(-100%)' }
      : { bottom: distance };
  return (
    <div
      className={`wd-band wd-${kind}`}
      contentEditable={false}
      style={place}
      onDoubleClick={onEdit}
      title={kind === 'header' ? t('word.double-click-edit-header') : t('word.double-click-edit')}
    >
      {paragraphs.map((p, i) => {
        const pieces = (p.runs || []).map((r) => ({ r, text: r.field === 'PAGE' ? String(page) : r.field === 'NUMPAGES' ? (count ? String(count) : '') : r.text ?? '' }));
        const span = ({ r, text }, j) => (
          <span key={j} style={{ fontWeight: r.bold ? 700 : undefined, fontStyle: r.italic ? 'italic' : undefined, textDecoration: r.underline ? 'underline' : undefined }}>
            {text}
          </span>
        );
        if (!pieces.some((x) => x.text.includes('\t'))) {
          return (
            <p key={i} className="wd-band-line" style={{ textAlign: p.align === 'both' ? 'justify' : p.align || undefined }}>
              {pieces.map(({ r, text }, j) => span({ r, text: withTabs(text) }, j))}
            </p>
          );
        }
        // A tab moves to the centre, a second to the right, as the band's
        // stops (and Word's Header and Footer styles) put them.
        const cells = [[]];
        for (const { r, text } of pieces) {
          text.split('\t').forEach((part, k) => {
            if (k > 0 && cells.length < 3) cells.push([]);
            if (part) cells[cells.length - 1].push({ r, text: part });
          });
        }
        return (
          <p key={i} className="wd-band-line wd-band-tabbed">
            {cells.map((cell, c) => <span key={c} className="wd-band-cell">{cell.map(span)}</span>)}
          </p>
        );
      })}
    </div>
  );
}

/** Word's default tab stops: every half inch, 48 px at 96 dpi. */
const DEFAULT_TAB_PX = 48;

/**
 * A run's text, with each tab as its own span so the layout pass below can
 * give it the width that reaches the next stop. The span still CONTAINS the
 * tab character, so the paragraph's text — and every caret offset computed
 * from it — is exactly what the engine holds.
 */
function withTabs(text) {
  if (!text || !text.includes('\t')) return text;
  const out = [];
  const parts = text.split('\t');
  parts.forEach((part, i) => {
    if (part) out.push(part);
    if (i < parts.length - 1) out.push(<span key={`t${i}`} className="wd-tab">{'\t'}</span>);
  });
  return out;
}

/**
 * Size each tab span so the text after it lands on the next stop — the
 * paragraph's own stops first, Word's half-inch defaults after the last of
 * them. A centre or right stop measures the text that follows the tab and
 * pulls it back by that much; a decimal stop aligns on the point. Read live,
 * in document order, because each width moves everything after it.
 */
/*
 * Tab stops are measured, not computed: where a tab lands depends on the
 * width of the text before it in the font the browser actually used. The
 * measuring is the expensive part — every read of a position forces the
 * browser to lay the page out, and a page of a thousand paragraphs takes
 * tens of milliseconds to lay out. Measured one paragraph at a time, with a
 * write after each read, a tender with 274 tabs forced 274 layouts and the
 * window did not answer for seven seconds. So paragraphs REGISTER here
 * during the commit and are measured together once it is over: every width
 * reset (one write), every position and text extent read (one layout), every
 * width applied (one write). A microtask runs after React's commit and
 * before the browser paints, so nothing flashes.
 */
let pendingTabs = null;
function scheduleTabs(p, stops) {
  if (!pendingTabs) {
    pendingTabs = new Map();
    queueMicrotask(flushTabs);
  }
  pendingTabs.set(p, stops);
}

function flushTabs() {
  const batch = pendingTabs;
  pendingTabs = null;
  if (!batch) return;
  const items = [...batch].filter(([p]) => p.isConnected);
  for (const [p] of items) for (const span of p.querySelectorAll('.wd-tab')) span.style.width = '';
  const plans = items.map(([p, stops]) => planTabs(p, stops));
  for (const plan of plans) {
    for (const t of plan) {
      t.span.style.width = `${t.width}px`;
      t.span.dataset.leader = t.leader;
    }
  }
}

/** Reads only: what width each tab in `p` should get, with the widths reset. */
function planTabs(p, stops) {
  const tabs = p.querySelectorAll('.wd-tab');
  if (!tabs.length) return [];

  // Stops are measured from the LEFT MARGIN — the page's content edge, or the
  // text box's, or the header's — not from the paragraph's own indent. A TOC
  // entry indented 29 px with a right stop at the margin's far edge used to
  // put that stop 29 px past the edge, and its page number on the next line.
  const host = p.closest('.wd-textbox, .wd-notes, .wd-band, .wd-page') || p;
  const edge = host.classList.contains('wd-band') ? p : host;
  // A right-to-left paragraph's stops are measured from the right margin, and
  // each tab starts where the words before it end — at its right.
  const rtl = getComputedStyle(p).direction === 'rtl';
  const left = rtl
    ? rectOf(host).right - (parseFloat(getComputedStyle(edge).paddingRight) || 0)
    : rectOf(host).left + (parseFloat(getComputedStyle(edge).paddingLeft) || 0);
  const custom = (stops || []).filter((s) => s && s.posPx > 0);
  const image = p.querySelector('.wd-image');
  const plan = [];
  // With every width reset, a later tab's natural position is short by the
  // widths the earlier tabs ON ITS OWN LINE will be given; carry those
  // forward, and only those. A paragraph that wraps starts each line afresh —
  // carrying a first line's widths into the second pushed every tab on it
  // sideways by the sum of the ones above, which is how a wrapped contents
  // entry ended up with its page number off the page.
  let carried = 0;
  let lineTop = null;
  for (const span of tabs) {
    const rect = rectOf(span);
    if (lineTop === null || Math.abs(rect.top - lineTop) > 1) {
      carried = 0;
      lineTop = rect.top;
    }
    const x = (rtl ? left - rect.right : rect.left - left) + carried;

    const stop = custom.find((s) => s.posPx > x + 1) || { posPx: (Math.floor(x / DEFAULT_TAB_PX) + 1) * DEFAULT_TAB_PX, align: 'left' };
    let width = stop.posPx - x;
    if (stop.align === 'center' || stop.align === 'right' || stop.align === 'decimal') {
      // How wide the text between this tab and the next is — the amount a
      // right stop pulls it back, half of it for a centre stop.
      const range = document.createRange();
      range.setStartAfter(span);
      let next = span.nextSibling;
      let end = null;
      const following = [];
      while (next) {
        if (next.nodeType === 1 && (next.classList.contains('wd-tab') || next === image)) { end = next; break; }
        if (next.nodeType === 1 && next.querySelector('.wd-tab')) { end = next.querySelector('.wd-tab'); break; }
        following.push(next);
        next = next.nextSibling;
      }
      if (end) range.setEndBefore(end); else range.setEnd(p, p.childNodes.length);
      let w = rectOf(range).width;
      if (stop.align === 'decimal') {
        // The point's position, taken as its share of the text's width — an
        // estimate, but a decimal stop lines up a column of figures, and the
        // figures are the same width.
        const text = range.toString();
        const dot = text.search(/[.,]/);
        if (dot >= 0) w = w * (dot / Math.max(1, text.length));
      }
      width -= stop.align === 'center' ? w / 2 : w;
    }
    // Down, never up, to a right or centre stop: half a pixel over the line's
    // end sent a contents entry's page number onto the next line.
    const finalWidth = Math.max(2, stop.align === 'left' ? Math.round(width) : Math.floor(width));
    carried += finalWidth;
    plan.push({ span, width: finalWidth, leader: stop.leader || '' });
  }
  return plan;
}

/** Paragraph borders as CSS: one line per side, in the file's colour and weight. */
/**
 * Where the page borders sit: each side in from the page edge by its space
 * (Word's default), or out from the text by it — the margin less the space.
 * `sheet` places the frame on one sheet of print layout; null frames the flow.
 */
function pageBordersStyle(section, sheet) {
  const b = section.pageBorders;
  const m = section.margins;
  const inset = (side) => {
    const s = b[side];
    const spacePx = ((s && s.spacePt) || 0) * (96 / 72);
    if (b.offsetFrom !== 'text') return Math.round(spacePx);
    const margin = side === 'top' ? m.top : side === 'bottom' ? m.bottom : side === 'left' ? m.left + (m.gutter || 0) : m.right;
    return Math.round(Math.max(0, margin - spacePx));
  };
  const line = (side) => {
    const s = b[side];
    if (!s || s.style === 'none' || s.style === 'nil') return 'none';
    const css = BORDER_CSS[s.style] || 'solid';
    // A double line needs three pixels before the browser draws two.
    const width = css === 'double' ? Math.max(3, s.widthPx || 1) : Math.max(1, s.widthPx || 1);
    return `${width}px ${css} ${s.colour || '#000'}`;
  };
  const top = inset('top');
  const bottom = inset('bottom');
  return {
    left: inset('left'),
    right: inset('right'),
    top: sheet ? sheet.top + top : top,
    ...(sheet ? { height: Math.max(0, sheet.height - top - bottom) } : { bottom }),
    borderTop: line('top'),
    borderLeft: line('left'),
    borderBottom: line('bottom'),
    borderRight: line('right'),
  };
}

const BORDER_CSS = { single: 'solid', thick: 'solid', double: 'double', dotted: 'dotted', dashed: 'dashed', dashSmallGap: 'dashed', dotDash: 'dashed', dotDotDash: 'dashed', wave: 'solid', thinThickSmallGap: 'double', thickThinSmallGap: 'double' };
function borderStyle(borders) {
  if (!borders) return {};
  const out = {};
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const b = borders[side];
    if (!b) continue;
    const key = `border${side[0].toUpperCase()}${side.slice(1)}`;
    out[key] = `${b.widthPx}px ${BORDER_CSS[b.style] || 'solid'} ${b.colour}`;
    // Word keeps `space` points between the text and the line.
    out[`padding${side[0].toUpperCase()}${side.slice(1)}`] = `${Math.round((b.spacePt || 1) * (96 / 72))}px`;
  }
  return out;
}

/**
 * A paragraph's CSS from what the engine says about it. The paragraph's named
 * style, resolved by the engine from the document's own stylesheet, gives the
 * font, size, colour and spacing; direct formatting on the paragraph beats
 * it, exactly as in Word. A document with no stylesheet (RTF, Markdown) falls
 * back to the app's own heading sizes. Shared by the body's blocks and the
 * paragraphs inside a text box, so the two cannot drift apart.
 */
function paragraphCss(block, styles) {
  const named = styles ? styles[block.style] ?? styles['*default*'] ?? null : null;
  const heading = Boolean(block.style && /Title|Heading/.test(block.style));
  const align = block.align || named?.align || null;
  // Right to left (w:bidi): the paragraph runs from the right margin, and
  // Word reads its alignment and indents mirrored — its "left" is where the
  // lines start. The paragraph's own direction beats its style's.
  const rtl = block.rtl ?? named?.rtl ?? false;
  const hanging = block.hangingPx ?? named?.hangingPx ?? null;
  const firstLine = block.firstLinePx ?? named?.firstLinePx ?? null;
  const css = {
    fontFamily: named?.fontName || undefined,
    fontSize: named?.sizePx ? `${Math.round(named.sizePx * 100) / 100}px` : HEADING_SIZES[block.style] ? `${HEADING_SIZES[block.style]}px` : undefined,
    fontWeight: named ? (named.bold ? 700 : undefined) : heading ? 600 : undefined,
    fontStyle: named?.italic ? 'italic' : undefined,
    textDecoration: named?.underline ? 'underline' : undefined,
    textTransform: named?.caps ? 'uppercase' : undefined,
    fontVariant: named?.smallCaps ? 'small-caps' : undefined,
    color: named?.colour || undefined,
    // 'both' is OOXML for justified; the others are CSS already, a
    // right-to-left paragraph's left and right swapped. Word's Arabic
    // justifications are justified here by the spaces, as the browser
    // cannot stretch the letters; the PDF and print stretch them with kashida.
    textAlign: JUSTIFIED.has(align) ? 'justify' : (rtl ? MIRRORED_ALIGN[align] : null) || align || undefined,
    marginTop: block.spaceBeforePx != null ? Math.round(block.spaceBeforePx) : named?.spaceBeforePx != null ? Math.round(named.spaceBeforePx) : heading ? '1.1em' : undefined,
    marginBottom: block.spaceAfterPx != null ? Math.round(block.spaceAfterPx) : named?.spaceAfterPx != null ? Math.round(named.spaceAfterPx) : undefined,
    // The paragraph's own left indent, to the pixel — including an explicit
    // zero, which is how a contract's "DATED" line sits at the margin while
    // its Normal style indents everything else. Only a paragraph that says
    // nothing takes the style's indent.
    marginLeft: block.indentPx != null ? Math.round(block.indentPx)
      : block.indentLevel ? block.indentLevel * 24
      : block.indent ? block.indent * 24
      : named?.indentPx ? Math.round(named.indentPx) : undefined,
    marginRight: block.rightPx ? Math.round(block.rightPx) : named?.rightPx ? Math.round(named.rightPx) : undefined,
    // A first-line indent pushes the first line in; a hanging one pulls it out
    // and the rest of the paragraph in by the same amount, the way a list does.
    textIndent: firstLine ? Math.round(firstLine) : hanging ? -Math.round(hanging) : undefined,
    // A paragraph that gives its own left indent already stands its later
    // lines there (a bibliography's half-inch hang): only the first comes out.
    paddingLeft: hanging && !((block.indentPx != null || named?.indentPx) && !block.numbering) ? Math.round(hanging) : undefined,
    // An exact line (pixels) beats a multiplier; the paragraph's own beats the
    // style's. Word's "single" for a Latin face is about 1.2 of the size.
    lineHeight: block.lineHeightPx ? `${Math.round(block.lineHeightPx)}px`
      : block.lineSpacing ? block.lineSpacing * 1.2
      : named?.lineExactPx ? `${Math.round(named.lineExactPx)}px`
      : named?.lineFactor ? named.lineFactor * 1.2 : undefined,
    // Shading and borders: the paragraph's own, or its style's, drawn edge to
    // edge like Word.
    backgroundColor: block.shading || named?.shading || undefined,
    ...borderStyle(block.borders ?? named?.borders),
  };
  if (!rtl) return css;
  // The indents, the hang and the borders' sides change places.
  const out = { direction: 'rtl' };
  for (const [key, value] of Object.entries(css)) out[MIRRORED_SIDE[key] || key] = value;
  return out;
}

const MIRRORED_ALIGN = { left: 'right', right: 'left' };
/** The alignments the page shows justified: Word's own, and its three Arabic ones with kashida. */
const JUSTIFIED = new Set(['both', 'justify', 'lowKashida', 'mediumKashida', 'highKashida']);
const MIRRORED_SIDE = {
  marginLeft: 'marginRight', marginRight: 'marginLeft', paddingLeft: 'paddingRight', paddingRight: 'paddingLeft',
  borderLeft: 'borderRight', borderRight: 'borderLeft',
};

/** The tab stops that apply: the paragraph's own, else its style's. */
const tabStops = (block, styles) => block.tabs ?? (styles ? (styles[block.style] ?? styles['*default*'])?.tabs : null) ?? null;

/**
 * Word's Outline/Shadow/Glow text effects, in CSS. Outline hollows the
 * letters out — a stroke instead of a fill, the way Word draws it — and a
 * shadow and a glow are both `text-shadow`, so a run wearing both gets two
 * layers in the one property.
 */
function effectsStyle(run) {
  const shadows = [];
  if (run.shadow) shadows.push('1px 1px 0 rgba(0,0,0,.55)');
  if (run.glow?.colour) shadows.push(`0 0 ${Math.round(run.glow.radiusPt * 96 / 72)}px #${run.glow.colour}`);
  return {
    ...(run.outline ? { WebkitTextStroke: '0.6px currentColor', WebkitTextFillColor: 'transparent' } : {}),
    textShadow: shadows.length ? shadows.join(', ') : undefined,
  };
}

/** Author name -> a stable colour off a small palette, the way Word colours a reviewer. */
const TRACK_COLOURS = ['#C00000', '#2B5FD9', '#0F9D58', '#7B5CD6', '#E08B2B', '#0D8F6F', '#C0399F'];
function authorColour(author) {
  const s = String(author || '');
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) >>> 0;
  return TRACK_COLOURS[h % TRACK_COLOURS.length];
}

/** One run of text: its direct formatting, its link, its tabs, and — Review → Track Changes — an insertion or a deletion. */
/**
 * A run's words with the places they may break — Layout → Hyphenation →
 * Automatic — as soft hyphens of the page's own (`.wd-shy`, never typed into,
 * never counted as the document's characters). The printout breaks at the
 * same places: both ask `@rutba/doc-view/hyphenate`.
 */
/** Where Design → Set as Default keeps the theme and styles new documents start in. */
const DEFAULT_DESIGN_KEY = 'documents.defaultDesign';

/** Immersive Reader's column widths, in pixels: Word's four. */
const IR_COLUMN = { veryNarrow: 440, narrow: 560, moderate: 720, wide: 920 };

/**
 * Immersive Reader → Line Focus: the window dimmed but for a band of one,
 * three or five lines across its middle, and the arrow keys move the words
 * through the band a line at a time — or Page Up and Down a band at a time.
 */
function LineFocus({ lines, page }) {
  const ref = useRef(null);
  const line = useRef(28);
  const [box, setBox] = useState(null);
  useLayoutEffect(() => {
    const host = ref.current?.parentElement;
    if (!host) return undefined;
    const measure = () => {
      const r = host.getBoundingClientRect();
      const p = page.current?.querySelector('.wd-block');
      const style = p ? getComputedStyle(p) : null;
      const lh = style ? parseFloat(style.lineHeight) || parseFloat(style.fontSize) * 1.5 : 28;
      line.current = lh > 0 ? lh : 28;
      setBox({ top: r.top, left: r.left, width: r.width - (host.offsetWidth - host.clientWidth), height: r.height });
    };
    measure();
    const watch = new ResizeObserver(measure);
    watch.observe(host);
    if (page.current) watch.observe(page.current);
    const onKey = (e) => {
      const step = { ArrowDown: 1, ArrowUp: -1, PageDown: lines, PageUp: -lines }[e.key];
      if (!step) return;
      e.preventDefault();
      host.scrollBy({ top: step * line.current });
    };
    window.addEventListener('keydown', onKey);
    return () => { watch.disconnect(); window.removeEventListener('keydown', onKey); };
  }, [lines, page]);
  if (!box) return <div ref={ref} hidden />;
  const band = line.current * lines;
  const top = box.top + box.height / 2 - band / 2;
  return (
    <div ref={ref} className="wd-linefocus" aria-hidden="true">
      <div style={{ left: box.left, width: box.width, top: box.top, height: Math.max(0, top - box.top) }} />
      <div className="wd-linefocus-band" style={{ left: box.left, width: box.width, top, height: band }} />
      <div style={{ left: box.left, width: box.width, top: top + band, height: Math.max(0, box.top + box.height - top - band) }} />
    </div>
  );
}

function withBreaks(text, hyph) {
  if (!hyph || !text) return withTabs(text);
  const out = [];
  let last = 0;
  let k = 0;
  const keep = (value) => {
    if (!value) return;
    const t = withTabs(value);
    out.push(Array.isArray(t) ? <React.Fragment key={`p${k++}`}>{t}</React.Fragment> : t);
  };
  for (const m of text.matchAll(/[A-Za-z]{6,}/g)) {
    if (!breakableWord(m[0], hyph)) continue;
    for (const p of hyphenPoints(m[0])) {
      keep(text.slice(last, m.index + p));
      out.push(<span key={`h${k++}`} className="wd-shy" contentEditable={false}>{'\u00AD'}</span>);
      last = m.index + p;
    }
  }
  if (!out.length) return withTabs(text);
  keep(text.slice(last));
  return out;
}

function RunSpan({ run, markupMode = 'simple', at = null, hyph = null }) {
  // An equation: its one character in a host the MathML is drawn behind.
  if (run.math) return <MathRun run={run} at={at} />;
  // A form field: its one character, and the field drawn in its own root (word/forms.js).
  if (run.control) return <ControlRun run={run} at={at} />;
  // A footnote/endnote reference, or the mark at the head of the note: the
  // number is drawn by CSS from `data-n`, so the span holds no text and the
  // engine's caret offsets stay exactly right.
  if (run.noteRef || run.noteMark) {
    const n = run.noteRef ? run.noteRef.n : run.noteMark?.n;
    // The reference's one character (U+FFFC) stays in the DOM at size zero,
    // so the caret can step over it and Backspace can take it; the number is
    // drawn beside it by CSS.
    return (
      <span className={run.noteRef ? 'wd-noteref' : 'wd-notemark'} data-n={n ?? '?'} data-kind={run.noteRef?.kind} data-id={run.noteRef?.id} title={run.noteRef ? (run.noteRef.kind === 'endnote' ? t('word.endnote-n', { n }) : t('word.footnote-n', { n })) : undefined}>
        {run.noteRef ? <span className="wd-noteref-char">{run.text}</span> : null}
      </span>
    );
  }
  // A deletion carries no words in the editable text at all (see
  // `flatDelRuns`/`trackedRemoveRange`) — `del.text` is a side channel for
  // display only, so this island is marked uneditable and never lengthens
  // what the engine's own offsets count. Shown in All Markup and Original;
  // Simple Markup and No Markup are the document AS IF it were accepted,
  // where a deletion is already gone.
  if (run.del) {
    if (markupMode !== 'all' && markupMode !== 'original') return null;
    const colour = authorColour(run.del.author);
    return (
      <span
        className="wd-del"
        contentEditable={false}
        suppressContentEditableWarning
        title={run.del.date ? t('word.deleted-author', { author: run.del.author || t('common.someone'), when: formatWhen(run.del.date) }) : t('word.deleted-by-author', { author: run.del.author || t('common.someone') })}
        style={{ color: colour, textDecoration: markupMode === 'all' ? 'line-through' : undefined, opacity: markupMode === 'original' ? 1 : undefined }}
      >
        {withTabs(run.del.text)}
      </span>
    );
  }
  // A change of formatting: Original draws the words as they looked before
  // it; the other views as they look now, its author and time in the tip.
  if (run.formatChange && markupMode === 'original') {
    run = { ...run, bold: false, italic: false, underline: false, strike: false, fontName: null, fontSize: null, fontColour: null, highlight: null, vertAlign: null, ...run.formatChange.was };
  }
  // An insertion is real, live text — it is already part of the document,
  // so it keeps its place in the caret's own offsets. All Markup underlines
  // it in the author's colour; Original hides it (visually only: it stays
  // in the DOM, at zero width, so the offsets it belongs to still resolve).
  const insHidden = run.ins && markupMode === 'original';
  return (
    <span
      // A field's shading rides the same span as its formatting — Word
      // shades a field grey whatever else it carries — and `data-instr` and
      // `data-name` are what the page's Ctrl+click handler reads to follow a
      // REF to its bookmark (`gotoBookmark`), without the engine's frame
      // having to carry anything more than the run already does.
      className={[run.field ? 'wd-field' : null, run.field?.kind === 'xe' || run.field?.kind === 'ta' ? 'wd-xe' : null, run.field && MERGE_KINDS.has(run.field.kind) ? 'wd-mergefield' : null, run.link ? 'wd-link' : null, run.ins ? 'wd-ins' : null, run.comments?.length ? 'wd-commented' : null].filter(Boolean).join(' ') || undefined}
      // The words a comment is about, marked as Word marks them.
      data-comments={run.comments?.length ? run.comments.join(' ') : undefined}
      data-kind={run.field && MERGE_KINDS.has(run.field.kind) ? run.field.kind : undefined}
      data-instr={run.field ? run.field.instr : undefined}
      data-xe={run.field?.kind === 'xe' || run.field?.kind === 'ta' ? '{ ' + run.field.instr.trim() + ' }' : undefined}
      data-name={run.field?.kind === 'ref' ? run.field.name : undefined}
      data-link={run.link || undefined}
      // Review → Language: the run's language for the page, and no red
      // underline under words marked not to be checked or marked as a
      // language the English dictionary would only call wrong.
      lang={run.lang || undefined}
      spellCheck={run.noProof || (run.lang && !/^en(?:-|$)/i.test(run.lang)) ? false : undefined}
      title={run.field
        ? (run.field.kind === 'ref' ? t('word.ref-name-ctrl', { name: run.field.name }) : run.field.instr.trim())
        : run.ins ? (run.ins.date ? t('word.inserted-author', { author: run.ins.author || t('common.someone'), when: formatWhen(run.ins.date) }) : t('word.inserted-by-author', { author: run.ins.author || t('common.someone') }))
        : run.formatChange && markupMode !== 'final' ? (run.formatChange.date ? t('word.formatted-author', { author: run.formatChange.author || t('common.someone'), when: formatWhen(run.formatChange.date) }) : t('word.formatted-by-author', { author: run.formatChange.author || t('common.someone') }))
        : (run.link ? t('word.ctrl-click-go') : undefined)}
      style={{
        fontWeight: run.bold ? 700 : undefined,
        fontStyle: run.italic ? 'italic' : undefined,
        textDecoration: [
          run.underline || (run.ins && markupMode === 'all') ? 'underline' : '',
          run.strike ? 'line-through' : '',
        ].filter(Boolean).join(' ') || undefined,
        // The engine reports `fontColour` as bare hex, the way the file
        // stores it; the size is in points, the way Word means it. The
        // painter used to read `colour` and paint the size in pixels, so
        // a colour never showed and 12 pt drew at two-thirds size.
        // A hyperlink is blue and underlined because its Hyperlink character
        // style says so — the engine folds that style into the run — and a
        // link without the style (a TOC entry) is as plain as Word draws it.
        color: run.ins && markupMode === 'all' ? authorColour(run.ins.author) : run.fontColour ? `#${run.fontColour}` : undefined,
        backgroundColor: run.highlight ? HIGHLIGHT_CSS[run.highlight] || run.highlight : undefined,
        fontFamily: run.sym ? `"${run.sym.font}"` : run.fontName || undefined,
        fontSize: run.fontSize ? `${run.fontSize}pt` : undefined,
        // A footnote reference sits superscript, a chemical formula sub.
        ...(run.vertAlign === 'superscript' ? { verticalAlign: 'super', fontSize: '0.65em' } : run.vertAlign === 'subscript' ? { verticalAlign: 'sub', fontSize: '0.65em' } : {}),
        textTransform: run.caps ? 'uppercase' : undefined,
        fontVariant: run.smallCaps ? 'small-caps' : undefined,
        ...(insHidden ? { display: 'inline-block', width: 0, overflow: 'hidden' } : {}),
        ...effectsStyle(run),
      }}
    >
      {withBreaks(run.text, hyph)}
    </span>
  );
}

/**
 * A text box's words when the edit space does not list them — a box in a
 * table cell, one holding a table — painted exactly like the body's, read
 * only: the engine cannot rebuild such a box, so the caret is kept out.
 */
/** A picture's bytes as PNG bytes, no larger than `max` pixels either way. */
async function asPng(bytes, max) {
  const url = URL.createObjectURL(new Blob([bytes]));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const scale = Math.min(1, max / Math.max(img.naturalWidth || 1, img.naturalHeight || 1));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
    canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
    canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    return blob ? new Uint8Array(await blob.arrayBuffer()) : null;
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * The watermark on a page: the header's words, faint and rising, or its
 * picture, centred inside the margins and washed out as Word draws one.
 */
function Watermark({ mark, top, height, section }) {
  if (mark.picture) {
    const w = mark.widthPx || 400;
    const h = mark.heightPx || 300;
    const mt = section?.margins?.top ?? 96;
    const mb = section?.margins?.bottom ?? 96;
    const y = top + mt + Math.max(0, (height - mt - mb - h) / 2);
    return <img className={`wd-watermark-pic${mark.washout ? ' washout' : ''}`} src={mark.picture} alt="" draggable={false} contentEditable={false} aria-hidden="true" style={{ top: Math.round(y), width: w, height: h }} />;
  }
  return (
    <div className="wd-watermark" contentEditable={false} aria-hidden="true" style={{ top: top + Math.round(height / 3), color: mark.colour || 'silver', transform: `rotate(${mark.rotation ?? 315}deg)` }}>
      {mark.text}
    </div>
  );
}

function LiteParagraphs({ paragraphs, styles }) {
  const ref = React.useRef(null);
  React.useLayoutEffect(() => {
    if (!ref.current) return;
    for (const p of ref.current.parentElement?.querySelectorAll('.wd-box-p') || []) {
      if (p.querySelector('.wd-tab')) scheduleTabs(p, p._tabs || null);
    }
  });
  return (
    <>
      <span ref={ref} hidden />
      {(paragraphs || []).map((p, i) => (
        <p key={i} className="wd-box-p" style={paragraphCss(p, styles)} ref={(el) => { if (el) el._tabs = tabStops(p, styles); }}>
          {(p.runs || []).length ? p.runs.map((run, j) => <RunSpan key={j} run={run} />) : <br />}
          {(p.images || []).map((image, j) => (
            <img key={j} className="wd-image" src={image.href} alt={image.name || ''} draggable={false} style={{ width: image.widthPx ? Math.min(image.widthPx, 640) : undefined, height: 'auto', maxWidth: '100%', display: 'block', margin: '4px 0' }} />
          ))}
        </p>
      ))}
    </>
  );
}

/**
 * The footnotes (or endnotes) under the body: a short rule, then each note's
 * paragraphs painted like the body's, its number drawn by the mark at its
 * head. Read-only, like the references that point at them.
 */
/** A note's words, for the dialog that changes them: every paragraph, the mark left out. */
const noteWords = (note) => (note.paragraphs || []).map((p) => p.text || '').join('\n').trim();

function Notes({ notes, kind, styles, onEdit, measure = false }) {
  if (!notes?.length) return null;
  return (
    <div className={`wd-notes wd-${kind}${measure ? ' wd-notes-measure' : ''}`} contentEditable={false} aria-hidden={measure || undefined}>
      {notes.map((note) => (
        <div key={note.id} className="wd-note" id={measure ? undefined : `wd-${kind}-${note.n}`} data-note={note.id} title={t('common.double-click-change')} onDoubleClick={() => onEdit?.(note)}>
          {note.paragraphs.map((p, i) => (
            <p key={i} className="wd-box-p" style={paragraphCss(p, styles)}>
              {(p.runs || []).length ? p.runs.map((run, j) => <RunSpan key={j} run={run} />) : <br />}
            </p>
          ))}
        </div>
      ))}
    </div>
  );
}

/**
 * A page's footnotes, at its foot: the notes whose references the layout
 * pass put on this page, drawn above the bottom margin under a short rule,
 * as Word draws them. The pass reserved the room, so the body stops above.
 */
function PageNotes({ notes, at, page, top, height, styles, onEdit }) {
  const mine = (notes || []).filter((note) => at?.[note.id] === page);
  if (!mine.length) return null;
  return (
    <div className="wd-pagenotes" contentEditable={false} style={{ top, height }}>
      <Notes notes={mine} kind="footnotes" styles={styles} onEdit={onEdit} />
    </div>
  );
}

/**
 * A paragraph — or, once the layout pass has split it at a line, its parts:
 * one element per page it spans, each carrying the block's index and the
 * character offset it starts at, so the caret's arithmetic is unchanged.
 * Memoised, and the split array keeps its identity while it is unchanged,
 * so a keystroke re-renders the one paragraph it touched.
 */
const Block = React.memo(function Block({ block, labels, styles, split, pickedImage = null, inner = null, markupMode = 'simple', place = null, g = null, anchorAt = null, kids = null, renderBlock = null, pickedIds = null, hyph = null }) {
  const extra = { g, anchorAt, kids, renderBlock, pickedIds, hyph };
  if (!split || !split.length) return <Part block={block} labels={labels} styles={styles} from={0} to={Infinity} first last pickedImage={pickedImage} inner={inner} markupMode={markupMode} place={place} {...extra} />;
  const bounds = [0, ...split, Infinity];
  return (
    <>
      {bounds.slice(0, -1).map((from, j) => (
        <Part key={j} block={block} labels={labels} styles={styles} from={from} to={bounds[j + 1]} first={j === 0} last={j === bounds.length - 2} pickedImage={pickedImage} inner={inner} markupMode={markupMode} {...extra} />
      ))}
    </>
  );
});

/**
 * Does the drawing float beside the words — square, tight or through wrap,
 * not centred? Then it goes into the paragraph before the words, as a CSS
 * float at its place, and the lines run round it (word/drawings.js). One in
 * the line, top and bottom, or centred is drawn after the words; one behind
 * or in front of them is laid on the page, not here.
 */
const floatsBeside = (d) => drawingLayer(d) === 'beside';

/**
 * A picture's box from what the file says about it, for one in the line or
 * under the words. The width is capped at the column; a picture taller than
 * the page's inside is drawn to fit it, its proportions kept — a sheet
 * cannot hold more, and a picture that ran over the edge was drawn across
 * two sheets (owner, 2026-09-20).
 */
function imageStyle(image, inner = null, inline = false) {
  let width = image.widthPx ? Math.min(image.widthPx, 640) : undefined;
  if (width && inner && image.heightPx && image.widthPx) {
    const height = image.heightPx * (width / image.widthPx);
    if (height > inner) width = Math.max(16, Math.floor(width * (inner / height)));
  }
  return { width, height: 'auto', maxWidth: '100%', ...(inline ? { display: 'inline-block', verticalAlign: 'baseline', margin: '6px 0' } : { display: 'block', margin: '6px 0' }) };
}

/** The paragraphs a paginator keeps with what follows, by convention as much as by w:keepNext. */
const KEEP_WITH_NEXT = /^(Heading[1-6]|Title|Subtitle)$/;

function Part({ block, labels, styles, from, to, first, last, pickedImage = null, inner = null, markupMode = 'simple', place = null, g = null, anchorAt = null, kids = null, renderBlock = null, pickedIds = null, hyph = null }) {
  const ref = React.useRef(null);
  const whole = first && last;
  const geom = g || GEOM_DEFAULT;
  const pick = (e, i, image) => {
    e.stopPropagation();
    e.currentTarget.dispatchEvent(new CustomEvent('wd-pick', { bubbles: true, detail: { block: block.index, image: i, id: image?.id ?? null, kind: image?.kind || 'picture', add: Boolean(e.shiftKey || e.ctrlKey || e.metaKey) } }));
  };
  const isPicked = (d, i) => (d?.id != null && pickedIds?.includes(d.id)) || (pickedImage === i && pickedImage != null);
  // A drawing beside the words keeps its room here — an empty float the
  // lines run round — and is itself laid on the page over it (DrawingLayer).
  const spacers = () => {
    const beside = [
      // A picture: at most the column (and 640 px), as the printout draws it.
      ...(block.images || []).filter((d) => drawingLayer(d) === 'beside').map((d) => {
        const scale = Math.min(1, Math.min(geom.columnWidthPx, 640) / Math.max(1, d.widthPx || 1));
        return { ...d, widthPx: (d.widthPx || 0) * scale, heightPx: (d.heightPx || 0) * scale };
      }),
      ...(block.textBoxes || []).filter((d) => drawingLayer(d) === 'beside'),
      ...(block.groups || []).filter((d) => drawingLayer(d) === 'beside'),
    ];
    return spacerStyles(beside, geom, anchorAt).map((s) => (
      <span key={`room-${s.side}`} className="wd-float wd-float-spacer" contentEditable={false} data-for={s.ids.join(',')} aria-hidden="true" style={s.style} />
    ));
  };
  const picture = (image, i) => {
    const layer = drawingLayer(image);
    if (layer === 'beside') return null;
    const style = layer === 'block'
        ? { ...imageStyle(image, inner, false), ...blockCss(image, geom), transform: turnCss(image) }
        : { ...imageStyle(image, inner, inlineRow), transform: turnCss(image) };
    return (
      <img
        key={i}
        className={`wd-image wd-drawing${isPicked(image, i) ? ' picked' : ''}`}
        contentEditable={false}
        data-image={i}
        data-drawing={image.id ?? undefined}
        data-kind={image.kind || 'picture'}
        src={image.href}
        alt={image.name || ''}
        draggable={false}
        // A VML picture — an old Word's, or a signature line — is drawn but not picked.
        onClick={image.vml ? undefined : (e) => pick(e, i, image)}
        // An embedded document opens in its own app.
        // A QR Code opens its dialog again, its text, level and colour as they were.
        onDoubleClick={image.object ? (e) => e.currentTarget.dispatchEvent(new CustomEvent('wd-open-object', { bubbles: true, detail: image.object }))
          : qrOf(image) ? (e) => e.currentTarget.dispatchEvent(new CustomEvent('wd-edit-qr', { bubbles: true, detail: { block: block.index, image: i, qr: qrOf(image), size: Math.round(image.widthPx || 192) } })) : undefined}
        title={image.signatureLine ? (image.signatureLine.signer ? t('word.signature-line-signer', { signer: image.signatureLine.signer }) : t('word.signature-line-signed')) : undefined}
        style={style}
      />
    );
  };
  const kidsOf = (box) => (box?.blocks && kids ? kids[box.blocks.join(',')] || null : null);
  const renderLite = (paragraphs) => <LiteParagraphs paragraphs={paragraphs} styles={styles} />;
  const textBox = (box, i, layer) => (layer === 'beside' ? null : (
    <TextBox
      key={`b${i}`}
      box={box}
      block={block.index}
      kids={kidsOf(box)}
      renderBlock={renderBlock}
      renderLite={renderLite}
      picked={isPicked(box, -1)}
      style={layer === 'block' ? { ...blockCss(box, geom), maxWidth: '100%' } : { margin: '6px 0' }}
    />
  ));
  const groupBox = (grp, i, layer) => (layer === 'beside' ? null : (
    <GroupBox
      key={`g${i}`}
      group={grp}
      block={block.index}
      kidsOf={kidsOf}
      renderBlock={renderBlock}
      renderLite={renderLite}
      picked={isPicked(grp, -1)}
      style={layer === 'block' ? blockCss(grp, geom) : { margin: '6px 0' }}
    />
  ));
  const runs = whole ? block.runs || [] : sliceRuns(block.runs, from, to);
  const hasTabs = runs.some((r) => r.text && r.text.includes('\t'));
  React.useLayoutEffect(() => {
    if (hasTabs && ref.current) scheduleTabs(ref.current, tabStops(block, styles));
  });
  const style = paragraphCss(block, styles);
  // A drop cap's own paragraph floats beside the words that follow it — the
  // CSS class gives it its float and its close line-height, but the space
  // the engine put above and below the ORIGINAL paragraph would otherwise
  // land here too and push the body down a line for nothing, so it is
  // cleared for this half; the body paragraph keeps its own.
  if (block.dropCap) { style.marginTop = 0; style.marginBottom = 0; }

  // A list marker arrives as `{ label, indentPx, bullet }` — the text to draw,
  // how far in it sits, and whether it is a bullet or a number. Drawing the
  // object itself is a React crash, and it was one: pressing "Bulleted list"
  // took the whole page down.
  const mark = labels?.[block.index];
  const label = typeof mark === 'string' ? mark : mark?.label ?? null;
  const markerIndent = typeof mark === 'object' && mark?.indentPx ? mark.indentPx : null;
  // The marker hangs to the left of the text by the level's hanging indent —
  // Word's bullet at a quarter inch with the text at a half — so the text
  // starts at the indent and the bullet sits in the space before it.
  const markerHang = typeof mark === 'object' && mark?.hangingPx ? Math.round(mark.hangingPx) : null;
  // A right-to-left paragraph's marker hangs at the right, where it starts.
  const rtl = style.direction === 'rtl';
  const listStyle = markerIndent ? { ...style, [rtl ? 'marginRight' : 'marginLeft']: markerIndent, ...(markerHang ? { textIndent: -markerHang } : {}) } : style;
  // A continuation starts flush, without the space before; a part that goes
  // on ends without the space after, its last line justified like the rest.
  const flowStyle = whole
    ? listStyle
    : {
        ...listStyle,
        ...(first ? {} : { textIndent: 0, marginTop: 0 }),
        ...(last ? {} : { marginBottom: 0, ...(style.textAlign === 'justify' ? { textAlignLast: 'justify' } : {}) }),
      };
  // A frame placed on the page stands where the frame says, out of the
  // flow; an envelope's own words move across to its margin.
  const partStyle = place?.kind === 'frame'
    ? { ...flowStyle, position: 'absolute', left: place.left, top: place.top, width: place.width, height: place.height, margin: 0, overflow: place.height ? 'hidden' : undefined, boxSizing: 'border-box', zIndex: 1 }
    : place?.kind === 'shift' ? { ...flowStyle, left: place.dx } : flowStyle;
  // The pictures drawn under the words continue the paragraph's address
  // space after its text — offset `length + i` is picture i, and the text
  // boxes come after every picture — so a split between two picture lines
  // (a sheet of scanned cards, two to a line) sends the pictures after it to
  // the next page and keeps the ones before it. The pass reads the two
  // lengths off the element.
  const length = (block.runs || []).reduce((n, r) => n + (r.text ?? '').length, 0);
  const images = block.images || [];
  const inlineRow = length === 0;
  const tail = length + images.length;
  const layers = images.map((image) => drawingLayer(image));
  const under = images.map((image, i) => (layers[i] === 'inline' || layers[i] === 'block') && from <= length + i && length + i < to);
  const boxesHere = from <= tail && tail < to;
  const boxLayers = (block.textBoxes || []).map((box) => drawingLayer(box));
  const groupLayers = (block.groups || []).map((grp) => drawingLayer(grp));
  const flowing = (l) => l === 'block' || l === 'inline';
  const drawsUnder = under.some(Boolean) || (boxesHere && (boxLayers.some(flowing) || groupLayers.some(flowing)));
  return (
    <p
      ref={ref}
      className={`wd-block${place?.kind === 'frame' ? ' wd-frame' : ''}${block.dropCap ? ' wd-dropcap' : ''}${block.dropCap?.kind === 'margin' ? ' wd-dropcap-margin' : ''}${block.tracked && markupMode !== 'final' && markupMode !== 'original' ? ' wd-changebar' : ''}${block.tracked?.mark && markupMode === 'all' ? (block.tracked.mark === 'deleted' ? ' wd-mark-del' : ' wd-mark-ins') : ''}`}
      data-block={block.index}
      data-style={block.style || 'Normal'}
      data-heading={block.headingLevel || (/^Heading\d$/.test(block.style || '') ? block.style.slice(7) : undefined)}
      {...headingRole(block.style)}
      data-from={from > 0 ? from : undefined}
      data-length={images.length || block.textBoxes?.length || block.groups?.length ? length : undefined}
      data-tail={images.length || block.textBoxes?.length || block.groups?.length ? tail : undefined}
      data-part={whole ? undefined : first ? 0 : 1}
      data-break={first && block.pageBreakBefore ? '1' : undefined}
      data-keep={block.keepNext || KEEP_WITH_NEXT.test(block.style || '') ? '1' : undefined}
      data-keeplines={block.keepLines ? '1' : undefined}
      dir={rtl ? 'rtl' : undefined}
      style={partStyle}
    >
      {/* Floats first, so the lines that follow run round them. */}
      {first ? spacers() : null}
      {first && label ? <span className="wd-marker" contentEditable={false} style={markerHang ? { display: 'inline-block', minWidth: markerHang, whiteSpace: 'nowrap', textIndent: 0, marginRight: 0 } : undefined}>{label}</span> : null}

      {/*
        A paragraph with no words needs a line to have a height and to hold
        the caret — unless pictures under the words give it both: a line
        break there put an empty line above every inserted picture.
      */}
      {runs.length ? (() => {
        // Each run's offset in the block rides an equation's host, so a click
        // on it and the selection's highlight know which character it is.
        let at = whole ? 0 : from;
        return runs.map((run, i) => {
          const here = at;
          at += (run.text ?? '').length;
          return <RunSpan key={i} run={run} markupMode={markupMode} at={here} hyph={hyph} />;
        });
      })() : drawsUnder ? null : <br />}
      {/*
        Pictures, charts and shapes in the line or under the words sit under
        the paragraph's text as blocks. Not editable: the caret has no
        business inside a picture, and letting the browser put it there is
        how an image gets deleted by a stray Backspace. Each goes in the part
        whose range holds it.
      */}
      {images.map((image, i) => (under[i] ? picture(image, i) : null))}
      {boxesHere ? (block.textBoxes || []).map((box, i) => (flowing(boxLayers[i]) ? textBox(box, i, boxLayers[i]) : null)) : null}
      {boxesHere ? (block.groups || []).map((grp, i) => (flowing(groupLayers[i]) ? groupBox(grp, i, groupLayers[i]) : null)) : null}
    </p>
  );
}

function FindPanel({ state, onChange, onClose, onReplaceAll }) {
  return (
    <div className="wd-find">
      <Icon name="find" size={14} />
      <input
        autoFocus
        className="rw-input"
        placeholder={t('common.find')}
        value={state.find}
        onChange={(e) => onChange({ ...state, find: e.target.value })}
      />
      <input
        className="rw-input"
        placeholder={t('common.replace-with')}
        value={state.replace}
        onChange={(e) => onChange({ ...state, replace: e.target.value })}
      />
      <Button label={t('common.replace-all')} primary onClick={onReplaceAll} disabled={!state.find} />
      <Button icon="close" title={t('common.close')} onClick={onClose} />
    </div>
  );
}

const CSS = `
/* A row: the Navigation Pane at the left of the page, the Selection Pane at
   its right. The page's own column is .wd-scroll's, below. */
.wd { flex: 1; display: flex; flex-direction: row; min-width: 0; min-height: 0; position: relative; }
/* A column, so the ruler sits above the page and the page is as tall as its
   content: as a row's flex item the page was stretched to the viewport's
   height — a fixed height — and a long document ran out of the bottom of it. */
.wd-scroll { flex: 1; overflow: auto; padding: 26px 0 40px; display: flex; flex-direction: column; align-items: safe center; background: var(--window); }
/* Pages side by side: centred while they fit, from the start once they do
   not (a row of Side to Side scrolls sideways), with the desk at each side. */
.wd-scroll.wd-grid { align-items: safe center; padding-left: 20px; padding-right: 20px; }
.wd-page {
  background: #fff; color: #111; border-radius: 2px; flex: none;
  /* A sheet of paper on a desk: a close shadow for the edge, a wide soft one for the lift. */
  box-shadow: 0 0 0 1px rgba(15, 20, 30, 0.05), 0 2px 6px rgba(15, 20, 30, 0.07), 0 14px 36px rgba(15, 20, 30, 0.1);
  outline: none; font-family: Calibri, "Segoe UI", system-ui, sans-serif; font-size: 15px;
  line-height: 1.5; caret-color: var(--accent); position: relative;
}
/* In print layout the flow is transparent and the sheets are drawn behind it, one per page. */
.wd-page.paged { background: transparent; box-shadow: none; }
/* View → Immersive Reader: the words in a column of their own on a page
   colour that is easier on the eyes, larger, with room between letters,
   words and lines when Text Spacing is on, and syllables shown as dots. */
.wd.immersive .wd-scroll { background: var(--ir-back); padding: 0; }
.wd.immersive .wd-page { box-shadow: none; border-radius: 0; background: var(--ir-back); color: var(--ir-ink); font-size: 1.15em !important; max-width: calc(100% - 32px); margin: 0 auto; }
.wd.immersive { --ir-back: #ffffff; --ir-ink: #111111; }
.wd.immersive.ir-sepia { --ir-back: #f4ecd8; --ir-ink: #5b4636; }
.wd.immersive.ir-inverse { --ir-back: #1e1e1e; --ir-ink: #f0f0f0; }
.wd.immersive.ir-sepia .wd-page *, .wd.immersive.ir-inverse .wd-page * { color: var(--ir-ink) !important; background-color: transparent !important; }
.wd.immersive.ir-spacing .wd-page { letter-spacing: 0.05em; word-spacing: 0.2em; }
.wd.immersive.ir-spacing .wd-page .wd-block { line-height: 1.9 !important; }
.wd.immersive.ir-syllables .wd-shy::after { content: '·'; opacity: 0.6; }
.wd.immersive .wd-band, .wd.immersive .wd-sheet { display: none; }
.wd-linefocus > div { position: fixed; z-index: 6; pointer-events: none; background: rgba(0, 0, 0, 0.72); }
.wd-linefocus > .wd-linefocus-band { background: transparent; box-shadow: 0 0 0 1px rgba(255, 255, 255, 0.06); }
/* View → Gridlines: a quarter-inch grid over the words' area of each page,
   to line drawings up by eye. On screen only, as in Word; it never prints. */
.wd-gridlines, .wd-page.gridlines:not(.paged) {
  background-image:
    linear-gradient(to right, rgba(43, 95, 217, 0.16) 1px, transparent 1px),
    linear-gradient(to bottom, rgba(43, 95, 217, 0.16) 1px, transparent 1px);
  background-size: 24px 24px;
}
.wd-gridlines { position: absolute; pointer-events: none; }
.wd-page.gridlines:not(.paged) { background-color: #fff; background-origin: content-box; background-clip: content-box; }
@media print { .wd-gridlines { display: none; } }
/* Review → Track Changes: a paragraph carrying a change wears a bar in the
   margin, All Markup and Simple Markup alike — Word's own change bar, one
   per PARAGRAPH here rather than per line (a stated simplification). */
/* Word draws a change bar out in the left margin, clear of the words. */
.wd-block.wd-changebar { position: relative; }
.wd-block.wd-changebar::before { content: ""; position: absolute; left: -14px; top: 0; bottom: 0; width: 2px; background: #2b5fd9; pointer-events: none; }
:root[data-theme='dark'] .wd-block.wd-changebar::before { background: #6f9bff; }
/* All Markup: a paragraph mark put in or taken out while tracking, as Word draws it — a ¶ underlined or struck through, taking no room. */
.wd-block.wd-mark-ins::after, .wd-block.wd-mark-del::after { content: '¶'; color: #2b5fd9; display: inline-block; width: 0; text-indent: 0; transform: translateX(2px); font-weight: 400; }
.wd-block.wd-mark-ins::after { text-decoration: underline; }
.wd-block.wd-mark-del::after { text-decoration: line-through; }
.wd-del { cursor: default; }
.wd-sheet {
  position: absolute; left: 0; right: 0; z-index: 0; background: #fff; border-radius: 2px; pointer-events: none;
  box-shadow: 0 0 0 1px rgba(15, 20, 30, 0.05), 0 2px 6px rgba(15, 20, 30, 0.07), 0 14px 36px rgba(15, 20, 30, 0.1);
}
:root[data-theme='dark'] .wd-sheet { background: #f7f7f5; }
/* The page borders: a frame in the margins, over the sheet and under nothing it could hide. */
.wd-pgborders { position: absolute; z-index: 1; box-sizing: border-box; pointer-events: none; }
/* Line numbers: a column down the left margin, each beside the line it counts. */
.wd-linenos { position: absolute; top: 0; width: 28px; z-index: 1; pointer-events: none; user-select: none; }
.wd-linenos span { position: absolute; left: 0; width: 28px; text-align: right; font: 11px Calibri, "Segoe UI", sans-serif; color: #8a8f98; }
/* Headers and footers sit in the margins, greyed while the body has the caret. */
.wd-band { position: absolute; left: 0; right: 0; z-index: 1; color: #777; font-size: 13px; line-height: 1.35; user-select: none; cursor: default; }
.wd-band .wd-band-line { margin: 0; padding: 0 var(--wd-margin-right, 96px) 0 var(--wd-margin-left, 96px); min-height: 1.2em; white-space: pre-wrap; }
.wd-band .wd-band-tabbed { display: grid; grid-template-columns: 1fr auto 1fr; column-gap: 8px; }
.wd-band .wd-band-cell:nth-child(2) { text-align: center; }
.wd-band .wd-band-cell:nth-child(3) { text-align: end; }
.wd-band:hover { color: #333; }
.wd.mode-web .wd-band, .wd.mode-draft .wd-band, .wd.mode-read .wd-band, .wd.mode-outline .wd-band { display: none; }
:root[data-theme='dark'] .wd-page { background: #f7f7f5; }
/* pre-wrap: a run of spaces, a line break inside a paragraph (w:br) and a tab
   all mean what they meant in Word, instead of collapsing to one space. */
.wd-block { margin: 0 0 0.55em; min-height: 1.2em; white-space: pre-wrap; }
/* A drop cap's letter: its own tiny paragraph, floated so the body
   paragraph after it wraps round it exactly as the browser wraps text
   round any float. "In margin" then paints it shifted fully out of that
   reserved space by its own rendered width — a transform costs no layout
   pass, unlike measuring the glyph to write a pixel margin. */
.wd-block.wd-dropcap { float: left; margin: 0 6px 0 0; padding: 0; line-height: 0.8; }
.wd-block.wd-dropcap-margin { transform: translateX(-100%); }
.wd-block.wd-dropcap[dir="rtl"] { float: right; margin: 0 0 0 6px; }
.wd-block.wd-dropcap-margin[dir="rtl"] { transform: translateX(100%); }
.wd-tab { display: inline-block; white-space: pre; tab-size: 0; overflow: hidden; vertical-align: baseline; min-width: 2px; }
.wd-tab[data-leader="dot"] { background: radial-gradient(circle, currentColor 0.6px, transparent 0.9px) 0 calc(100% - 3px) / 4px 2px repeat-x; }
.wd-tab[data-leader="hyphen"] { background: linear-gradient(currentColor, currentColor) 0 calc(100% - 3px) / 3px 1px repeat-x; }
.wd-tab[data-leader="underscore"] { border-bottom: 1px solid currentColor; }
.wd-marker { color: #555; margin-right: 6px; user-select: none; }
.wd-commented { background: rgba(250, 204, 21, 0.32); box-shadow: inset 0 -1px 0 rgba(202, 138, 4, 0.75); }
/* A picture: click to pick it; a picked one wears the accent. A float sits
   beside the words; one with no wrap sits behind or in front of them. */
.wd-image { cursor: default; }
.wd-image.picked { outline: 2px solid var(--accent); outline-offset: 2px; }
.wd-handles { position: absolute; z-index: 3; pointer-events: none; }
.wd-handle { position: absolute; width: 10px; height: 10px; background: #fff; border: 1.5px solid var(--accent); border-radius: 2px; box-sizing: border-box; pointer-events: auto; }
.wd-image.behind { opacity: .92; }
.wd-mounting { margin: 12px 0 0; font-size: 12px; color: var(--ink-3); user-select: none; }
/* A wrapper only so the status bar's columns chip has its own selector; it
   must not become an extra flex item of its own beside the chip it holds. */
.wd-columns-chip { display: contents; }

/* A watermark: the header's WordArt, drawn behind the body as Word does. */
.wd-watermark {
  position: absolute; left: 0; right: 0; top: 380px; text-align: center; pointer-events: none; user-select: none;
  font-family: Calibri, "Segoe UI", sans-serif; font-size: 150px; font-weight: 400; opacity: .35; letter-spacing: .02em; z-index: 0;
}
/* A picture watermark: centred, behind the words; washed out, a pale copy, as Word's washout makes it. */
.wd-watermark-pic { position: absolute; left: 50%; transform: translateX(-50%); pointer-events: none; user-select: none; z-index: 0; object-fit: contain; }
.wd-watermark-pic.washout { opacity: .32; filter: saturate(.7) brightness(1.1); }
.wd-page > .wd-block, .wd-page > .wd-table, .wd-page > .wd-notes { position: relative; z-index: 1; }
/* Footnote references and the notes themselves. */
.wd-noteref::after, .wd-notemark::after { content: attr(data-n); vertical-align: super; font-size: 0.65em; line-height: 0; }
.wd-noteref-char { font-size: 0; }
/* A field — a REF, a PAGE, anything cached by <w:fldSimple> — shaded grey the
   way Word shades every field, so its words read as computed rather than typed. */
.wd-field { background: rgba(0, 0, 0, 0.08); border-radius: 2px; }
/* A merge field reads as plain words, «chevrons» and all, the way Word draws
   one — until Mailings → Highlight Merge Fields shades every one grey. */
.wd-field.wd-mergefield { background: transparent; }
.wd-page.wd-mm-hl .wd-field.wd-mergefield { background: #d9d9d9; }
.wd-notes .wd-note { cursor: text; }
.wd-notemark::after { margin-right: 3px; }
.wd-notes { margin-top: 28px; padding-top: 6px; border-top: 1px solid #333; width: 33%; min-width: 220px; font-size: 0.85em; user-select: none; }
.wd-notes .wd-note { width: 300%; display: flow-root; }
.wd-notes .wd-box-p { margin: 0 0 3px; white-space: pre-wrap; }
/* Footnotes at the foot of their page: the copy in the flow is hidden and
   measured, and each page draws its own above the bottom margin. */
.wd-notes-measure { visibility: hidden; height: 0; overflow: hidden; margin: 0; padding: 0; border: 0; width: 100%; min-width: 0; pointer-events: none; }
.wd-notes-measure .wd-note { width: auto; }
.wd-pagenotes { position: absolute; left: var(--wd-margin-left, 96px); right: var(--wd-margin-right, 96px); display: flex; flex-direction: column; justify-content: flex-end; pointer-events: none; z-index: 1; }
.wd-pagenotes > .wd-notes { margin: 0; padding-top: 10px; border-top: 0; width: auto; min-width: 0; pointer-events: auto; }
.wd-pagenotes > .wd-notes::before { content: ''; display: block; width: 33%; min-width: 220px; border-top: 1px solid #333; margin-bottom: 6px; }
.wd-pagenotes .wd-note { width: auto; }
/* A text box: in flow under its paragraph, the caret kept out of it. */
.wd-textbox { display: block; box-sizing: border-box; padding: 4px 8px; max-width: 100%; overflow: hidden; user-select: none; }
.wd-textbox .wd-box-p { margin: 0; min-height: 1.2em; white-space: pre-wrap; }
/* WordArt's Transform: the words drawn along their path over the box, the
   straight ones kept for the caret, unseen until it goes in to edit them. */
.wd-textbox.wd-warped:not(.wd-warp-editing) :is(.wd-block, .wd-box-p) { opacity: 0; }
.wd-table { border-collapse: collapse; width: 100%; margin: 0.6em 0; }
.wd-table td { border: 1px solid #bbb; padding: 4px 7px; vertical-align: top; }
/* A table with its borders off — a sheet of labels — has no lines, only
   Word's View Gridlines: faint dashes that take no room and never print. */
.wd-table.wd-table-bare { margin: 0; }
.wd-table.wd-table-bare td { border: 0; outline: 1px dashed rgba(70, 120, 200, 0.35); outline-offset: -1px; }
.wd-page.wd-no-table-gridlines .wd-table.wd-table-bare td { outline: none; }
/* Table Layout → Draw Table and Eraser: the pen and the eraser over a table's cells. */
.wd-page.wd-table-pen table.wd-table td { cursor: crosshair; }
.wd-page.wd-table-eraser table.wd-table td { cursor: cell; }
.wd-cell-exact { display: flex; flex-direction: column; overflow: hidden; }
.wd-cell-exact > .wd-block { margin-top: 0; margin-bottom: 0; }
/* An envelope in front of the letter: its sheet at the envelope's size. */
.wd-sheet.wd-envelope-sheet { box-shadow: 0 0 0 1px rgba(15, 20, 30, 0.08), 0 2px 6px rgba(15, 20, 30, 0.08), 0 10px 28px rgba(15, 20, 30, 0.1); }
.wd-find {
  position: absolute; top: 12px; right: 22px; display: flex; align-items: center; gap: 7px;
  background: var(--surface); border: 1px solid var(--line); border-radius: var(--r-3);
  padding: 7px 10px; box-shadow: var(--shadow-2); z-index: 20;
}
.wd-find .rw-input { width: 160px; }
`;
