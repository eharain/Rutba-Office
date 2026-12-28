// The document service.
//
// Documents open, edit and save in Node, because the engines are Node
// engines — they inflate with zlib and work in Buffers — and because a
// 200 MB workbook has no business in a window's heap: on a thread of the
// main process's own (doc-worker.js), so the windows, the menu and mail are
// answered while a document is worked on. The renderer draws whatever view
// model comes back and sends back operations by name.
//
// Formats we cannot write are converted on open into ones we can: an .odt
// becomes a document, an .ods a workbook, a .csv a workbook. That way there is
// one editor per kind rather than one per format, and Save As is always honest
// about what it is about to write.

import fs from 'node:fs';
import { removeTree } from '@rutba/office-shell/electron/remove-tree';
import { findAll, includesFolded } from '@rutba/editing/find';
import os from 'node:os';
import path from 'node:path';
import { SheetView, workbookWithEntry, addWatches, removeWatch, resolveWatches, isDateFormat } from '@rutba/sheet-view';
import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { buildXlsx, buildDocx, colName } from '@rutba/ooxml/build';
/** The account's name, or nothing: a machine that refuses to say is not an error. */
function safeUserName() {
  try {
    // The screens build signs comments and changes as an invented person:
    // a published picture never carries the name of whoever ran it.
    if (process.env.RUTBA_SCREENS_AUTHOR) return process.env.RUTBA_SCREENS_AUTHOR;
    // Served to a browser, the person is not the one the server runs as.
    if (process.env.RUTBA_OFFICE_PERSON) return process.env.RUTBA_OFFICE_PERSON;
    return os.userInfo().username || '';
  } catch {
    return '';
  }
}

/** Who a comment is signed by: the account at the keyboard, as a tracked change is. */
const commentAuthor = () => safeUserName() || 'Rutba Office user';

import { OoxmlPackage } from '@rutba/ooxml/package';
import { compareDocx } from '@rutba/ooxml/compare';
import { parseRef, Workbook } from '@rutba/ooxml/workbook';
import { Deck, buildPptx, photoAlbum, renderSlide, renderThumbnail, previewIdea, TEMPLATES as DECK_TEMPLATES, THEMES as DECK_THEMES, PALETTES as DECK_PALETTES, FONT_PAIRS as DECK_FONT_PAIRS, EFFECT_PRESETS as DECK_EFFECTS } from '@rutba/presentation';
import { renderPdf } from '@rutba/doc-view/export/pdf';
import { deckFingerprint } from '@rutba/presentation/changes';
import { unicodeFont } from './system-fonts.js';
import { linearToOmml } from '@rutba/ooxml/math-linear';
import { ommlToMathml } from '@rutba/ooxml/math';
import { probeImage } from '@rutba/imaging/probe';
import { printHtml as sheetPrintHtml, printSummary as sheetPrintSummary, chooseOrientation as sheetOrientation, readPageSetup, writePageSetup } from '@rutba/sheet-view/print';
import { pixelsToCharWidth } from '@rutba/sheet-view/geometry';
import { sparklineShape } from '@rutba/sheet-view/sparkline';
import { applyFormat, ensureStylesPart } from '@rutba/sheet-view/styles-write';
import { parseChartXml } from '@rutba/drawing/ooxml';
import { presetPath } from '@rutba/drawing/presets';
import { parsePath as parseDeckPath } from '@rutba/presentation/points';

/** A preset's outline in a 21600-square, as an ODF reader without the preset draws it — null when none is drawn here. */
function presetOutlineCommands(preset) {
  const d = presetPath(preset, 0, 0, 21600, 21600);
  return d ? parseDeckPath(d, { w: 21600, h: 21600 }) : null;
}
import { deckPrintHtml, deckPrintSummary, deckPrintSetup } from '@rutba/presentation/print';

import { sniff, refineOoxml, kindFromExtension } from '@rutba/office-formats/sniff';
import { APPS } from '@rutba/office-formats/registry';
import { designedThemePart, readThemeDesign } from '@rutba/office-formats/themes';
import { readOdf } from '@rutba/office-formats/odf';
import { figuresGeometryXml } from '@rutba/office-formats/odf-geometry';
import { readOdt } from '@rutba/office-formats/odt';
import { odtToDocx } from '@rutba/office-formats/odt-docx';
import { readDocxDocument } from '@rutba/office-formats/docx-read';
import { writeOdtDocument } from '@rutba/office-formats/odt-write';
import { writeHtmlDocument, writePlainDocument, writeRtfDocument } from '@rutba/office-formats/doc-export';
import { readHtmlDocument } from '@rutba/office-formats/html-read';
import { pasteHtml } from '@rutba/office-formats/html-paste';
import { takeCopy, pasteCopy } from '@rutba/office-formats/own-copy';
import { readRtfDocument } from '@rutba/office-formats/rtf-read';
import { writeOds, validationToOdf, namedRangeToOdf, writeOdp } from '@rutba/office-formats/odf-write';
import { readDelimited, writeDelimited, readMarkdown, readPlain, writeMarkdown, decodeText, readText, encodeText } from '@rutba/office-formats/text';
import { delimitedDates } from './csv-dates.js';
import { plainFile, plainWords, plainBytes } from './plain-file.js';
import { markdownToParagraphs, paragraphsToMarkdown } from './markdown-bridge.js';
import { readMergeSource, writeMergeList } from './mailmerge-source.js';
import { contactsToSource, findDuplicates, MAIN_DOCUMENT_TYPES } from '@rutba/ooxml/mailmerge';
import { CompoundFile } from '@rutba/office-formats/cfb';
import { readWordDocument, wordKind } from '@rutba/office-formats/msword';
import { docModelToDocx } from '@rutba/office-formats/msdoc-docx';
import { decode1252 } from '@rutba/office-formats/codepage';
import { readXls, xlsKind } from '@rutba/office-formats/msxls';
import { xlsModelToXlsx } from '@rutba/office-formats/msxls-xlsx';
import { readLegacySheets, legacySheetsToXlsx } from '@rutba/office-formats/legacy-sheets';
import MDBReader from 'mdb-reader';
import { readPpt } from '@rutba/office-formats/msppt';
import { pptModelToDeck } from './legacy-deck.js';
import { isEncryptedPackage, decryptPackage, encryptPackage, EncryptedFileError, AGILE_DEFAULTS } from '@rutba/office-formats/crypt';
import { binaryEncryption, decryptBinary } from '@rutba/office-formats/crypt-binary';
import { collectPasswordHashes, rememberPasswordHash, offerPasswordSalt, newPasswordSpec } from '@rutba/ooxml/protection';
import { passwordHost } from './password-host.js';
import { randomBytes } from 'node:crypto';
import { readZip } from '@rutba/ooxml/zip';
import { drawablePicture, metafileKind, setPictureDecoder } from '@rutba/office-formats/picture';
import { decodePicture } from '@rutba/imaging/decode';
import { setPictureDrawer as lendDocumentPictures } from '@rutba/ooxml/document';
import { setPictureDrawer as lendSheetPictures } from '@rutba/drawing/shapes';
import { redactAction, inspectAction, deckReviewAction, reviewSummary } from './review-tools.js';
import * as deckCompare from '@rutba/presentation/compare';
import { createProofing } from './proofing.js';
import { TEMPLATES as GALLERY, CATEGORIES as GALLERY_CATEGORIES, templateById, templateForLegacy, readTemplate, thumbPath, templatePage } from '@rutba/templates/active';
import { needsFor } from '@rutba/templates/versions';
import { memoryFiles, MemoryFileError, addUnsavedSource, addBusySource, onDropped } from './memory-files.js';

// The folders an embedded object is written to for its app to open: each goes
// when Rutba Office ends. One still open in its app then is swept on a later
// start (office-shell temp-sweep.js).
const objectDirs = new Set();
process.once('exit', () => {
  for (const dir of objectDirs) {
    try { removeTree(dir); } catch { /* still open */ }
  }
});

// A picture kept as drawing calls (an EMF, a WMF) is drawn as an SVG, the
// same way in all three apps: Documents' and Worksheets' readers are lent the
// one drawer here, since neither package can depend on the one that has it.
lendDocumentPictures(drawablePicture);
lendSheetPictures(drawablePicture);
// A picture of a kind no window draws (a TIFF, a Targa) in a document: decoded by the reader Pictures and Image use.
setPictureDecoder((bytes, name) => ({ type: 'image/png', bytes: decodePicture(bytes, name, { png: true }).png }));

let seq = 0;
const KIND_FOR_APP = { word: 'doc', sheets: 'sheet', slides: 'deck' };

/** What each kind is called, and the app that opens it, for a window given the wrong one. */
const KIND_LABEL = { doc: 'a document', sheet: 'a workbook', deck: 'a presentation' };
const KIND_APP = { doc: APPS.word.short, sheet: APPS.sheets.short, deck: APPS.slides.short };

/**
 * The formats each kind can be written out as, besides its own.
 *
 * A converted file is told, on open, what will happen when it is saved, and
 * the window has to be told the truth: an .md or .rtf opened in Documents
 * saves back in its own format, and a format missing from this list cannot be
 * written, so it needs Save as.
 */
const EXPORTS = { doc: ['pdf', 'rtf', 'odt', 'txt', 'md', 'html'], sheet: ['csv', 'tsv', 'ods'], deck: ['odp'] };
// A file's second spelling writes the same format, to the name it has (B209).
const SPELLINGS = { htm: 'html', markdown: 'md' };
const formatName = (ext) => SPELLINGS[ext] || ext;

/** The ending of a file opened by its content, where it is none of the endings its kind is written under. */
function endingOf(filePath, format) {
  if (!filePath || !['txt', 'csv', 'tsv'].includes(format)) return null;
  const ext = path.extname(filePath).slice(1).toLowerCase();
  // A name that promises another kind of file (.docx, .db) is not a text file's own ending.
  const known = kindFromExtension(filePath);
  const taken = Object.values(EXPORTS).some((list) => list.includes(formatName(ext))) || (known && !['txt', 'csv', 'tsv'].includes(known));
  return taken ? null : { ext, format };
}

/** A text file's words as the document they are edited in, and a document's words as text again. */
const plainDocx = (text) => buildDocx({ paragraphs: blocksToParagraphs(readPlain(text.replace(/\n$/, '')).blocks), styles: true });
const wordsOf = (docx, title) => writePlainDocument({ ...readDocxDocument(Buffer.from(docx)), title }, { exact: true });

/** Blocks in the neutral reader shape → paragraphs `buildDocx` understands. */
function blocksToParagraphs(blocks) {
  const out = [];
  for (const b of blocks || []) {
    if (b.type === 'table') {
      for (const row of b.rows || []) {
        const cells = row.map((c) => (c.text ?? (c.runs || []).map((r) => r.text).join('')) || '');
        out.push({ text: cells.join('\t') });
      }
      continue;
    }
    if (b.type === 'list') {
      for (const item of b.items || []) out.push({ text: `• ${item.text ?? (item.runs || []).map((r) => r.text).join('')}` });
      continue;
    }
    const runs = (b.runs || []).map((r) => ({ text: r.text ?? '', bold: r.bold, italic: r.italic, underline: r.underline }));
    const text = b.text ?? runs.map((r) => r.text).join('');
    if (b.type === 'heading') out.push({ text, style: `Heading${Math.min(b.level || 1, 6)}`, bold: true, size: 20 - Math.min(b.level || 1, 5) * 2 });
    else if (b.type === 'code') out.push({ text: b.text, font: 'Consolas' });
    else if (b.type === 'rule') out.push({ text: '' });
    else out.push(runs.length > 1 ? { runs, text } : { text, ...(runs[0] || {}) });
  }
  return out.length ? out : [{ text: '' }];
}

/**
 * What a field of a delimited file is: a number only when it can be taken for
 * nothing else. 00123 is a code and keeps its zeros, 1,5 is not one thousand
 * and anything, and a number of more digits than a number holds is a card or
 * an account, which would come back with its end changed.
 */
function delimitedValue(value) {
  if (value == null || value === '') return null;
  const trimmed = String(value).trim();
  const plain = /^-?(?:(?:0|[1-9]\d*)(?:\.\d+)?|\.\d+)$/.test(trimmed);
  const grouped = /^-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/.test(trimmed);
  if (!plain && !grouped) return String(value);
  if (trimmed.replace(/[-.,]/g, '').replace(/^0+/, '').length > 15) return String(value);
  return Number(trimmed.replace(/,/g, ''));
}

/** Whether a cell still holds what this field of the file was read as. */
function stillAsRead(field, value) {
  const read = delimitedValue(field);
  return typeof read === 'number' ? read === value : (read ?? '') === (value ?? '');
}

/**
 * Rows of text → a one-sheet workbook, with numbers left as numbers, and
 * dates as dates where the column or the region settles which number is the
 * day (B95), each worn in the look the file wrote it in.
 */
function rowsToWorkbook(rows, name = 'Sheet1', { dates = false } = {}) {
  const found = dates ? delimitedDates(rows) : null;
  const styles = {};
  const cells = rows.map((row, r) => row.map((field, c) => {
    const date = found?.at(r, c);
    if (!date) return delimitedValue(field);
    styles[colName(c) + (r + 1)] = { numFmt: date.format };
    return date.value;
  }));
  return buildXlsx({ sheets: [{ name: name.slice(0, 31) || 'Sheet1', rows: cells, styles }] });
}

/**
 * An .ods as the workbook the engine reads: every sheet's values and
 * formulas, its merged ranges, the number format each styled cell wears,
 * and the named ranges the formulas refer to. Dates and times arrive as
 * serials, booleans as booleans.
 */
/**
 * Where a drawing on a sheet stands, as an xlsx marker: from a cell (its
 * anchor, or the sheet's corner) and an offset in pixels, walked across the
 * columns' and rows' sizes to the cell it lands in and the offset into it.
 */
function sheetMarker(sheet, row0, col0, xPx, yPx) {
  const colPx = (c) => sheet.widths?.[c] ?? 64;
  const rowPx = (r) => sheet.heights?.[r] ?? 20;
  let col = col0;
  let x = Math.max(0, xPx);
  while (x >= colPx(col) && col < 16383) { x -= colPx(col); col++; }
  let row = row0;
  let y = Math.max(0, yPx);
  while (y >= rowPx(row) && row < 1048575) { y -= rowPx(row); row++; }
  return { col, row, colOff: Math.round(x * 9525), rowOff: Math.round(y * 9525) };
}

/**
 * A sheet's drawings as the ODS writer takes them, from the workbook: each
 * at its place and size in pixels; a chart with its kind, title and the
 * ranges and values its series plot; a shape's geometry, fill, outline,
 * words, turn and own path; a picture's bytes. Groups, equations, ink and
 * the like are left out.
 */
function odsDrawingsOf(view, sheet) {
  const geo = view.geometry.get(sheet);
  const list = view.drawings.get(sheet) || [];
  if (!geo || !list.length) return [];
  const at = (m) => ({ x: geo.colOffset(m.col) + (m.colOffsetEmu || 0) / 9525, y: geo.rowOffset(m.row) + (m.rowOffsetEmu || 0) / 9525 });
  const hex = (c) => (c && c.type === 'srgb' && /^[0-9a-f]{6}$/i.test(c.value) ? '#' + c.value.toUpperCase() : null);
  const out = [];
  for (const d of list) {
    if (d.hidden || !d.from) continue;
    const a = at(d.from);
    const b = d.to ? at(d.to) : { x: a.x + (d.widthPx || 96), y: a.y + (d.heightPx || 48) };
    const box = { name: d.name || null, x: a.x, y: a.y, w: Math.max(1, b.x - a.x), h: Math.max(1, b.y - a.y) };
    try {
      if (d.kind === 'chart' && d.part && view.pkg.has(d.part)) {
        const xml = view.pkg.text(d.part);
        const spec = d.spec || parseChartXml(xml);
        // The ranges each series plots, from the chart part's own references.
        const sers = [...xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)].map((m) => m[1]);
        const refIn = (s, tag) => new RegExp(`<c:${tag}>[\\s\\S]*?<c:f>([^<]*)</c:f>`).exec(s)?.[1] || null;
        const kind = spec.type === 'pie' || spec.type === 'doughnut' || spec.type === 'line' || spec.type === 'area' || spec.type === 'scatter' ? spec.type : spec.type === 'bar' ? 'bar' : 'column';
        out.push({
          ...box, kind: 'chart',
          chart: {
            kind, title: spec.title || null, ...(spec.stacked ? { grouping: spec.percent ? 'percentStacked' : 'stacked' } : {}),
            categories: { ref: sers[0] ? refIn(sers[0], 'cat') || refIn(sers[0], 'xVal') : null, values: spec.categories || [] },
            series: (spec.series || []).map((s, i) => ({ name: s.name || `Series ${i + 1}`, nameRef: sers[i] ? refIn(sers[i], 'tx') : null, ref: sers[i] ? refIn(sers[i], 'val') || refIn(sers[i], 'yVal') : null, values: s.values || [] })),
          },
        });
      } else if (d.kind === 'image' && d.descriptor?.part && view.pkg.has(d.descriptor.part)) {
        const ext = d.descriptor.part.split('.').pop().toLowerCase();
        out.push({ ...box, kind: 'image', data: view.pkg.read(d.descriptor.part), contentType: ODF_PICTURE_TYPES[ext] || 'image/png' });
      } else if (d.kind === 'shape' && d.descriptor) {
        const s = d.descriptor;
        out.push({
          ...box, kind: 'shape', geometry: s.geometry || 'rect', fill: hex(s.fill) || (s.fill ? '#4472C4' : 'none'), stroke: hex(s.stroke), strokeWidth: s.strokeWidth || 1,
          text: s.text || '', rotation: s.rotation || 0, flipH: s.flipH, flipV: s.flipV, path: s.path || null,
        });
      }
    } catch {
      // A drawing that cannot be read for the file is left out; the rest are written.
    }
  }
  return out;
}

/**
 * An .ods sheet's drawings as the workbook writes them: a chart plotting
 * the cells it named, a shape in its fill and outline with its words, a
 * picture, a text box, a line — each from its cell, or the sheet's corner,
 * to where its size takes it. A drawing that cannot be written is left out.
 */
function odsDrawings(sheet, images) {
  const out = [];
  const hex = (c) => (typeof c === 'string' && /^#?[0-9a-f]{6}$/i.test(c) ? c.replace('#', '').toUpperCase() : null);
  for (const d of sheet.drawings || []) {
    const base = d.anchor || { row: 0, col: 0 };
    const box = d.type === 'line'
      ? { x: Math.min(d.x1, d.x2), y: Math.min(d.y1, d.y2), w: Math.abs(d.x2 - d.x1), h: Math.abs(d.y2 - d.y1) }
      : { x: d.x, y: d.y, w: d.w, h: d.h };
    const from = sheetMarker(sheet, base.row, base.col, box.x, box.y);
    const to = sheetMarker(sheet, base.row, base.col, box.x + Math.max(1, box.w), box.y + Math.max(1, box.h));
    const name = d.name || undefined;
    if (d.type === 'chart') {
      const c = d.chart;
      out.push({
        kind: 'chart', chartKind: c.kind, name, title: c.title || undefined, from, to, ...(c.grouping ? { grouping: c.grouping } : {}),
        categories: c.categories ? { ref: c.categories.ref || undefined, values: c.categories.values } : undefined,
        series: c.series.map((s) => ({ name: s.name, nameRef: s.nameRef || undefined, ref: s.ref || undefined, values: s.values })),
      });
    } else if (d.type === 'image') {
      const bytes = images.get(String(d.href).replace(/^\.\//, ''));
      const extension = String(d.href).split('.').pop().toLowerCase();
      if (bytes && ODF_PICTURE_TYPES[extension]) out.push({ kind: 'picture', name, bytes: Buffer.from(bytes), extension: extension === 'jpg' ? 'jpeg' : extension, from, to, widthPx: Math.round(box.w), heightPx: Math.round(box.h) });
    } else if (d.type === 'shape' || d.type === 'text' || d.type === 'line') {
      const fill = d.type === 'line' || d.type === 'text' ? 'none' : d.fill === 'none' ? 'none' : hex(d.fill) || hex(d.fill?.gradient?.start) || '729FCF';
      const lineColour = d.line === 'none' ? null : hex(d.line) || (d.type === 'shape' || d.type === 'line' ? '3465A4' : null);
      out.push({
        kind: 'shape', name, from, to,
        geometry: d.type === 'line' ? 'line' : d.type === 'text' ? 'rect' : ODF_SHAPES[d.geometry] || (/^ooxml-/.test(d.geometry || '') ? d.geometry.slice(6) : 'rect'),
        // A custom shape no preset names, drawn as its own outline.
        ...(d.type === 'shape' && d.figures && !ODF_SHAPES[d.geometry] && !/^ooxml-/.test(d.geometry || '') ? { geometryXml: figuresGeometryXml(d.figures, d.w, d.h) } : {}),
        fill,
        ...(d.fill?.gradient && d.type === 'shape' ? { gradient: odfGradient(d.fill.gradient) } : {}),
        ...(lineColour ? { line: { color: lineColour, width: d.lineWidth ? d.lineWidth * 0.75 : 0.75 } } : {}),
        text: (d.paragraphs || []).filter(Boolean).join(' ') || undefined,
        ...(d.type === 'text' ? { textColor: '000000' } : {}),
        ...(d.rotation ? { rotation: d.rotation, widthPx: Math.round(box.w), heightPx: Math.round(box.h) } : {}),
      });
    }
  }
  return out;
}

/**
 * How far a sheet reaches once its styled cells count: an empty cell given a
 * fill or a border is part of what is saved. Within reason past the words: a
 * style run far down a sheet is a band, not cells to write one by one.
 */
function styledBounds(view, name, bounds) {
  let { maxRow, maxCol } = bounds;
  const reach = (r, c) => {
    if (r > bounds.maxRow + 1000 || c > bounds.maxCol + 64) return;
    maxRow = Math.max(maxRow, r);
    maxCol = Math.max(maxCol, c);
  };
  for (const key of view.cellStyles.get(name)?.keys() || []) {
    const at = parseRef(key);
    reach(at.row, at.col);
  }
  const { part } = view.workbook._sheetPart(name);
  for (const row of part.rows || []) {
    for (const m of String(row.inner || '').matchAll(/<c\b([^>]*)>/g)) {
      const r = /\br="([A-Z]+\d+)"/.exec(m[1]);
      if (!r || !/\bs="\d+"/.test(m[1])) continue;
      const at = parseRef(r[1]);
      reach(at.row, at.col);
    }
  }
  return { maxRow, maxCol };
}

/**
 * A cell's style as the grid reads it (sheet-view styles.js) as the look an
 * .ods cell style writes (odf-write.js): its words, fill, borders and
 * alignment; null when it has none of them.
 */
function odsLookOf(style) {
  if (!style) return null;
  const f = style.font || {};
  const look = {};
  if (f.bold) look.bold = true;
  if (f.italic) look.italic = true;
  if (f.underline) look.underline = true;
  if (f.strike) look.strike = true;
  if (f.family) look.font = f.family;
  if (f.sizePt) look.size = f.sizePt;
  if (f.colour && /^#[0-9a-f]{6}$/i.test(f.colour) && f.colour.toUpperCase() !== '#000000') look.color = f.colour.toUpperCase();
  if (style.fill?.colour && /^#[0-9a-f]{6}$/i.test(style.fill.colour)) look.fill = style.fill.colour.toUpperCase();
  const borders = {};
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const e = style.border?.[side];
    if (!e) continue;
    borders[side] = { style: e.style === 'double' ? 'double' : e.style === 'dotted' ? 'dotted' : e.style === 'dashed' ? 'dashed' : e.widthPx >= 3 ? 'thick' : e.widthPx >= 2 ? 'medium' : 'thin', colour: e.colour || '#000000' };
  }
  if (Object.keys(borders).length) look.borders = borders;
  const a = style.align || {};
  if (['left', 'center', 'right', 'justify'].includes(a.horizontal)) look.align = a.horizontal;
  if (['top', 'center', 'bottom'].includes(a.vertical)) look.valign = a.vertical;
  if (a.wrap) look.wrap = true;
  return Object.keys(look).length ? look : null;
}

/** A cell's look as an .ods gives it (odf.js readCellLooks), as the grid's Format Cells delta. */
export function lookDelta(look) {
  const delta = {
    bold: look.bold, italic: look.italic, underline: look.underline, strike: look.strike,
    fontName: look.font, fontSize: look.size, fontColour: look.color, fill: look.fill,
    border: look.borders, align: look.align, valign: look.valign, wrap: look.wrap,
  };
  for (const k of Object.keys(delta)) if (delta[k] === undefined) delete delta[k];
  return delta;
}

/** A sheet's validation rules as the workbook writes them, each with the cells that wear it. */
function odsValidations(sheet, rules) {
  const byName = new Map();
  for (const v of sheet.validated || []) {
    if (!rules?.get(v.name)) continue;
    const start = `${colName(v.left)}${v.top + 1}`;
    const whole = v.right === v.left && v.bottom === v.top ? start : `${start}:${colName(v.right)}${v.bottom + 1}`;
    byName.set(v.name, [...(byName.get(v.name) || []), whole]);
  }
  return [...byName].map(([name, refs]) => ({ ...rules.get(name), sqref: refs.join(' ') }));
}

/**
 * What a sheet format has no place for, of what this workbook holds, so Save
 * can say so before it is written rather than after it is gone.
 */
function sheetLosses(view, ext, session) {
  const lost = new Set();
  const names = view.sheetNames();
  const plain = ext === 'csv' || ext === 'tsv';
  const wb = view.workbook;
  const hasList = (map, name) => Boolean(map?.get(name)?.length);
  if (plain) {
    if (names.length > 1) lost.add('sheets');
    const name = view.activeSheet;
    const { maxRow, maxCol } = view.bounds;
    // The workbook's own default look (its font and size) is no formatting
    // of a cell's: a date read from the file wears it with its date format.
    const plain = odsLookOf(view.styles?.byStyleIndex?.[0]) || {};
    const looked = (style) => {
      const look = odsLookOf(style);
      return Boolean(look) && Object.keys(look).some((k) => JSON.stringify(look[k]) !== JSON.stringify(plain[k]));
    };
    scan: for (let r = 0; r <= maxRow; r++) {
      for (let c = 0; c <= maxCol; c++) {
        if (String(view.editValue(r, c)).startsWith('=')) lost.add('formulas');
        const format = view.formatFor(r, c);
        // A date's format is not lost: the field is written as the date shows (B95).
        if (looked(view.styleFor(r, c)) || (format && format !== 'General' && !isDateFormat(format))) lost.add('formatting');
        if (lost.has('formulas') && lost.has('formatting')) break scan;
      }
    }
    if (hasList(view.merges, name)) lost.add('merges');
    if (wb.comments(name).length) lost.add('comments');
    if (hasList(view.validations, name)) lost.add('validations');
    if (hasList(view.conditionals, name)) lost.add('conditional');
    if (odsDrawingsOf(view, name).length) lost.add('drawings');
    if (view.geo?.hiddenRows?.size || view.geo?.hiddenCols?.size) lost.add('hidden');
    if (wb.definedNames().some((n) => !n.name.startsWith('_xlnm'))) lost.add('names');
    return [...lost];
  }
  if (session.converted?.rulesNotRead) lost.add('validations');
  for (const name of names) {
    if (hasList(view.conditionals, name)) lost.add('conditional');
    if ((view.validations.get(name) || []).some((rule) => !validationToOdf(rule))) lost.add('validations');
    if (wb.frozenPane(name)?.rows || wb.frozenPane(name)?.cols) lost.add('frozen');
  }
  if (wb.tables().length) lost.add('tables');
  if (wb.definedNames().some((n) => !n.name.startsWith('_xlnm') && !namedRangeToOdf(n))) lost.add('names');
  return [...lost];
}

/**
 * An .ods as a workbook: the values, formulas, merges and number formats,
 * then what the sheet's layout said — its column widths, row heights, the
 * rows and columns it hides, the panes it keeps frozen, its drawings, and
 * each cell's look: its words, fill, borders and alignment.
 */
function odfSheetsToWorkbook(odf) {
  const sheets = odf.sheets || [];
  const EPOCH = Date.UTC(1899, 11, 30);
  const serialOf = (iso) => {
    const t = Date.parse(/T/.test(iso) ? `${iso}Z` : `${iso}T00:00:00Z`);
    return Number.isFinite(t) ? (t - EPOCH) / 86400000 : null;
  };
  const timeSerial = (dur) => {
    const m = /^PT(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(dur || '');
    return m ? (Number(m[1] || 0) * 3600 + Number(m[2] || 0) * 60 + Number(m[3] || 0)) / 86400 : null;
  };
  // A row height the default (20 px) does not give, kept.
  const tall = (s) => Object.entries(s.heights || {}).filter(([, px]) => Math.abs(px - 20) > 1);
  const built = buildXlsx({
    definedNames: odf.names || [],
    sheets: (sheets.length ? sheets : [{ name: 'Sheet1', rows: [] }]).map((s, i) => ({
      name: (s.name || `Sheet${i + 1}`).slice(0, 31),
      merges: s.merges || [],
      validations: odsValidations(s, odf.validations),
      ...(s.drawings?.length ? { drawings: odsDrawings(s, odf.images || new Map()) } : {}),
      styles: Object.fromEntries(Object.entries(s.formats || {}).map(([ref, numFmt]) => [ref, { numFmt }])),
      // The width the file keeps for a column that many pixels wide, by the
      // format's own formula, its padding in it; and each tall row's height.
      // Written with the sheet: set one at a time afterwards, each re-read
      // every column before it, and a sheet styled to its edge took minutes.
      widths: Object.fromEntries(Object.entries(s.widths || {}).map(([col, px]) => [colName(Number(col)), Math.max(0.5, pixelsToCharWidth(Math.round(px)))])),
      heights: Object.fromEntries(tall(s).map(([row, px]) => [row, Math.round(px * 0.75 * 100) / 100])),
      rows: (s.rows || []).map((row) =>
        row.map((cell) => {
          if (cell.covered) return null;
          if (cell.formula) return cell.formula.startsWith('=') ? cell.formula : '=' + cell.formula;
          if (cell.type === 'float' || cell.type === 'percentage' || cell.type === 'currency') return Number(cell.value ?? cell.text) || 0;
          if (cell.type === 'date' && cell.value) return serialOf(String(cell.value)) ?? cell.text ?? null;
          if (cell.type === 'time' && cell.value) return timeSerial(String(cell.value)) ?? cell.text ?? null;
          if (cell.type === 'boolean') return String(cell.value ?? cell.text).toLowerCase() === 'true' ? '=TRUE()' : '=FALSE()';
          return cell.text || null;
        })
      ),
    })),
  });
  const layouts = sheets.filter((s) => s.hiddenRows?.length || s.hiddenCols?.length || s.frozen || s.notes?.length);
  const looked = sheets.some((s) => Object.keys(s.looks || {}).length);
  if (!layouts.length && !looked) return built;
  const wb = Workbook.open(built);
  const names = wb.sheetNames();
  sheets.forEach((s, i) => {
    const name = names[i];
    if (!name) return;
    const { part } = wb._sheetPart(name);
    for (const col of s.hiddenCols || []) part.setColOutline(col, { hidden: true });
    if (s.hiddenRows?.length) wb.setRowsHidden(name, Math.min(...s.hiddenRows), Math.max(...s.hiddenRows), new Set(s.hiddenRows));
    if (s.frozen) wb.setFrozenPane(name, s.frozen.rows, s.frozen.cols);
    for (const n of s.notes || []) wb.setComment(name, `${colName(n.col)}${n.row + 1}`, { author: n.author, text: n.text });
  });
  // Each cell's look, through the grid's own Format Cells, so it reads back as the grid wrote it.
  if (looked) {
    ensureStylesPart(wb.pkg);
    let xml = wb.pkg.text('xl/styles.xml');
    // A look on a style already worked out is the style worked out: a sheet
    // shaded to its edge is thousands of cells wearing a handful of looks.
    const made = new Map();
    sheets.forEach((s, i) => {
      const name = names[i];
      if (!name) return;
      const { part } = wb._sheetPart(name);
      // Every cell's new style first, then each row written once: a read
      // after each write parsed the row again, cell after cell.
      const rows = new Map();
      for (const [cellRef, look] of Object.entries(s.looks || {})) {
        const { row, col } = parseRef(cellRef);
        const had = part.getCell(row, col)?.style;
        const base = had == null ? null : Number(had);
        const delta = lookDelta(look);
        const key = `${base}|${JSON.stringify(delta)}`;
        let index = made.get(key);
        if (index === undefined) {
          const out = applyFormat(xml, base, delta);
          xml = out.xml;
          index = out.index;
          made.set(key, index);
        }
        if (index !== base) {
          if (!rows.has(row)) rows.set(row, new Map());
          rows.get(row).set(col, index);
        }
      }
      for (const [row, styles] of rows) part.setCellStyles(row, styles);
    });
    wb.pkg.write_('xl/styles.xml', xml);
  }
  return wb.save();
}

/** An ODF custom shape's type as the DrawingML preset nearest it; LibreOffice's "ooxml-" names are the preset already. */
const ODF_SHAPES = {
  rectangle: 'rect', 'round-rectangle': 'roundRect', ellipse: 'ellipse', circle: 'ellipse', diamond: 'diamond',
  'isosceles-triangle': 'triangle', 'right-triangle': 'rtTriangle', trapezoid: 'trapezoid', parallelogram: 'parallelogram',
  pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon', cross: 'plus', star5: 'star5', star4: 'star4', star8: 'star8',
  'right-arrow': 'rightArrow', 'left-arrow': 'leftArrow', 'up-arrow': 'upArrow', 'down-arrow': 'downArrow', chevron: 'chevron',
  heart: 'heart', smiley: 'smileyFace', cloud: 'cloud', cube: 'cube', can: 'can', ring: 'donut', frame: 'frame',
};
const ODF_PICTURE_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };

/**
 * An ODF gradient as DrawingML's: linear at its angle turned to
 * DrawingML's (ODF counts counter-clockwise from top-to-bottom, DrawingML
 * clockwise from left-to-right), its border held in the start colour;
 * axial as start, end, start; radial, ellipsoid, square and rectangular
 * out from their centre, the end colour there.
 */
function odfGradient(g) {
  const hex = (c) => '#' + String(c).replace('#', '').toUpperCase();
  const b = g.border || 0;
  if (g.style === 'axial') {
    return { angle: (((90 - g.angle) % 360) + 360) % 360, stops: [{ pos: 0, color: hex(g.start) }, ...(b ? [{ pos: b / 2, color: hex(g.start) }] : []), { pos: 0.5, color: hex(g.end) }, ...(b ? [{ pos: 1 - b / 2, color: hex(g.start) }] : []), { pos: 1, color: hex(g.start) }] };
  }
  if (g.style === 'radial' || g.style === 'ellipsoid' || g.style === 'square' || g.style === 'rectangular') {
    return { path: g.style === 'square' || g.style === 'rectangular' ? 'rect' : 'circle', center: { x: g.cx, y: g.cy }, stops: [{ pos: 0, color: hex(g.end) }, ...(b ? [{ pos: 1 - b, color: hex(g.start) }] : []), { pos: 1, color: hex(g.start) }] };
  }
  return { angle: (((90 - g.angle) % 360) + 360) % 360, stops: [{ pos: 0, color: hex(g.start) }, ...(b ? [{ pos: b, color: hex(g.start) }] : []), { pos: 1, color: hex(g.end) }] };
}

/**
 * An .odp as a deck: blank slides at the presentation's own page size, and
 * on each the drawings where they stood, in their order — text boxes (a
 * title larger), pictures, shapes in their fill and outline with their
 * words, lines and tables — and the speaker's notes. A drawing that will
 * not convert is left out and the rest kept.
 */
function odpSlidesToDeck(odf) {
  const slides = odf.slides?.length ? odf.slides : [{ shapes: [], notes: '' }];
  const size = odf.size || { width: 1280, height: 720 };
  const deck = Deck.open(buildPptx({
    title: odf.meta?.title || 'Presentation',
    size: { cx: Math.round(size.width * 9525), cy: Math.round(size.height * 9525) },
    slides: slides.map(() => ({ layout: 'blank' })),
  }));
  const textSize = (role) => (role === 'title' ? 36 : role === 'subtitle' ? 24 : 18);
  slides.forEach((slide, i) => {
    for (const sh of slide.shapes || []) {
      try {
        const box = { x: Math.round(sh.x), y: Math.round(sh.y), w: Math.max(1, Math.round(sh.w)), h: Math.max(1, Math.round(sh.h)) };
        if (sh.type === 'text') {
          deck.addTextBox(i, { ...box, name: sh.name || 'TextBox', paragraphs: (sh.paragraphs.length ? sh.paragraphs : ['']).map((t) => ({ runs: [{ text: t, size: textSize(sh.role) }] })) });
        } else if (sh.type === 'image') {
          const data = odf.images.get(String(sh.href).replace(/^\.\//, ''));
          const contentType = ODF_PICTURE_TYPES[String(sh.href).split('.').pop().toLowerCase()];
          if (data && contentType) deck.addPicture(i, { ...box, name: sh.name || 'Picture', data: Buffer.from(data), contentType });
        } else if (sh.type === 'shape') {
          const preset = ODF_SHAPES[sh.geometry] || (/^ooxml-/.test(sh.geometry) ? sh.geometry.slice(6) : 'rect');
          // LibreOffice's own default look where the style says nothing.
          const id = deck.addShape(i, {
            ...box, preset, name: sh.name || null,
            fill: sh.fill === 'none' ? 'none' : typeof sh.fill === 'string' ? sh.fill : sh.fill?.gradient ? sh.fill.gradient.start : '#729FCF',
            line: sh.line === 'none' ? 'none' : { color: sh.line || '#3465A4', width: sh.lineWidth ? sh.lineWidth * 0.75 : 1 },
            text: sh.paragraphs?.some(Boolean) ? sh.paragraphs.map((t) => ({ align: 'center', runs: [{ text: t }] })) : null,
          });
          // A gradient, as its style made it.
          if (sh.fill?.gradient) deck.setShapeStyle(i, id, { fill: { gradient: odfGradient(sh.fill.gradient) } });
          // A custom shape no preset names, drawn as its own outline.
          if (sh.figures && !ODF_SHAPES[sh.geometry] && !/^ooxml-/.test(sh.geometry || '')) deck.setShapePath(i, id, { figures: sh.figures, w: box.w, h: box.h });
          // Turned as it was.
          if (sh.rotation) deck.rotateShapes(i, [id], sh.rotation);
        } else if (sh.type === 'line') {
          deck.addShape(i, {
            preset: 'line', name: sh.name || null,
            x: Math.round(Math.min(sh.x1, sh.x2)), y: Math.round(Math.min(sh.y1, sh.y2)), w: Math.round(Math.abs(sh.x2 - sh.x1)), h: Math.round(Math.abs(sh.y2 - sh.y1)),
            fill: 'none', line: sh.line === 'none' ? 'none' : { color: sh.line || '#3465A4', width: sh.lineWidth ? sh.lineWidth * 0.75 : 1 },
          });
        } else if (sh.type === 'chart') {
          // A chart, with the data its own table held.
          deck.addChart(i, {
            ...box, type: sh.chart.kind, title: sh.chart.title || null, grouping: sh.chart.grouping || null,
            categories: sh.chart.categories?.values || sh.chart.series[0].values.map((_, k) => String(k + 1)),
            series: sh.chart.series.map((s) => ({ name: s.name, values: s.values.map((v) => v ?? 0) })),
          });
        } else if (sh.type === 'table' && sh.rows.length) {
          const cols = Math.max(1, ...sh.rows.map((r) => r.length));
          deck.addTable(i, { ...box, rows: sh.rows.length, cols, cells: sh.rows.map((r) => Array.from({ length: cols }, (_, c) => r[c] ?? '')) });
        }
      } catch {
        // A drawing this cannot express is left out; the slide keeps the rest.
      }
    }
    if (slide.notes) deck.setNotes(i, slide.notes);
    // Its background, a colour or a gradient.
    try {
      if (slide.background?.colour) deck.setBackground(i, { colour: String(slide.background.colour).replace('#', '').toUpperCase() });
      else if (slide.background?.gradient) {
        const g = odfGradient(slide.background.gradient);
        deck.setBackground(i, { gradient: { ...g, stops: g.stops.map((s) => ({ pos: s.pos, colour: s.color.replace('#', '') })) } });
      }
    } catch {
      // A background this cannot write leaves the slide's master's.
    }
  });
  return deck.save();
}

// Word 97 separates paragraphs with CR, and litters the stream with field
// and bookmark control codes. Splitting on all of them gives readable lines.
const PARAGRAPH_MARKS = new RegExp('[\\u0000-\\u0008\\u000b\\u000c\\u000d\\u000e-\\u001f]', 'g');

/**
 * A Word binary document of any age — 97-2003, 6.0/95, 2.0 and 1.x, Windows
 * Write, Word for DOS — read in full and written as the .docx this suite
 * edits. A password-protected one is refused with `locked`.
 */
function wordDocumentToDocx(bytes, shown, locked) {
  let model;
  try {
    model = readWordDocument(new Uint8Array(bytes));
  } catch (err) {
    if (err.encrypted) throw new Error(locked);
    throw new Error(`${shown} could not be read: ${err.message}.`, { cause: err });
  }
  return { kind: 'doc', bytes: Buffer.from(docModelToDocx(model)), source: 'doc', converted: { from: model.format === 'write' ? 'wri' : 'doc', format: model.format } };
}

/**
 * An Excel binary workbook of any age — 97-2003, 5.0/95, 2.1 to 4.0 — read
 * in full and written as the .xlsx this suite edits.
 */
function workbookToXlsx(bytes, shown, locked) {
  let book;
  try {
    book = readXls(new Uint8Array(bytes));
  } catch (err) {
    if (err.encrypted) throw new Error(locked);
    throw new Error(`${shown} could not be read: ${err.message}.`, { cause: err });
  }
  return { kind: 'sheet', bytes: Buffer.from(xlsModelToXlsx(book)), source: 'xls', converted: { from: 'xls', format: 'biff' + book.biff } };
}

/**
 * An old spreadsheet (Lotus 1-2-3, SYLK, DIF, a dBASE or FoxPro table, or
 * an Access database's tables) read and written as the .xlsx this suite edits. A table's memo file is
 * read from beside it, by the same name, when it is there. What the reader
 * could not keep travels as notes, for the window to say.
 */
function legacySheetToXlsx(bytes, kind, filePath, shown) {
  let memo = null;
  let memoKind = null;
  if (kind === 'dbf' && filePath) {
    const dir = path.dirname(filePath);
    const stem = path.basename(filePath).replace(/\.dbf$/i, '').toLowerCase();
    try {
      for (const entry of fs.readdirSync(dir)) {
        const m = /^(.*)\.(dbt|fpt)$/i.exec(entry);
        if (m && m[1].toLowerCase() === stem) { memo = new Uint8Array(fs.readFileSync(path.join(dir, entry))); memoKind = m[2].toLowerCase(); break; }
      }
    } catch { /* a folder that cannot be listed: the memos stay empty, and the notes say so */ }
  }
  let model;
  try {
    model = readLegacySheets(new Uint8Array(bytes), kind, { name: shown.replace(/\.[^.]+$/, ''), memo, memoKind, Reader: MDBReader });
  } catch (err) {
    if (err.password) throw new Error(`${shown} is protected by a password. This suite cannot open a database with a password yet: open it in Access, remove the password, and save it again.`);
    throw new Error(`${shown} could not be read: ${err.message}.`, { cause: err });
  }
  const from = filePath ? path.extname(filePath).slice(1).toLowerCase() || kind : kind;
  return { kind: 'sheet', bytes: Buffer.from(legacySheetsToXlsx(model)), source: kind, converted: { from, notes: model.notes || [] } };
}

/**
 * A PowerPoint 97-2003 presentation, read in full and written as the .pptx
 * this suite edits.
 */
function presentationToPptx(bytes, shown, locked) {
  let model;
  try {
    model = readPpt(new Uint8Array(bytes));
  } catch (err) {
    if (err.encrypted) throw new Error(locked);
    throw new Error(`${shown} could not be read: ${err.message}.`, { cause: err });
  }
  return { kind: 'deck', bytes: Buffer.from(pptModelToDeck(model)), source: 'ppt', converted: { from: 'ppt' } };
}

/** A .doc/.xls/.ppt: extract what text we can rather than refuse the file. */
function legacyText(bytes) {
  const cfb = new CompoundFile(bytes);
  const app = cfb.application();
  if (app === 'doc') {
    const stream = cfb.find(['WordDocument']);
    const raw = stream ? cfb.read(stream) : new Uint8Array(0);
    // Word 97 stores the text run at fcMin; without the piece table the
    // readable approximation is the printable Latin/Unicode runs in order.
    const text = decode1252(raw);
    const cleaned = text
      .replace(PARAGRAPH_MARKS, String.fromCharCode(10))
      .split('\n')
      .map((line) => line.trim())
      .filter((line) => line.length > 3 && /[a-zA-Z]{3}/.test(line));
    return { app, blocks: cleaned.map((line) => ({ type: 'paragraph', text: line })) };
  }
  return { app, blocks: [] };
}

/**
 * What the main part says the file is, for each name the writers save under.
 *
 * A package carries its kind twice: in its name and in the content type of
 * its main part — a template, a show, a macro-enabled file each have their
 * own. Save As kept the content type the file was opened with whatever the
 * new name said, so "Save as Show" made a .ppsx labelled as a presentation,
 * and a .dotx, .potx or .xltx was labelled as an ordinary document — a file
 * whose two names for itself disagree.
 */
const MAIN_CONTENT_TYPE = {
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  '.docm': 'application/vnd.ms-word.document.macroEnabled.main+xml',
  '.dotx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  '.dotm': 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  '.xltx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
  '.xltm': 'application/vnd.ms-excel.template.macroEnabled.main+xml',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  '.pptm': 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
  '.potx': 'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
  '.potm': 'application/vnd.ms-powerpoint.template.macroEnabled.main+xml',
  '.ppsx': 'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml',
  '.ppsm': 'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
};
/** A macro-free name, and the name that keeps the macros. */
const WITH_MACROS = { '.docx': '.docm', '.dotx': '.dotm', '.xlsx': '.xlsm', '.xltx': '.xltm', '.pptx': '.pptm', '.potx': '.potm', '.ppsx': '.ppsm' };

/**
 * The package, its main part labelled for `ext`. Unchanged bytes when the
 * label already agrees, so an ordinary save rewrites nothing it need not.
 * A file carrying macros is not saved under a name that cannot hold them:
 * the macros are kept, never dropped, and the person is told which name does.
 */
function labelledFor(bytes, ext, name) {
  const wanted = MAIN_CONTENT_TYPE[ext];
  if (!wanted) return bytes;
  const pkg = OoxmlPackage.read(bytes);
  if (WITH_MACROS[ext] && [...pkg.partNames()].some((part) => /vbaProject\.bin$/i.test(part))) {
    throw new Error(`${name} carries macros, which a ${ext} file cannot hold. Save it as ${WITH_MACROS[ext]} to keep them; they are never dropped.`);
  }
  const main = pkg.mainDocument();
  if (pkg.contentTypeOf(main) === wanted) return bytes;
  pkg.setOverride(main, wanted);
  return Buffer.from(pkg.write());
}

/** What words still open in a presentation can be: a box's, a table cell's, the notes'. */
const DECK_WORDS = {
  setText: (d, slide, a) => d.setText(slide, a.shape, a.paragraphs),
  setTableCell: (d, slide, a) => d.setTableCell(slide, a.shape, a.row, a.col, a.paragraphs),
  setNotes: (d, slide, a) => d.setNotes(slide, a.text ?? ''),
};

/** A presentation's bytes with the open words in it. By the slide's own part: slides may have moved since the words were typed. */
function deckWithWords(plain, { part, words }) {
  const deck = Deck.open(plain);
  const at = deck.slideParts.findIndex((s) => s.part === part);
  DECK_WORDS[words.op](deck, at < 0 ? part : at, words);
  return deck.save();
}

class Session {
  constructor({ id, kind, filePath, engine, source, converted, delimited, plain, ownEnding }) {
    this.delimited = delimited || null;
    // A text file as it was written, for Save to write it the same way (B215).
    this.plain = plain || null;
    // The ending of a file opened by what is in it (.log, .yml, .tab, none), and the format that is.
    this.ownEnding = ownEnding || null;
    this.id = id;
    this.kind = kind;
    this.path = filePath;
    this.engine = engine;
    this.source = source;
    this.converted = converted || null;
    this.dirty = false;
    this.version = 0;
    this.opened = Date.now();
    // A document made rather than opened — a merge's Letters1 — goes by
    // the name it was given until it is saved.
    this.untitled = null;
    // File → Info → Encrypt with Password: the password this document is
    // saved with, and the spun hash of it that spares re-spinning 100,000
    // rounds on every save. Both live here, in this process's memory, for as
    // long as the document is open — never in a file, a setting or a
    // recovery index.
    this.password = null;
    this.keyCache = null;
    // The file a save has already said holds no password (B208).
    this.toldPlain = null;
    // An entry still open in a cell (S72), or words still open in a presentation's box (B246), as the window
    // last handed them over, for a recovery copy alone. No change to the file, so they count beside
    // `version`, and only ever upwards.
    this.entry = null;
    this.entryStep = 0;
  }

  /** The entry still open in a cell, or null once its editor has closed. A presentation's window says itself when its box has. */
  get openEntry() {
    if (this.kind === 'deck') return this.entry;
    return this.entry && this.entry.of === this.engine?.editing ? this.entry : null;
  }

  /** How far the work a recovery copy holds had gone: `version`, and within it the entry being typed. */
  get copyVersion() {
    return this.version + (this.entryStep ? 1 - 1 / (this.entryStep + 1) : 0);
  }

  /**
   * The bytes of a recovery copy, with the open entry in its cell, or the open words in their box. They go
   * into a file opened from those bytes, never into the one on the screen, which is as it was whatever
   * happens here.
   */
  withEntry(plain, entry = this.openEntry) {
    if (!entry) return plain;
    try {
      const out = Buffer.from(this.kind === 'deck' ? deckWithWords(plain, entry) : SheetView.open(plain, { viewportWidth: 1100, viewportHeight: 620 }).putEntry(entry).save());
      plain.fill(0);
      return out;
    } catch {
      return plain;
    }
  }

  /**
   * A workbook's recovery copy with the open entry in its cell, as parts not zipped yet; null for
   * `withEntry` to make it. The copy is not zipped and opened again only to put one cell in it, which
   * held the windows for seconds in a large workbook (B247).
   */
  partsWithEntry() {
    const entry = this.kind === 'sheet' ? this.openEntry : null;
    if (!entry) return null;
    try {
      const book = workbookWithEntry(this.pkg.flushed(() => this.engine.save()), entry);
      return book && book.pkg.flushed(() => book.save());
    } catch {
      return null;
    }
  }

  /** The package the engine saves from, where it has one. */
  get pkg() {
    return this.engine?.pkg ?? this.engine?.workbook?.pkg ?? this.engine?.doc?.doc?.pkg ?? null;
  }

  /**
   * The form Save writes: 'strict' (ISO/IEC 29500 Strict Open XML) or
   * 'transitional'. A file opened as Strict is saved as Strict, unless a
   * Save As chooses the usual form.
   */
  get conformance() {
    const pkg = this.pkg;
    return pkg?.saveConformance || pkg?.conformance || 'transitional';
  }

  set conformance(form) {
    const pkg = this.pkg;
    if (pkg && (form === 'strict' || form === 'transitional')) pkg.saveConformance = form;
  }

  /** Encrypt with Password set or cleared; '' or null clears it. */
  setPassword(password) {
    this.password = password ? String(password) : null;
    this.keyCache = this.password ? {} : null;
    this.keyWarming = null;
    this.toldPlain = null;
  }

  /**
   * Whether the file the document stands on is under its password (B208).
   * .rtf, .odt, .txt, .md, .html, .csv, .tsv, .ods and .odp hold none: they are
   * written plain, while the session keeps the password for the next save in a
   * format that does. An old .doc, .xls or .ppt is converted too and is not
   * written back, so its sign stays. A recovered copy says no format, so its
   * path does.
   */
  passwordProtects() {
    if (!this.password) return false;
    if (this.converted) return !this.converted.writesBack;
    const ending = this.source === 'recovered' ? formatName(path.extname(this.path || '').slice(1).toLowerCase()) : '';
    return !EXPORTS[this.kind].includes(ending);
  }

  /**
   * The password's spun hash, worked out on the password threads and put
   * in the key cache, so that the save which encrypts the file spends no
   * time on it here. A save that comes first spins it itself, as before.
   */
  /** Whether the password's key is spun and waiting in the cache, so encrypting costs nothing here. */
  keyReady() {
    const c = this.keyCache;
    return !this.password || Boolean(c && c.spun && c.password === this.password && c.spinCount === AGILE_DEFAULTS.spinCount);
  }

  warmKey() {
    const cache = this.keyCache;
    const password = this.password;
    const spinCount = AGILE_DEFAULTS.spinCount;
    if (!password || !cache) return Promise.resolve();
    if (cache.spun && cache.password === password && cache.spinCount === spinCount) return Promise.resolve();
    if (this.keyWarming) return this.keyWarming;
    const salt = randomBytes(AGILE_DEFAULTS.saltSize);
    const warming = passwordHost()
      .spin({ password, salt, spinCount, alg: AGILE_DEFAULTS.alg })
      .then((spun) => {
        // Only into the cache it was made for, and only if a save has not filled it meanwhile.
        if (this.keyCache === cache && !cache.spun) Object.assign(cache, { password, spinCount, salt, spun });
      })
      .catch(() => {})
      .finally(() => {
        if (this.keyWarming === warming) this.keyWarming = null;
      });
    this.keyWarming = warming;
    return warming;
  }

  /**
   * The bytes Save writes: the package, labelled for the name it is saved
   * under when one is given, and encrypted when a password is set.
   */
  fileBytes(ext = null, { entry = false } = {}) {
    const parts = entry ? this.partsWithEntry() : null;
    let plain = Buffer.from(parts ? parts.write() : this.engine.save());
    if (entry && !parts) plain = this.withEntry(plain);
    if (ext) plain = labelledFor(plain, ext, this.name);
    return this.password ? encryptPackage(plain, this.password, { cache: this.keyCache }) : plain;
  }

  /**
   * `fileBytes`, the parts compressed off the main thread (OoxmlPackage
   * `saveAsync`): a window's Save no longer holds every window while a large
   * workbook's sheets are deflated.
   */
  async fileBytesAsync(ext = null, { entry = false } = {}) {
    // The entry as it stands with these parts: it may be entered, or given up, while they are compressed.
    const open = entry ? this.openEntry : null;
    const parts = entry ? this.partsWithEntry() : null;
    const pkg = parts ?? this.pkg;
    let plain = typeof pkg?.saveAsync === 'function'
      ? Buffer.from(await pkg.saveAsync(() => { if (!parts) this.engine.save(); }))
      : Buffer.from(this.engine.save());
    if (open && !parts) plain = this.withEntry(plain, open);
    if (ext) plain = labelledFor(plain, ext, this.name);
    if (this.password) await this.warmKey();
    return this.password ? encryptPackage(plain, this.password, { cache: this.keyCache }) : plain;
  }

  get name() {
    return this.path ? path.basename(this.path) : this.untitled ? this.untitled : this.kind === 'sheet' ? 'Book1.xlsx' : this.kind === 'deck' ? 'Presentation1.pptx' : 'Document1.docx';
  }

  meta() {
    return {
      id: this.id,
      kind: this.kind,
      path: this.path,
      name: this.name,
      dirty: this.dirty,
      version: this.version,
      source: this.source,
      converted: this.converted,
      readOnly: false,
      encrypted: this.passwordProtects(),
      // The document has a password, whether or not its file can hold one.
      holdsPassword: Boolean(this.password),
      conformance: this.conformance,
      canUndo: Boolean(this.engine?.canUndo),
      canRedo: Boolean(this.engine?.canRedo),
    };
  }
}

/** The extension a recovery copy is written with, per kind. */
const RECOVERY_EXT = { doc: '.docx', sheet: '.xlsx', deck: '.pptx' };

/** An equation op's OMML: given outright, or built from the linear form. */
function equationXml({ xml = null, linear = null, display = true } = {}) {
  if (xml) return xml;
  const built = linearToOmml(linear ?? '', { display: display !== false });
  if (!built.ok) throw new Error(`That equation cannot be built: ${built.error}.`);
  return built.xml;
}

/** A query's file source: a CSV, TSV or text file, read as UTF-8. Anything else is refused. */
function readQuerySource(file) {
  if (!/\.(csv|tsv|txt)$/i.test(String(file || ''))) throw new Error('A query reads a .csv, .tsv or .txt file');
  return fs.readFileSync(file, 'utf8');
}

/** Query sources on a network share that were chosen in this run, from Get Data or Edit — not merely named by a workbook. */
const chosenShareSources = new Set();

/** A source the person chose: a share is noted as theirs, so Refresh may read it. */
function readChosenQuerySource(file) {
  if (/^(\\\\|\/\/)/.test(String(file || ''))) chosenShareSources.add(String(file).toLowerCase());
  return readQuerySource(file);
}

/**
 * A source Refresh reads, named by the workbook. One on a network share is
 * read only if it was chosen in this run: reading a share hands it this
 * computer's Windows sign-in, and the path came from the file.
 */
function readSavedQuerySource(file) {
  if (/^(\\\\|\/\/)/.test(String(file || '')) && !chosenShareSources.has(String(file).toLowerCase())) {
    throw new Error(`${file} is on a network share, so Refresh does not read it because a workbook names it. Choose it again from the query's Source to refresh from it.`);
  }
  return readQuerySource(file);
}

/** The papers a document's print knows, portrait, in twips. */
const DOC_PAPERS = { A4: [11906, 16838], Letter: [12240, 15840], Legal: [12240, 20160], A3: [16838, 23811], A5: [8391, 11906] };

/**
 * A document's page, as File → Print shows it: its paper (by its size, or
 * null for one of its own), which way round, and its margins in
 * millimetres — the document's own section, which the dialog changes, as
 * Word's does, rather than a setting of the print's.
 */
export function docPageSetup(view) {
  const s = view?.doc?.doc?.section?.();
  if (!s) return null;
  const twips = (px) => Math.round(px * 15);
  const w = Math.min(twips(s.widthPx), twips(s.heightPx));
  const h = Math.max(twips(s.widthPx), twips(s.heightPx));
  const paper = Object.entries(DOC_PAPERS).find(([, [pw, ph]]) => Math.abs(pw - w) < 60 && Math.abs(ph - h) < 60)?.[0] ?? null;
  const mm = (px) => Math.round(((px * 25.4) / 96) * 10) / 10;
  return { paper, orientation: s.orientation, margins: { top: mm(s.margins.top), right: mm(s.margins.right), bottom: mm(s.margins.bottom), left: mm(s.margins.left) } };
}

/** Written and on the disk before this returns: a rename after a write the disk has not taken can leave an empty file. */
function writeSynced(file, data, encoding) {
  fs.writeFileSync(file, data, encoding);
  const fd = fs.openSync(file, 'r+');
  try {
    fs.fsyncSync(fd);
  } finally {
    fs.closeSync(fd);
  }
}

/** `writeSynced` off this thread: the disk's wait is spent on the file system's own threads. */
async function writeSyncedAsync(file, data, encoding) {
  const fh = await fs.promises.open(file, 'w');
  try {
    await fh.writeFile(data, encoding);
    await fh.sync();
  } finally {
    await fh.close();
  }
}

/** A recovery copy or its list replaced whole, never left half written. */
function writeThenRename(target, data, encoding) {
  const temp = `${target}.${process.pid}.writing`;
  try {
    writeSynced(temp, data, encoding);
    fs.renameSync(temp, target);
  } finally {
    fs.rmSync(temp, { force: true });
  }
}

export function createDocumentService({ holdBlob, releaseBlob = () => {}, recoveryDir = null, measureMath = null, proofing = null, keepFile = null }) {
  // `keepFile`: where the files on this disk are only a copy, a save is not done until the place that
  // keeps them has taken it. Given (path, bytes, session id) it answers the path the file has now, or
  // throws, and then the document stays unsaved. Without one a save is done when it is on the disk.
  // Review → Check Accessibility and Spelling (main/proofing.js): ops for the
  // tables below, and `proof` for what reads.
  const proof = proofing || createProofing({ worker: false });
  /** @type {Map<string, Session>} */
  const sessions = new Map();
  const nextId = () => `d${++seq}`;

  // A document opened from the Locker: its unsaved work is what the Locker seals before it locks, and when the
  // Locker lets its file go (a lock, or the window closed) the session goes too, so nothing of it stays in memory.
  const samePath = (a, b) => (process.platform === 'win32' || process.platform === 'darwin' ? path.resolve(a).toLowerCase() === path.resolve(b).toLowerCase() : path.resolve(a) === path.resolve(b));
  // Which document a save or a copy is of, and how far its edits had gone: the Locker keeps a recovery copy
  // only while it is newer than what a save put in the file. The key is this service's and the session's,
  // so a document opened again, or on a thread started again, is never taken for the one before.
  const serviceKey = randomBytes(6).toString('hex');
  const versionOf = (s) => ({ version: s.copyVersion, key: `${serviceKey}:${s.id}` });
  /** A document's unsaved work on a file from the Locker, with its version, or null. */
  const unsavedFor = (p) => {
    for (const s of sessions.values()) if (s.path && (s.dirty || s.openEntry) && samePath(s.path, String(p))) return { bytes: s.fileBytes(null, { entry: true }), ...versionOf(s) };
    return null;
  };
  addUnsavedSource(unsavedFor);
  // Saves of a file from the Locker still being made (serialised before they reach the Locker): the
  // Locker does not let the file go while one is on its way.
  const memSaving = new Map();
  const savingStarts = (p) => memSaving.set(p, (memSaving.get(p) || 0) + 1);
  const savingEnds = (p) => {
    const n = (memSaving.get(p) || 0) - 1;
    if (n > 0) memSaving.set(p, n);
    else memSaving.delete(p);
  };
  const busyFor = (p) => {
    for (const k of memSaving.keys()) if (samePath(k, String(p))) return true;
    for (const s of sessions.values()) if (s.recovering && s.path && samePath(s.path, String(p))) return true;
    return false;
  };
  addBusySource(busyFor);
  onDropped((p) => {
    for (const [id, s] of sessions) if (s.path && samePath(s.path, p)) sessions.delete(id);
    for (const [key, from] of lockerCopies) if (samePath(from, p)) lockerCopies.delete(key);
  });
  // PDF and Image windows' copies of work on a file from the Locker, by their key: dropCopy gives them up.
  const lockerCopies = new Map();

  /**
   * A session made for a window to take over — merged letters, labels, a
   * comparison, a photo album — that no window takes within ten minutes is
   * let go: such a session was held for the life of the app when its window
   * never opened.
   */
  const ADOPT_MS = 10 * 60 * 1000;
  const orphan = (made) => {
    const t = setTimeout(() => {
      if (sessions.get(made.id) === made && made.windowId == null) {
        forgetRecovery(made);
        sessions.delete(made.id);
      }
    }, ADOPT_MS);
    t.unref?.();
  };

  /**
   * Equations measured and pictured for paper (see main/math-raster.js), by
   * their XML, across every open document — the same equation is laid out
   * once. Bounded: each holds a picture.
   */
  const mathMeasures = new Map();

  /**
   * Before a document is printed, every equation in it the print path has
   * not measured yet is laid out by Chromium — the MathML the page draws —
   * and the view is handed the sizes and pictures. Without a measurer (a
   * test, the service outside Electron) the print path sets the linear form
   * instead. Answers how many were measured afresh.
   */
  async function prepareMath(session) {
    if (!measureMath || session.kind !== 'doc' || typeof session.engine.setMathMeasures !== 'function') return 0;
    const view = session.engine;
    const want = new Map();
    const inDoc = new Set();
    for (const b of view.blocks) {
      for (const r of b.runs || []) {
        if (!r.math) continue;
        inDoc.add(r.math.xml);
        if (mathMeasures.has(r.math.xml) || want.has(r.math.xml)) continue;
        const shown = typeof view.doc.mathView === 'function' ? view.doc.mathView(r.math) : null;
        if (shown?.mathml) want.set(r.math.xml, { key: r.math.xml, mathml: shown.mathml, display: Boolean(r.math.display) });
      }
    }
    if (!inDoc.size) return 0;
    if (want.size) {
      const got = await measureMath([...want.values()]);
      for (const [key, value] of got) mathMeasures.set(key, value);
      while (mathMeasures.size > 300) mathMeasures.delete(mathMeasures.keys().next().value);
    }
    view.setMathMeasures(new Map([...inDoc].filter((k) => mathMeasures.has(k)).map((k) => [k, mathMeasures.get(k)])));
    return want.size;
  }

  /**
   * The last copy made in Documents, whole: { token, copy }. The clipboard's
   * page carries the token, so a paste of anything newer is never this. One
   * is held, for every window, until the next copy or until Office is closed.
   */
  let ownCopy = null;
  const copyFor = (token) => (token && ownCopy?.token === token ? ownCopy.copy : null);

  const get = (id) => {
    const s = sessions.get(id);
    if (!s) throw new Error('That document is no longer open.');
    return s;
  };

  /**
   * The reason a file could not be opened, in a sentence for the person who
   * double-clicked it. The engine's own message follows in brackets, because
   * it is the thing to paste into a bug report; it is not the thing to lead
   * with. "not a zip archive: no end-of-central-directory record" is true
   * of a truncated download and says nothing a person can act on.
   */
  function plainRefusal(err, filePath) {
    const name = filePath ? path.basename(filePath) : 'This file';
    const ext = filePath ? path.extname(filePath).replace('.', '').toLowerCase() : '';
    const raw = String(err?.message || err);
    // Word, Excel and PowerPoint leave a 162-byte owner file beside a document
    // while it is open — the document's name with "~$" in front — and leave
    // it behind after a crash. Folders are full of them, and a person who
    // opens one is told it is a stopped download, which it is not.
    if (name.startsWith('~$')) {
      const owner = name.slice(2);
      return `${name} is not a document: it is the owner file Word, Excel or PowerPoint keeps beside ${owner} while that file is open, and leaves behind after a crash. Open ${owner} itself; this one can be deleted once the document is closed.`;
    }
    if (/not a zip|end-of-central-directory|central directory|zip/i.test(raw)) {
      return `${name} is not a complete .${ext || 'office'} file — it may be a download that stopped early, or a file with the wrong extension. (${raw})`;
    }
    if (/password|encrypted|EncryptedPackage/i.test(raw)) {
      return `${name} is password-protected, and this version cannot open protected files. (${raw})`;
    }
    // A part that will not unzip: the words are zlib's, kept in the error's cause for a bug report, never shown.
    if (/^Z_(DATA|BUF)_ERROR$/.test(String(err?.code || err?.cause?.code || '')) || /invalid (distance|stored block|block type|code lengths|literal|distances set)|incorrect (header|data) check|unexpected end of file|too many length or distance symbols/i.test(raw)) {
      return `${name} is damaged: part of it cannot be unpacked. The copy may have been cut short or changed on the way, or it is on a failing disk. Open the original, or a backup, if there is one.`;
    }
    if (/not a presentation|not a workbook|not a document|missing/i.test(raw)) {
      return `${name} does not contain what a .${ext} file should — it may have been saved by a program that writes the format differently, or renamed. (${raw})`;
    }
    return `${name} could not be read. (${raw})`;
  }

  /**
   * A password-protected file opened: its package decrypted, or what the
   * window has to ask for.
   *
   * Answers `{ bytes, password }` once it is open — `password` null for a
   * file that was never protected — or `{ locked: { name, wrong } }` when
   * the window must ask for the password (again, when `wrong`). A file that
   * was changed after it was encrypted, or is protected some way a password
   * cannot open, is refused here with its sentence.
   *
   * A Word, Excel or PowerPoint 97-2003 file with a password to open is
   * decrypted the same way, into the file it would be without one; saved,
   * it is written as the newer format, still under its password.
   */
  function unlock(bytes, shownPath, password) {
    const plan = unlockPlan(bytes, shownPath, password);
    if (plan.answer) return plan.answer;
    try {
      if (plan.binary) return { bytes: Buffer.from(decryptBinary(bytes, String(password))), password: String(password) };
      return { bytes: decryptPackage(bytes, String(password)).bytes, password: String(password) };
    } catch (err) {
      return unlockRefused(err, plan.name);
    }
  }

  /**
   * `unlock`, the package's key spun on the password threads: the
   * 100,000 rounds a .docx, .xlsx or .pptx is encrypted under no longer
   * hold the other windows while a password is tried. The 97-2003 files'
   * RC4 keys take a few milliseconds and are worked out here.
   */
  async function unlockAsync(bytes, shownPath, password) {
    const plan = unlockPlan(bytes, shownPath, password);
    if (plan.answer) return plan.answer;
    try {
      if (plan.binary) return { bytes: Buffer.from(decryptBinary(bytes, String(password))), password: String(password) };
      return { bytes: (await passwordHost().decrypt(bytes, String(password))).bytes, password: String(password) };
    } catch (err) {
      return unlockRefused(err, plan.name);
    }
  }

  /** What `unlock` can say before any password is tried: `answer`, or the file's `name` and its `binary` encryption. */
  function unlockPlan(bytes, shownPath, password) {
    const binary = isEncryptedPackage(bytes) ? null : binaryEncryption(bytes);
    if (!binary && !isEncryptedPackage(bytes)) return { answer: { bytes, password: null } };
    const name = shownPath ? path.basename(shownPath) : 'This file';
    // Word's old XOR obfuscation is not undone here: said at once, not after a password is typed.
    if (binary?.app === 'doc' && binary.method === 'xor') {
      throw new Error(`${name} is protected with Word's old XOR obfuscation, which this version cannot open. Open it in Word, save it with a newer kind of password or none, and open it again.`);
    }
    if (password == null) return { answer: { locked: { name, wrong: false } } };
    return { name, binary };
  }

  /** A password that did not open the file, in the window's words: asked again, or refused with its sentence. */
  function unlockRefused(err, name) {
    if (!(err instanceof EncryptedFileError)) throw err;
    if (err.code === 'password') return { locked: { name, wrong: true } };
    if (err.code === 'tampered') {
      throw new Error(`${name} was not opened: it has been changed since its password was set. The check written inside a protected file no longer matches what is there, so the file is damaged or was altered. Open a copy you trust.`);
    }
    if (err.code === 'unsupported') throw new Error(`${name} is protected in a way a password cannot open here: ${err.message}.`);
    throw new Error(`${name} is password-protected, and it is damaged: ${err.message}.`);
  }

  /**
   * A file-system failure, in a sentence — or null when it is not one.
   *
   * "EPERM: operation not permitted, open 'D:\\work\\report.docx'" is what a
   * person saw when they pressed Save on a file Word still had open, and what
   * they saw when a folder had been moved out from under them. It is the
   * error Node raises, printed; it is not a sentence, it does not say what
   * happened in words anybody uses, and it names no way out.
   */
  function plainFsError(err, filePath, verb = 'opened') {
    const name = filePath ? path.basename(filePath) : 'The file';
    const saving = verb === 'saved';
    switch (err?.code) {
      case 'ENOENT':
        return saving
          ? `${name} could not be saved: the folder it was going into is not there any more.`
          : `${name} is not there any more. It may have been moved, renamed or deleted since this list was made.`;
      case 'EACCES':
      case 'EPERM':
        return saving
          ? `${name} could not be saved: it is read-only, or another program has it open. Save it under another name, or close the other program first.`
          : `${name} could not be read: this account does not have permission to open it, or another program has it locked.`;
      case 'EBUSY':
        return `${name} is open in another program, which is holding on to it.`;
      case 'EISDIR':
        return `${name} is a folder, not a file.`;
      case 'ENOSPC':
        return `There is no room left on the disk to save ${name}.`;
      case 'EROFS':
        return `${name} is on a disk that cannot be written to.`;
      case 'ENAMETOOLONG':
        return `That name is too long for this disk.`;
      case 'EMFILE':
        return `Too many files are open at once. Close a few windows and try again.`;
      default:
        return null;
    }
  }

  /* ── autosave and recovery ───────────────────────────────────────────────
   *
   * Nothing was written to disk until somebody pressed Ctrl+S, so a crash, a
   * power cut or a closed lid lost everything since the last save — the one
   * failure on the gap list that costs a person their work rather than their
   * patience.
   *
   * A dirty document is written to a copy in the profile every half minute,
   * under a name of its own, and the copy is deleted the moment the document
   * is saved or closed properly. What is left in that folder when the
   * application starts is therefore exactly what a crash took, and the
   * launcher offers it back. The index beside the copies remembers where each
   * one came from, because the copy itself cannot: a recovered file has to
   * know it was `D:\work\tender.docx`, or recovering it saves it somewhere
   * nobody will look.
   */
  const recovery = {
    dir: recoveryDir,
    index: () => {
      if (!recoveryDir) return [];
      // A torn or missing list falls back to the one written before it.
      for (const name of ['index.json', 'index.json.bak']) {
        try {
          const list = JSON.parse(fs.readFileSync(path.join(recoveryDir, name), 'utf8'));
          if (Array.isArray(list)) return list;
        } catch {
          /* try the next */
        }
      }
      return [];
    },
    write: (list) => {
      if (!recoveryDir) return;
      try {
        fs.mkdirSync(recoveryDir, { recursive: true });
        const index = path.join(recoveryDir, 'index.json');
        // Only a list that still reads is worth keeping as the fallback.
        try {
          if (Array.isArray(JSON.parse(fs.readFileSync(index, 'utf8')))) fs.copyFileSync(index, `${index}.bak`);
        } catch {
          /* none yet, or torn */
        }
        writeThenRename(index, JSON.stringify(list, null, 2), 'utf8');
      } catch {
        /* a recovery copy that cannot be written must not break the edit that
           prompted it: this is a safety net, not the save path */
      }
    },
  };

  /** Forget a document's recovery copy: it has been saved, or let go of. One still being packed is not written. */
  function forgetRecovery(session) {
    dropPacking(session);
    if (!recoveryDir || !session?.recoveryFile) return;
    const list = recovery.index().filter((e) => e.file !== session.recoveryFile);
    try {
      fs.rmSync(path.join(recoveryDir, session.recoveryFile), { force: true });
    } catch {
      /* gone already */
    }
    recovery.write(list);
    session.recoveryFile = null;
    session.recoveredAt = 0;
  }

  /** The copy being packed for this document is out of date: it is not to take the place of anything. */
  function dropPacking(session) {
    if (session?.packing) session.packing.dropped = true;
  }

  /** Whether a pass is to copy this document now. `now` does not wait for its interval; `only` is one window. */
  function copyDue(session, { now, only }) {
    if (!(session.dirty || session.openEntry) || !RECOVERY_EXT[session.kind]) return false;
    if (only !== null && session.windowId !== only) return false;
    // Only what has changed since the last copy: a workbook of eighteen
    // million cells must not be rewritten every half minute because it is
    // open.
    if (session.recoveredAt === session.copyVersion) return false;
    // A copy costs what serialising the document costs, and that is not
    // the same number for every document: a 46 MB workbook of eighteen
    // million values takes twenty seconds to write, and the main process
    // is not answering its windows while it does. So the interval follows
    // the cost: twenty times what the last copy took, at least the half
    // minute everything else gets. A big workbook is copied every few
    // minutes instead of never being copied at all, and a small document
    // is copied every time it changes.
    const due = (session.autosaveAt || 0) + Math.max(30000, (session.autosaveCost || 0) * 20);
    if (!now && session.autosaveAt && Date.now() < due) return false;
    // A password set a moment ago has its key still spinning on the password threads. The copy waits for
    // it: written now, it would spin the 100,000 rounds itself, here, holding every window for half a second.
    if (!session.keyReady()) {
      session.warmKey();
      return false;
    }
    return true;
  }

  /** What the list says of a copy, as the document stands. */
  const copyEntry = (session) => ({
    file: session.recoveryFile || `${session.id}-${Date.now().toString(36)}${RECOVERY_EXT[session.kind]}`,
    kind: session.kind,
    name: session.name,
    path: session.path,
    at: Date.now(),
    version: session.version,
    encrypted: Boolean(session.password),
  });

  /** A copy is in its place: noted on the session, and in the list. */
  function copyWritten(session, entry, { version, cost, list }) {
    session.autosaveCost = cost;
    session.autosaveAt = Date.now();
    session.recoveryFile = entry.file;
    session.recoveredAt = version;
    const at = list.findIndex((e) => e.file === entry.file);
    if (at < 0) list.push(entry);
    else list[at] = entry;
  }

  // A document opened in memory: its recovery copy is sealed by the Locker (`recover`), never written here
  // in the clear, and its name stays out of the plain index. With no Locker to seal it, there is none.
  function sealCopy(session) {
    const held = memoryFiles().entry(session.path);
    session.autosaveAt = Date.now();
    if (held?.recover && !session.recovering) {
      // Made as a window's Save makes them (compressed off the main thread), and timed as the plain
      // copy is, so a big workbook is copied every few minutes and does not hold the windows every 30 s.
      const version = session.copyVersion;
      const started = Date.now();
      // The saves the file had when its bytes were taken, and the document's version: a save of this or
      // later by the time it is sealed makes the copy stale.
      const saves = held.info?.saves ?? null;
      const how = versionOf(session);
      session.recovering = (async () => {
        const bytes = Buffer.from(await session.fileBytesAsync(null, { entry: true }));
        session.autosaveCost = Date.now() - started;
        try {
          // Copied only when the Locker took it: one it refused (stale, or a lock already under way) is tried again.
          if (await held.recover(bytes, { kind: session.kind, saves, ...how })) session.recoveredAt = version;
        } finally {
          bytes.fill(0);
        }
      })().catch(() => { /* the next pass tries again */ }).finally(() => { session.recovering = null; });
    }
  }

  /**
   * One document's copy on this disk, its parts compressed and the file written off this thread (B252): at
   * 500,000 cells a copy made at once held the windows for one to two seconds and more. It is written under
   * a name of its own and takes the last copy's place only when it is whole, and only if nothing has made it
   * out of date meanwhile: a save, a close, a newer copy (`dropPacking`) or another password. Until then, and
   * when it fails, the last good copy stays and the next pass tries again.
   */
  async function packCopy(session) {
    const packing = { dropped: false };
    session.packing = packing;
    const { copyVersion: version, password } = session;
    const wanted = () => !packing.dropped && session.password === password;
    const entry = copyEntry(session);
    const target = path.join(recoveryDir, entry.file);
    const temp = `${target}.${process.pid}.packing`;
    const started = Date.now();
    try {
      const making = session.fileBytesAsync(null, { entry: true });
      // What the document's next interval follows is the time this thread was held, not the time it all took.
      const cost = Date.now() - started;
      const bytes = await making;
      if (!wanted()) return null;
      await fs.promises.mkdir(recoveryDir, { recursive: true });
      await writeSyncedAsync(temp, bytes);
      if (!wanted()) return null;
      fs.renameSync(temp, target);
      const list = recovery.index();
      copyWritten(session, { ...entry, at: Date.now() }, { version, cost, list });
      recovery.write(list);
      return entry;
    } catch {
      return null;
    } finally {
      if (session.packing === packing) session.packing = null;
      await fs.promises.rm(temp, { force: true }).catch(() => {});
    }
  }

  /** What a copy being packed left when Office stopped in the middle of it: half a file, that no list names. */
  let swept = false;
  function sweepPacking() {
    if (swept) return;
    swept = true;
    try {
      for (const name of fs.readdirSync(recoveryDir)) {
        const pid = /\.(\d+)\.packing$/.exec(name)?.[1];
        if (pid && Number(pid) !== process.pid) fs.rmSync(path.join(recoveryDir, name), { force: true });
      }
    } catch {
      /* no folder yet, or a file still held: the next start looks again */
    }
  }

  /** An entry open in a cell, or words open in a presentation (`words`: the operation that would put them in), as typed.
   *  null: they say what the file says. Kept for a recovery copy, and no change to the file. */
  function holdEntry(session, { text = null, runs = null, words = null }) {
    if (session.kind === 'deck') {
      const part = typeof words?.slide === 'string' ? words.slide : session.engine.slideParts[words?.slide]?.part;
      if (!part || !Object.hasOwn(DECK_WORDS, words.op)) return letEntryGo(session);
      session.entry = { part, words };
      session.entryStep += 1;
      return;
    }
    const of = session.engine.editing;
    if (text === null || !of) return letEntryGo(session);
    session.entry = { of, sheet: session.engine.activeSheet, row: of.row, col: of.col, text: String(text), runs };
    session.entryStep += 1;
  }

  /**
   * The entry entered, or given up. Given up with nothing else unsaved, the copy that has it goes too:
   * no crash or lock is to bring back words the person took out.
   */
  function letEntryGo(session) {
    if (!session.entry) return;
    session.entry = null;
    session.entryStep += 1;
    if (session.dirty) return;
    if (!inMemory(session.path)) {
      forgetRecovery(session);
      return;
    }
    const held = memoryFiles().entry(session.path);
    if (!held?.forget || (!session.recoveredAt && !session.recovering)) return;
    // After a copy still being sealed, and as part of it: the next copy waits for this.
    const gone = (session.recovering || Promise.resolve()).then(() => {
      if (session.dirty || session.openEntry) return null;
      session.recovering = gone;
      session.recoveredAt = 0;
      return held.forget();
    }).catch(() => {}).finally(() => { if (session.recovering === gone) session.recovering = null; });
  }

  /** Anything that writes a file, with the disk's own failures said in words. */
  function writing(target, fn) {
    try {
      return fn();
    } catch (err) {
      const said = plainFsError(err, target, 'saved');
      if (said) throw new Error(said);
      throw err;
    }
  }

  /** `writing`, for a write that is awaited. */
  async function writingAsync(target, fn) {
    try {
      return await fn();
    } catch (err) {
      const said = plainFsError(err, target, 'saved');
      if (said) throw new Error(said);
      throw err;
    }
  }

  /** Whether a path is a locked file opened in memory (memory-files.js): nothing is ever at it on the disk. */
  const inMemory = (p) => Boolean(p && memoryFiles()?.isUnder(p));
  /**
   * A document opened from the Locker is saved only back into it (owner, 13 Nov:
   * the Locker's own Unlock and Send are how a copy leaves it). Save As, Export
   * and Redact to anywhere else are refused in words.
   */
  const sameTarget = (a, b) => {
    const x = path.resolve(String(a));
    const y = path.resolve(String(b));
    return process.platform === 'win32' || process.platform === 'darwin' ? x.toLowerCase() === y.toLowerCase() : x === y;
  };
  function staysInLocker(session, to, { beside = false } = {}) {
    if (!session?.path || !memoryFiles()?.isLocked(session.path) || (to && sameTarget(to, session.path))) return;
    // A save (never an export) to a new file beside it in the same locked folder (owner, 13 Nov, D-2026-11-13-26).
    if (beside && to && memoryFiles().besides(to, session.path)) return;
    throw Object.assign(new Error(`${session.name} is in the Locker, so it is saved only back into it. To have a copy somewhere else, use Unlock or Send in the Locker.`), { code: 'LOCKER_ONLY' });
  }
  /** A save to a file opened in memory: what writeWhole was handed, gathered here instead of written. */
  let capturing = null;
  // What a save of an older format becomes: the app's own format, first of each list.
  const NATIVE_SAVE = { doc: ['.docx', '.docm', '.dotx'], sheet: ['.xlsx', '.xlsm', '.xltx'], deck: ['.pptx', '.pptm', '.potx', '.ppsx'] };
  const OLD_FORMATS = new Set(['.doc', '.htm', '.xls', '.ppt']);
  const lockerOnly = (target) => Object.assign(new Error(`${path.basename(target)} is open from the Locker. Save it with Save, or use Save As to put a copy somewhere else.`), { code: 'LOCKER_ONLY' });

  /**
   * A save of a document opened in memory: its bytes made as Save or Export
   * would write them, then sealed into its locked file by the table. Nothing
   * plain is written anywhere.
   */
  async function saveToMemory(session, to, ext, native) {
    const started = session.path || to;
    savingStarts(started);
    try {
      return await saveToMemoryNow(session, to, ext, native);
    } finally {
      savingEnds(started);
    }
  }

  async function saveToMemoryNow(session, to, ext, native) {
    const mem = memoryFiles();
    const here = session.path && mem.has(session.path) ? session.path : null;
    const kinds = NATIVE_SAVE[session.kind];
    // Save As beside it, or a save of an older format Office reads but does not write (.doc, .xls, .ppt,
    // .htm): a new file in the current format, sealed in the same locked folder (owner, 13 Nov,
    // D-2026-11-13-26), and the window has that one open from then on.
    if (here && kinds && (sameTarget(to, here) ? OLD_FORMATS.has(ext) : mem.besides(to, here))) {
      const asked = path.basename(to);
      const name = kinds.includes(path.extname(asked).toLowerCase()) ? asked : asked.replace(/\.[^.]*$/, '') + kinds[0];
      const version = session.version;
      const how = versionOf(session);
      const bytes = Buffer.from(await session.fileBytesAsync(path.extname(name).toLowerCase()));
      let now;
      try {
        now = await mem.saveAs(here, name, bytes, how);
      } finally {
        bytes.fill(0);
      }
      session.path = now;
      if (session.version === version) session.dirty = false;
      ownFormat(session, path.extname(name).toLowerCase());
      forgetRecovery(session);
      return { ...session.meta(), path: now, stat: { size: mem.stat(now)?.size ?? 0 } };
    }
    if (!mem.has(to)) throw Object.assign(new Error(`${path.basename(to)} was opened from the Locker, and the Locker has locked since. Unlock it to save.`), { code: 'ENOENT' });
    const version = session.version;
    const how = versionOf(session);
    let bytes;
    if (native) {
      bytes = Buffer.from(await session.fileBytesAsync(ext));
    } else {
      capturing = [];
      try {
        exportTo(session, to, formatFor(session, to));
        bytes = capturing.find((c) => c.target === to)?.bytes;
      } finally {
        capturing = null;
      }
      if (!bytes) throw lockerOnly(to);
    }
    const size = bytes.length;
    try {
      await mem.write(to, bytes, how);
    } finally {
      bytes.fill(0);
    }
    session.path = to;
    if (session.version === version) session.dirty = false;
    if (native) ownFormat(session, ext);
    else becomes(session, formatFor(session, to));
    forgetRecovery(session);
    return { ...session.meta(), path: to, stat: { size }, ...(native ? {} : saidPlain(session, to, formatFor(session, to))) };
  }

  /**
   * A whole file, written so that what is on disk is the old file or the new
   * one and never part of either.
   *
   * Save wrote straight over the person's file: a full disk, a dropped
   * network share or a crash halfway through left a truncated document where
   * the last good one had been. The bytes now go to a file beside it and take
   * its place in one rename. A link is followed, so the file it points at is
   * the one replaced; the old file's permissions are kept; and a read-only
   * file is refused as it was, rather than renamed over. Where Windows will
   * not let the rename replace a file another program holds open, the bytes
   * already safe on disk are copied over it instead, which is no worse than
   * before.
   */
  function writeWhole(target, data, encoding) {
    if (inMemory(target)) {
      // Only a save routed through saveToMemory gets here, and it takes the bytes; anything else is refused.
      if (!capturing) throw lockerOnly(target);
      capturing.push({ target, bytes: typeof data === 'string' ? Buffer.from(data, encoding || 'utf8') : Buffer.from(data) });
      return;
    }
    let real = target;
    try {
      real = fs.realpathSync(target);
    } catch {
      /* a new file: there is no link to follow */
    }
    const old = fs.existsSync(real) ? fs.statSync(real) : null;
    if (old) fs.accessSync(real, fs.constants.W_OK);
    const temp = path.join(path.dirname(real), `.${path.basename(real)}.${process.pid}.saving`);
    try {
      writeSynced(temp, data, encoding);
      if (old) {
        try {
          fs.chmodSync(temp, old.mode);
        } catch {
          /* a disk that keeps no modes */
        }
      }
      try {
        fs.renameSync(temp, real);
      } catch (err) {
        if (!old || !['EPERM', 'EACCES', 'EBUSY'].includes(err.code)) throw err;
        fs.copyFileSync(temp, real);
      }
    } finally {
      try {
        fs.rmSync(temp, { force: true });
      } catch {
        /* already renamed into place */
      }
    }
  }

  /**
   * `writeWhole` for a window's Save, the same steps, awaited. Written in
   * place, an encrypted workbook of 7 KB held this thread, and with it every
   * other window's typing, for 300 ms while Windows wrote, synced and renamed
   * it. Two saves of one file go one after the other: they share the file
   * written beside it.
   */
  const writesTo = new Map();
  async function writeWholeAsync(target, data, encoding) {
    if (inMemory(target)) {
      await memoryFiles().write(target, typeof data === 'string' ? Buffer.from(data, encoding || 'utf8') : Buffer.from(data));
      return;
    }
    let real = target;
    try {
      real = await fs.promises.realpath(target);
    } catch {
      /* a new file: there is no link to follow */
    }
    const before = writesTo.get(real) || Promise.resolve();
    const mine = before.catch(() => {}).then(async () => {
      const old = await fs.promises.stat(real).catch((err) => {
        if (err.code === 'ENOENT') return null;
        throw err;
      });
      if (old) await fs.promises.access(real, fs.constants.W_OK);
      const temp = path.join(path.dirname(real), `.${path.basename(real)}.${process.pid}.saving`);
      try {
        await writeSyncedAsync(temp, data, encoding);
        if (old) await fs.promises.chmod(temp, old.mode).catch(() => { /* a disk that keeps no modes */ });
        try {
          await fs.promises.rename(temp, real);
        } catch (err) {
          if (!old || !['EPERM', 'EACCES', 'EBUSY'].includes(err.code)) throw err;
          await fs.promises.copyFile(temp, real);
        }
      } finally {
        await fs.promises.rm(temp, { force: true }).catch(() => { /* already renamed into place */ });
      }
    });
    writesTo.set(real, mine);
    try {
      return await mine;
    } finally {
      if (writesTo.get(real) === mine) writesTo.delete(real);
    }
  }

  const PLAIN_TEXT_KINDS = new Set(['txt', 'md', 'markdown', 'csv', 'tsv', 'html', 'htm']);
  const OOXML_KINDS = new Set(['docx', 'docm', 'dotx', 'xlsx', 'xlsm', 'xltx', 'pptx', 'pptm', 'potx', 'ppsx']);
  const REFUSED_SNIFFS = new Set(['eml', 'msg', 'mbox', 'emlx', 'olm', 'pst', 'ost', 'vcf', 'ics', 'unknown']);

  /** Decide the kind, converting the formats we do not write. */
  function load(bytes, filePath) {

    const detected = sniff(bytes, filePath ? path.basename(filePath) : '');
    let kind = detected.kind;
    // A text file is a text file. A clarifications.txt that begins with
    // "From:" and "Subject:" was sniffed as an email message and refused,
    // when the person had asked for a text file and we open those. The
    // extension wins for the plain-text kinds when the sniff names a kind
    // this service would refuse.
    const byExt = filePath ? kindFromExtension(path.basename(filePath)) : null;
    if (byExt && PLAIN_TEXT_KINDS.has(byExt) && kind !== byExt && REFUSED_SNIFFS.has(kind)) kind = byExt;

    if (kind === 'zip' || detected.container === 'ooxml') {
      try {
        kind = refineOoxml(readZip(Buffer.from(bytes)).entries.map((e) => e.name));
      } catch {
        /* keep what sniff said */
      }
    } else if (detected.container === 'zip' && OOXML_KINDS.has(kind)) {
      // A package whose first entry is not [Content_Types].xml — some
      // writers put it last — is sniffed by its extension alone; its parts
      // say what it really is (a document decrypted from a .pptx name).
      try {
        const refined = refineOoxml(readZip(Buffer.from(bytes)).entries.map((e) => e.name));
        if (refined !== 'zip' && refined[0] !== kind[0]) kind = refined;
      } catch {
        /* keep what sniff said */
      }
    }

    const buf = Buffer.from(bytes);
    switch (kind) {
      case 'xlsx':
      case 'xlsm':
      case 'xltx':
        return { kind: 'sheet', bytes: buf, source: kind };
      case 'docx':
      case 'docm':
      case 'dotx':
        return { kind: 'doc', bytes: buf, source: kind };
      case 'pptx':
      case 'pptm':
      case 'potx':
      case 'ppsx':
        return { kind: 'deck', bytes: buf, source: kind };
      case 'csv':
      case 'tsv': {
        const { rows, delimiter } = readDelimited(bytes);
        const { text, encoding, bom } = readText(bytes);
        const eol = text.includes('\r\n') ? '\r\n' : '\n';
        const finalEol = text.endsWith('\n');
        // Whether Save would write these very bytes back: a file with an ending of its own is written only then.
        const lossless = Buffer.from(encodeText(text, { encoding, bom })).equals(Buffer.from(bytes));
        const same = lossless && `${writeDelimited(rows, { delimiter, eol })}${finalEol ? eol : ''}` === text;
        return {
          // How the file was written, for Save to write it the same way.
          delimited: { rows, from: kind, delimiter, encoding, bom, eol, finalEol, lossless, same },
          kind: 'sheet',
          bytes: rowsToWorkbook(rows, filePath ? path.basename(filePath, path.extname(filePath)) : 'Sheet1', { dates: true }),
          source: kind,
          converted: { from: kind, delimiter },
        };
      }
      case 'ods': {
        const odf = readOdf(bytes);
        return { kind: 'sheet', bytes: odfSheetsToWorkbook(odf), source: 'ods', converted: { from: 'ods', rulesNotRead: [...(odf.validations?.values() || [])].some((rule) => !rule) } };
      }
      case 'odt': {
        // Read whole — styles, lists, tables, pictures, the page — and written as the .docx it is.
        return { kind: 'doc', bytes: Buffer.from(odtToDocx(readOdt(bytes))), source: 'odt', converted: { from: 'odt' } };
      }
      case 'odp': {
        const odf = readOdf(bytes);
        return { kind: 'deck', bytes: odpSlidesToDeck(odf), source: 'odp', converted: { from: 'odp' } };
      }
      case 'rtf': {
        // Read whole — headings, lists at their levels, tables with their widths and merges, links, pictures,
        // the page — where it came in as paragraphs of runs and tables of plain cells.
        return { kind: 'doc', bytes: Buffer.from(odtToDocx(readRtfDocument(bytes))), source: 'rtf', converted: { from: 'rtf' } };
      }
      case 'md': {
        const md = readMarkdown(bytes);
        return {
          kind: 'doc',
          bytes: buildDocx({ paragraphs: markdownToParagraphs(md.blocks), styles: true }),
          source: 'md',
          // The front matter, the link definitions and the footnote bodies have
          // no home in a document. They ride along here so that saving restores
          // the file rather than a lossy impression of it.
          converted: { from: 'md', markdown: md.meta },
        };
      }
      case 'txt': {
        const plain = plainFile(bytes);
        return { kind: 'doc', bytes: plainDocx(plain.text), plain, source: kind, converted: { from: kind } };
      }
      case 'wk1':
      case 'wk3':
      case 'slk':
      case 'dif':
      case 'dbf':
      case 'mdb':
        return legacySheetToXlsx(bytes, kind, filePath, filePath ? path.basename(filePath) : 'This file');
      case 'html': {
        // A web page as a document — headings, looks, links, lists at their levels, tables with their spans,
        // embedded pictures — where it came in as its words alone, one paragraph a block.
        return { kind: 'doc', bytes: Buffer.from(odtToDocx(readHtmlDocument(decodeText(bytes)))), source: kind, converted: { from: kind } };
      }
      case 'doc':
      case 'xls':
      case 'ppt': {
        const shown = filePath ? path.basename(filePath) : 'This file';
        const locked = `${shown} is password-protected. This suite cannot open an encrypted file yet — open it in the program that set the password, remove the password, and save it again.`;
        // Word 2.0 and 1.x, Windows Write, Word for DOS and Excel 2.1 to 4.0 are no compound file.
        if (!CompoundFile.is(bytes)) {
          if (kind === 'xls' && xlsKind(bytes)) return workbookToXlsx(bytes, shown, locked);
          if (kind !== 'doc' || !wordKind(bytes)) throw new Error(`Rutba Office cannot open ${detected.label || kind} files yet.`);
          return wordDocumentToDocx(bytes, shown, locked);
        }
        // A password-protected .docx, .xlsx or .pptx is a compound file
        // whatever its name says. The corpus found one opening as an empty
        // document and another refused as "a document, not a presentation".
        const app = new CompoundFile(bytes).application();
        if (app === 'encrypted') throw new Error(locked);
        if (!app || app === 'msg') {
          throw new Error(`${shown} is a compound file this suite does not read — not a Word, Excel or PowerPoint 97-2003 document.`);
        }
        // What is inside decides, not the name: a Word document called .xls is a Word document.
        if (app === 'doc') {
          try {
            return wordDocumentToDocx(bytes, shown, locked);
          } catch (err) {
            if (err.message === locked) throw err;
            // A document the reader cannot follow still shows the words it can find.
          }
        }
        if (app === 'ppt') {
          try {
            return presentationToPptx(bytes, shown, locked);
          } catch (err) {
            if (err.message === locked) throw err;
            // A presentation the reader cannot follow opens as a slide saying so.
          }
        }
        const legacy = legacyText(bytes);
        if (app === 'xls') {
          try {
            return workbookToXlsx(bytes, shown, locked);
          } catch (err) {
            if (err.message === locked) throw err;
            // A workbook the reader cannot follow opens as a sentence saying so.
          }
          return {
            kind: 'sheet',
            bytes: rowsToWorkbook([['This 97-2003 workbook could not be converted in full.']]),
            source: app,
            converted: { from: app, partial: true },
          };
        }
        return {
          kind: app === 'ppt' ? 'deck' : 'doc',
          bytes:
            app === 'ppt'
              ? buildPptx({ title: 'Imported presentation', slides: [{ layout: 'title', title: 'Imported presentation', body: 'The original slides could not be converted in full.' }] })
              : buildDocx({ paragraphs: blocksToParagraphs(legacy.blocks), styles: true }),
          source: app,
          converted: { from: app, partial: true },
        };
      }
      default:
        throw new Error(`Rutba Office cannot open ${detected.label || kind} files yet.`);
    }
  }

  /**
   * A default design, as Set as Default kept it, put on a new document: its
   * theme part and its styles part, each only when it is the part it says
   * it is and of a sensible size. The document stays unmodified.
   */
  function applyDefaultDesign(view, design) {
    const d = view?.doc?.doc;
    if (!d) return;
    const fits = (xml, root) => typeof xml === 'string' && xml.length < 4 * 1024 * 1024 && new RegExp(`<${root}\\b`).test(xml.slice(0, 2000));
    if (fits(design.theme, 'a:theme')) d.setThemePart(design.theme);
    if (fits(design.styles, 'w:styles')) {
      d.ensureParagraphStyles();
      d.pkg.write_('word/styles.xml', Buffer.from(design.styles, 'utf8'));
    }
    view._stylesWritten?.();
    view._invalidate?.();
    d.dirty = false;
  }

  /** A path on another computer — `\\server\share` or `//server/share` — which Windows answers by sending its sign-in. */
  const isNetworkPath = (p) => /^[\\/]{2}|^[\\/]\?\?[\\/]/.test(String(p || ''));

  function engineFor(kind, bytes) {
    if (kind === 'sheet') return SheetView.open(Buffer.from(bytes), { viewportWidth: 1100, viewportHeight: 620 });
    if (kind === 'doc') return openDocx(Buffer.from(bytes));
    if (kind === 'deck') return Deck.open(Buffer.from(bytes));
    throw new Error(`unknown document kind: ${kind}`);
  }

  /**
   * The same, for a file being opened: its parts are inflated off the main
   * process first (zlib's own threads), so a large workbook no longer holds
   * every window still while it unzips; only the reading of its XML is left
   * on this process.
   */
  async function engineForAsync(kind, bytes) {
    if (kind !== 'sheet' && kind !== 'doc' && kind !== 'deck') throw new Error(`unknown document kind: ${kind}`);
    const pkg = await OoxmlPackage.readAsync(Buffer.from(bytes));
    if (kind === 'sheet') return SheetView.open(pkg, { viewportWidth: 1100, viewportHeight: 620 });
    if (kind === 'doc') return openDocx(pkg);
    return new Deck(pkg);
  }

  /**
   * Opening a file, written once as steps that may wait — reading the file
   * and building its engine. `open` runs them at once; `openAsync`, which
   * the windows call, waits on both, so the main process is free while a
   * file comes off a slow drive and while its parts are unzipped.
   */
  function* openSteps({ path: filePath, kind: expected, width, slide, password = null }, win) {
    let bytes;
    try {
      bytes = yield { read: filePath };
    } catch (err) {
      if (err?.code === 'EUNSAVED') throw err;
      throw new Error(plainFsError(err, filePath) || plainRefusal(err, filePath), { cause: err });
    }
    // From the Locker: opened with its sealed work ('sealed'), or as saved with that work set aside, to be
    // offered ('offered') or kept though it would not open ('unread').
    const work = lockerWork.get(bytes) || null;
    // A password-protected file: the window asks for the password and
    // opens it again with it. No session exists until it has opened.
    // The password is tried off this thread where the open can wait (`openWaiting`).
    const unlocked = yield { unlock: [bytes, filePath, password] };
    if (unlocked.locked) return { locked: true, ...unlocked.locked, path: filePath };
    bytes = unlocked.bytes;
    let loaded;
    let engine;
    try {
      loaded = load(bytes, filePath);
    } catch (err) {
      throw new Error(plainRefusal(err, filePath), { cause: err });
    }

    // The window says which kind it edits, and a file that turns out to be
    // another kind is refused with a sentence naming the app that does open
    // it. The extension decides which window a double-click opens, so a
    // document saved under an .xlsx name opened the Worksheets window, which
    // drew a document model and threw on the geometry it does not have: a
    // blank window, for as long as the person waited. Outside the catch
    // below, because this refusal is already the sentence — it must not be
    // wrapped in one about a file that could not be read.
    if (expected && loaded.kind !== expected) {
      const is = KIND_LABEL[loaded.kind] || 'another kind of file';
      const wanted = KIND_LABEL[expected] || 'what this window opens';
      const where = KIND_APP[loaded.kind];
      throw new Error(`${path.basename(filePath)} is ${is}, not ${wanted}.${where ? ` Open it in ${where}.` : ''}`);
    }

    try {
      engine = yield { build: [loaded.kind, loaded.bytes] };
    } catch (err) {
      throw new Error(plainRefusal(err, filePath), { cause: err });
    }

    // Whether Ctrl+S will write this file back in the format it came in.
    if (loaded.converted?.from) {
      loaded.converted = { ...loaded.converted, writesBack: EXPORTS[loaded.kind]?.includes(loaded.converted.from) ?? false };
    }

    const session = new Session({
      id: nextId(),
      kind: loaded.kind,
      filePath,
      engine,

      source: loaded.source,
      converted: loaded.converted,
      delimited: loaded.delimited,
      plain: loaded.plain,
      ownEnding: endingOf(filePath, loaded.converted?.from),
    });
    // The window that opened it: when that window closes, the session goes
    // with it. Nothing closed a session before this, so every document
    // ever opened stayed in memory for the life of the application — a
    // hundred and forty files into a run, the main process stalled for two
    // minutes.
    session.windowId = win?.id ?? null;
    // Opened with a password, saved with it, until Info clears it.
    if (unlocked.password) {
      session.setPassword(unlocked.password);
      session.warmKey();
    }
    sessions.set(session.id, session);
    // Reopened from the Locker with the work a lock or a crash left unsaved: it is not what the locked file holds.
    if (work === 'sealed') session.dirty = true;
    // A letter's recipient list is not opened by itself: the window asks
    // first (see the mail merge's `reattach`), as Word does.

    // `slide` matters for a deck: opening a presentation at slide 4 should
    // answer with slide 4, not with slide 1 and a second round trip.
    // The first model reads parts the open did not (a deck's slides, unzipped as they are asked for): a part
    // that will not unzip refuses the file in a sentence, and the session it would have had is let go.
    let model;
    try {
      model = modelOf(session, { width, slide });
    } catch (err) {
      sessions.delete(session.id);
      throw new Error(plainRefusal(err, filePath), { cause: err });
    }
    // Its earlier work could not be opened here: the window says so, and whether the Locker offers it later.
    return { ...session.meta(), model, ...(work === 'offered' || work === 'unread' ? { setAside: work } : {}) };
  }

  /**
   * Opening a recovered copy, as steps: the copy of a document with a
   * password is encrypted with it, and the password is tried where the
   * caller can wait (`openWaiting`) or at once (`openNow`).
   */
  function* recoverSteps({ file, password = null }, win) {
    const entry = recovery.index().find((e) => e.file === file);
    if (!entry) throw new Error('That recovered document is no longer there.');
    const full = path.join(recoveryDir, entry.file);
    let bytes;
    try {
      bytes = fs.readFileSync(full);
    } catch (err) {
      throw new Error(plainFsError(err, entry.name) || `${entry.name} could not be recovered.`);
    }
    const unlocked = yield { unlock: [bytes, entry.name, password] };
    if (unlocked.locked) return { locked: true, ...unlocked.locked, path: entry.path || null };
    bytes = unlocked.bytes;
    const session = new Session({
      id: nextId(),
      kind: entry.kind,
      filePath: entry.path || null,
      engine: engineFor(entry.kind, bytes),
      source: 'recovered',
      converted: null,
    });
    session.windowId = win?.id ?? null;
    if (unlocked.password) {
      session.setPassword(unlocked.password);
      session.warmKey();
    }
    session.dirty = true;
    session.recoveryFile = entry.file;
    session.recoveredAt = 0;
    sessions.set(session.id, session);
    return { ...session.meta(), recoveredFrom: entry.at, model: modelOf(session) };
  }

  // A locked file opened in memory (memory-files.js) is read from the table,
  // never from the disk: there is nothing at its path.
  // Work a lock, an autosave or a crash left sealed and not yet saved: the document opens with it, still
  // unsaved, so a save after it does not drop that work. The copy is in the current format whatever the
  // file's (a .doc's is a .docx), and opens by what is in it. A copy that will not open is set aside: left
  // where it is (offered once the file is closed when it opens then), and the file opened as it was saved,
  // marked as nothing unsaved, so no save, autosave or lock of it seals over that copy or forgets it. What
  // each read was is noted here.
  const lockerWork = new WeakMap();
  const unsavedHere = () => new MemoryFileError('EUNSAVED', 'This file has unsaved work kept in the Locker. Open it again from its window.');
  const readDocument = (p) => {
    if (!inMemory(p)) return fs.readFileSync(p);
    // The sealed copy is opened by the Locker, which this open cannot wait for. Every window and check opens
    // through openAsync; this one refuses rather than open the saved file over that work.
    if (memoryFiles().entry(p)?.info?.unsaved) throw unsavedHere();
    return memoryFiles().readSync(p);
  };
  const readDocumentAsync = async (p) => {
    if (!inMemory(p)) return fs.promises.readFile(p);
    const held = memoryFiles().entry(p);
    if (held?.info?.unsaved) {
      const b = held.recovered ? await held.recovered().catch(() => null) : null;
      if (b?.length) {
        const out = Buffer.from(b);
        b.fill(0);
        lockerWork.set(out, 'sealed');
        return out;
      }
      const aside = held.setAside ? await held.setAside() : false;
      if (!aside) throw unsavedHere();
      const saved = await memoryFiles().read(p);
      if (aside === 'offered' || aside === 'unread') lockerWork.set(saved, aside);
      return saved;
    }
    return memoryFiles().read(p);
  };

  function openNow(steps) {
    let step = steps.next();
    while (!step.done) {
      let value;
      try {
        value = step.value.read ? readDocument(step.value.read) : step.value.unlock ? unlock(...step.value.unlock) : engineFor(...step.value.build);
      } catch (err) {
        step = steps.throw(err);
        continue;
      }
      step = steps.next(value);
    }
    return step.value;
  }

  async function openWaiting(steps) {
    let step = steps.next();
    while (!step.done) {
      let value;
      try {
        value = step.value.read ? await readDocumentAsync(step.value.read) : step.value.unlock ? await unlockAsync(...step.value.unlock) : await engineForAsync(...step.value.build);
      } catch (err) {
        step = steps.throw(err);
        continue;
      }
      step = steps.next(value);
    }
    return step.value;
  }

  const TEMPLATES = {
    sheet: () => buildXlsx({ sheets: [{ name: 'Sheet1', rows: [] }] }),
    budget: () =>
      buildXlsx({
        sheets: [
          {
            name: 'Budget',
            rows: [
              ['Item', 'Budget', 'Actual', 'Variance'],
              ['Rent', 1200, 1200, '=B2-C2'],
              ['Utilities', 180, 0, '=B3-C3'],
              ['Supplies', 240, 0, '=B4-C4'],
              ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'],
            ],
          },
        ],
      }),
    invoice: () =>
      buildXlsx({
        sheets: [
          {
            name: 'Invoice',
            rows: [
              ['Invoice'],
              [],
              ['Description', 'Quantity', 'Unit price', 'Amount'],
              ['', 1, 0, '=B4*C4'],
              ['', 1, 0, '=B5*C5'],
              [],
              ['', '', 'Total', '=SUM(D4:D5)'],
            ],
          },
        ],
      }),
    doc: () => buildDocx({ paragraphs: [{ text: '' }], styles: true }),
    letter: () =>
      buildDocx({
        styles: true,
        paragraphs: [
          { text: 'Your name', bold: true, size: 13 },
          { text: 'Your address' },
          { text: '' },
          { text: new Date().toLocaleDateString(undefined, { dateStyle: 'long' }) },
          { text: '' },
          { text: 'Dear …,' },
          { text: '' },
          { text: '' },
          { text: 'Yours sincerely,' },
        ],
      }),
    report: () =>
      buildDocx({
        styles: true,
        paragraphs: [
          { text: 'Report title', style: 'Heading1', bold: true, size: 20 },
          { text: 'Prepared by … · ' + new Date().toLocaleDateString() },
          { text: '' },
          { text: 'Summary', style: 'Heading2', bold: true, size: 15 },
          { text: '' },
          { text: 'Findings', style: 'Heading2', bold: true, size: 15 },
          { text: '' },
        ],
      }),
    deck: () => DECK_TEMPLATES.blank(),
    pitch: () => DECK_TEMPLATES.pitch(),
  };

  /** A gallery template's picture as a data address, read once; null when it has none yet. */
  const galleryThumbs = new Map();
  function galleryThumb(entry) {
    if (!galleryThumbs.has(entry.id)) {
      let url = null;
      try {
        url = 'data:image/png;base64,' + fs.readFileSync(thumbPath(entry)).toString('base64');
      } catch {
        url = null;
      }
      galleryThumbs.set(entry.id, url);
    }
    return galleryThumbs.get(entry.id);
  }

  /* ── models ───────────────────────────────────────────────────────────── */

  const numericOrNull = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null);

  /** A sheet-qualified range's sheet and its plain range text, quoted or not. */
  function splitSheetRange(text) {
    const m = /^(?:'([^']*)'|([^!']+))!(.+)$/.exec(String(text));
    return m ? [m[1] ?? m[2], m[3]] : [null, text];
  }

  /**
   * The sparklines drawn in the cells currently in view: `{at, type, colour,
   * values}`, the values read from each sparkline's own data range through
   * the calculation. Cheap on purpose — a lookup per visible cell against
   * the sheet's (usually few) groups, not a walk of the whole sheet.
   */
  function sheetSparklines(view, frame) {
    if (typeof view.sparklineGroups !== 'function') return [];
    const groups = view.sparklineGroups(view.activeSheet);
    if (!groups.length) return [];
    // Not `frame.cells` — that list is sparse, leaving out a blank cell with
    // nothing else to draw, which is exactly what a sparkline cell normally
    // is. `columns`/`rows` name every index in the viewport regardless.
    const rows = new Set((frame.rows || []).map((r) => r.index));
    const cols = new Set((frame.columns || []).map((c) => c.index));
    if (!rows.size || !cols.size) return [];
    const valuesOf = (spark) => {
      const [dataSheet, rangeText] = splitSheetRange(spark.data);
      const [a, b] = rangeText.split(':');
      let from;
      let to;
      try { from = parseRef(a); to = b ? parseRef(b) : from; } catch { return null; }
      const values = [];
      if (from.row === to.row) {
        for (let c = from.col; c <= to.col; c++) values.push(numericOrNull(view.calc.getValue(dataSheet ?? view.activeSheet, from.row, c)));
      } else {
        for (let r = from.row; r <= to.row; r++) values.push(numericOrNull(view.calc.getValue(dataSheet ?? view.activeSheet, r, from.col)));
      }
      return values;
    };
    const out = [];
    for (const group of groups) {
      // One axis for the whole group needs every sparkline's numbers, in view
      // or not; read once, and only when one of them is on screen.
      const shares = group.minType === 'group' || group.maxType === 'group';
      let all = null;
      for (const spark of group.sparklines) {
        let at;
        try { at = parseRef(String(spark.at).split(':')[0]); } catch { continue; }
        if (!rows.has(at.row) || !cols.has(at.col)) continue;
        const values = valuesOf(spark);
        if (!values) continue;
        if (shares && !all) all = group.sparklines.flatMap((s) => valuesOf(s) || []);
        const shape = sparklineShape(group, values, all);
        out.push({
          at, type: group.type, colour: group.colour, values,
          floor: shape.floor, ceil: shape.ceil, points: shape.points,
          axis: group.axis, marks: group.marks, markColour: group.colours?.high ?? null,
        });
      }
    }
    return out;
  }

  function sheetModel(session) {
    const view = session.engine;
    // The editor never reads pages; paginating on every keystroke is what made
    // a long specification take seconds per character. (Ignored by a sheet.)
    const frame = view.render({ pages: false });
    return {
      ...frame,
      sheets: view.sheetNames(),
      activeSheet: view.activeSheet,
      canUndo: view.canUndo,
      canRedo: view.canRedo,
      names: typeof view.names === 'function' ? view.names() : [],
      // What the ribbon needs to show a pressed button: the formatting of the
      // selection, whether the sheet is protected, and where the panes are
      // frozen. Without these the toolbar can apply formatting but never
      // reflect it, which reads as a toolbar that does not work.
      format: typeof view.formatState === 'function' ? view.formatState() : null,
      protection: typeof view.protection === 'function' ? view.protection() : null,
      frozen: typeof view.frozenPane === 'function' ? view.frozenPane() : null,
      tables: typeof view.sheetTables === 'function' ? view.sheetTables() : [],
      filtered: typeof view.sheetFilter === 'function' ? Boolean(view.sheetFilter()) : false,
      // Formulas → Error Checking: the list is only built while the pane is
      // open (view.errorChecking, set by the errorCheck op below), so a
      // workbook nobody is checking pays nothing for it. Live, because it is
      // read fresh off the model on every frame: fixing a cell drops its row
      // the moment the next frame is drawn.
      errors: view.errorChecking ? view.errorCells({ all: true }) : null,
      // Formulas → Watch Window: same shape as Error Checking — rows are
      // only resolved while the pane is open — but the refs themselves
      // (view.watches, kept by the watchAdd/watchRemove ops below) live for
      // as long as the session does, so closing the pane or switching
      // sheets never loses what was being watched. Nothing here is ever
      // written to the file: Excel does not keep a watch window in the
      // workbook either.
      watches: view.watchOpen ? resolveWatches(view.watches || [], view) : null,
      // Insert → Sparklines: one entry per sparkline cell in view, with the
      // values already resolved — the grid draws them straight, no lookup
      // of its own into the groups.
      sparklines: sheetSparklines(view, frame),
      // Who a new comment is signed by, for the card's reply box.
      commentAuthor: commentAuthor(),
    };
  }

  /**
   * Read something the model would like to show, or nothing.
   *
   * A document converted from RTF has no comments part and a document with no
   * `sectPr` has no geometry to report. Neither is a failure worth turning a
   * whole model into an exception over — the ribbon simply shows less.
   */
  const safely = (read) => {
    try {
      return read() ?? null;
    } catch {
      return null;
    }
  };

  /**
   * A mail merge document opened again: its list read back from where the
   * file says it is, as Word reattaches one. A list that has gone is not an
   * error — the document opens, and the window says where it looked.
   */
  /**
   * The recipient list a letter names, attached again — only when the person
   * says so, since the path came from the file, not from them. A path on a
   * network share is refused outright: opening it would hand the share this
   * computer's Windows sign-in, so it is chosen afresh from Select
   * Recipients or not at all.
   */
  function reattachMergeSource(session) {
    const view = session.engine;
    const saved = view?.merge?.saved;
    if (!saved?.path) return view.mergeSummary();
    if (isNetworkPath(saved.path)) throw new Error(`The recipient list ${saved.path} is on a network share, so it is not opened from the letter. Choose it with Select Recipients → Use an Existing List.`);
    if (!fs.existsSync(saved.path)) throw new Error(`The recipient list ${saved.path} was not found. Select Recipients to choose it again.`);
    view.attachMergeSource(readMergeSource(saved.path, { sheet: saved.sheet }), { restore: true });
    return view.mergeSummary();
  }

  /** The list a letter is waiting for, with what the window needs to ask about it: whether it is there, and whether it is on a share. */
  function mergeFacts(summary) {
    const path = summary?.pending?.path;
    if (!path) return summary;
    const network = isNetworkPath(path);
    // A share is not even looked at: a look is enough to send the sign-in.
    return { ...summary, pending: { ...summary.pending, network, found: network ? null : fs.existsSync(path) } };
  }

  /** How many merged documents of each kind this run has made: Letters1, Letters2… */
  const mergedCount = new Map();
  const MERGED_NAMES = { formLetters: 'Letters', email: 'Letters', envelopes: 'Envelopes', mailingLabels: 'Labels', catalog: 'Directory' };

  function mailMergeAction(session, action, a) {
    if (session.kind !== 'doc') throw new Error('Mail merge is a Word document\'s.');
    const view = session.engine;
    const changed = () => { session.dirty = true; session.version++; };
    switch (action) {
      case 'records': {
        const m = view.merge;
        const s = m.source;
        if (!s) return null;
        return { kind: s.kind, name: s.name, path: s.path ?? null, sheet: s.sheet ?? null, fields: s.fields, records: s.records, excluded: m.excluded, sort: m.sort, duplicates: findDuplicates(s) };
      }
      case 'sheets': {
        const src = readMergeSource(a.path);
        return { sheets: src.sheets || null, sheet: src.sheet || null, fields: src.fields, count: src.records.length };
      }
      case 'attach': {
        view.attachMergeSource(readMergeSource(a.path, { sheet: a.sheet || null }));
        changed();
        return view.mergeSummary();
      }
      // The list the letter names, attached when the person says so.
      case 'reattach': return reattachMergeSource(session);
      case 'attachContacts': {
        view.attachMergeSource(contactsToSource(a.contacts || []), { restore: Boolean(a.restore) });
        if (!a.restore) changed();
        return view.mergeSummary();
      }
      case 'createList': {
        if (!a.path) throw new Error('A new list needs a name to be saved under.');
        writing(a.path, () => writeMergeList(a.path, a.fields || [], a.rows || []));
        view.attachMergeSource(readMergeSource(a.path));
        changed();
        return view.mergeSummary();
      }
      case 'errors':
        return view.mergeErrors();
      // Rules → Ask and Fill-in: the questions to answer before a merge runs.
      case 'prompts':
        return view.mergePrompts({ range: a.range ?? 'all' });
      case 'finish': {
        // Letters made from a letter in the Locker are its words in new, untitled documents: they could be saved anywhere.
        staysInLocker(session, null);
        const merged = view.mergeToDocument({ range: a.range ?? 'all', answers: a.answers || {} });
        const type = view.merge.type || 'formLetters';
        const base = MERGED_NAMES[type] || 'Letters';
        const n = (mergedCount.get(base) || 0) + 1;
        mergedCount.set(base, n);
        const made = new Session({ id: nextId(), kind: 'doc', filePath: null, engine: openDocx(Buffer.from(merged.bytes)), source: 'merge' });
        made.untitled = `${base}${n}`;
        // Unsaved work from the start: closing it asks, as Word's Letters1 does.
        made.dirty = true;
        made.windowId = null;
        orphan(made);
        sessions.set(made.id, made);
        return { id: made.id, name: made.name, copies: merged.copies, records: merged.records, type, typeLabel: (MAIN_DOCUMENT_TYPES.find((t) => t.id === type) || {}).label || 'Letters' };
      }
      case 'messages':
        // E-mails made from a letter in the Locker carry its words out of it.
        staysInLocker(session, null);
        return view.mergeMessages({ range: a.range ?? 'all', toField: a.toField, subject: a.subject, format: a.format || 'html', answers: a.answers || {} });
      // Labels → New Document or Print, and Envelopes → Print: a document of
      // its own — Labels1, Envelope1 — for a window or the printer.
      case 'makeLabels':
      case 'makeEnvelope': {
        const base = action === 'makeLabels' ? 'Labels' : 'Envelope';
        const n = (mergedCount.get(base) || 0) + 1;
        mergedCount.set(base, n);
        const engine = openDocx(TEMPLATES.doc());
        if (action === 'makeLabels') engine.setLabelSheet(a.spec || {});
        else engine.setEnvelopeDocument(a.spec || {});
        const made = new Session({ id: nextId(), kind: 'doc', filePath: null, engine, source: 'mailings' });
        made.untitled = `${base}${n}`;
        made.dirty = true;
        made.windowId = null;
        orphan(made);
        sessions.set(made.id, made);
        return { id: made.id, name: made.name };
      }
      default:
        throw new Error(`mail merge has no action "${action}"`);
    }
  }

  function docModel(session) {
    const view = session.engine;
    // The editor never reads pages; paginating on every keystroke is what made
    // a long specification take seconds per character. (Ignored by a sheet.)
    const frame = view.render({ pages: false });
    // Remember what the window now holds, so the next edit can send only the
    // difference rather than the document.
    session.lastBlocks = frame.blocks.map((b) => JSON.stringify(b));
    return {
      ...frame,
      mailMerge: mergeFacts(frame.mailMerge),
      canUndo: view.canUndo,
      canRedo: view.canRedo,
      canEdit: view.canEdit,
      styles: typeof view.paragraphStyles === 'object' ? view.paragraphStyles : [],
      // The same styles RESOLVED — font, size, colour, spacing by style id —
      // for the page to paint from. `styles` above is the catalogue the
      // ribbon's style box lists; this is what each entry looks like.
      resolvedStyles: safely(() => view.docStyles) || null,
      format: typeof view.formatAtCaret === 'function' ? view.formatAtCaret() : null,
      // What the ribbon needs to show state rather than only to change it: the
      // page geometry behind Layout, the headers and footers behind Insert, and
      // the comments behind Review. All were readable and none were read.
      // `section` is a getter on the view; the bands and comments live on the
      // backend behind it. All three are wrapped because a document opened from
      // a converted format may have no backend that answers them.
      section: safely(() => view.section),
      bands: docBands(session),
      comments: safely(() => view.doc?.comments?.()) || [],
      // Design → Themes, Colours, Fonts and Effects: what the theme part says now.
      design: safely(() => { const d = view.doc?.doc; const part = d?.themePart?.(); return readThemeDesign(part ? d.pkg.text(part) : null); }),
    };
  }

  /**
   * What changed, rather than what there is.
   *
   * Typing into a four-hundred paragraph document produced a 380 KB model and
   * re-rendered every block, per keystroke — the engine was never the slow
   * part, the round trip was. Almost every edit touches one paragraph, so the
   * blocks are compared against what the window was last sent and only the run
   * that actually differs crosses: a common prefix, a common suffix, and the
   * span between them.
   *
   * When the shape of the change is not a simple splice — a style sweep, a
   * find-and-replace — this hands back the whole model instead. Correct is the
   * floor; fast is the goal above it.
   */
  /**
   * A document's headers, footers and watermark for the window. A picture
   * watermark goes as a URL the main process holds, made once for each
   * picture: the bands ride every edit, and the picture must not.
   */
  function docBands(session) {
    const view = session.engine;
    const bands = safely(() => view.doc?.headerFooters?.());
    const mark = bands?.watermark;
    if (!mark?.picturePart) return bands;
    const bytes = safely(() => view.doc.doc.pkg.read(mark.picturePart));
    if (!bytes) return { ...bands, watermark: null };
    const known = session.watermarkBlob;
    if (!known || known.bytes !== bytes) {
      if (known?.id) releaseBlob(known.id);
      const held = holdBlob(bytes, mark.pictureType || 'image/png', path.basename(mark.picturePart));
      session.watermarkBlob = { bytes, url: held.url, id: held.id };
    }
    return { ...bands, watermark: { ...mark, picture: session.watermarkBlob.url } };
  }

  function docDelta(session) {
    const view = session.engine;
    // The editor never reads pages; paginating on every keystroke is what made
    // a long specification take seconds per character. (Ignored by a sheet.)
    const frame = view.render({ pages: false });
    const next = frame.blocks.map((b) => JSON.stringify(b));
    const prev = session.lastBlocks;
    session.lastBlocks = next;

    const common = {
      selection: frame.selection,
      format: typeof view.formatAtCaret === 'function' ? view.formatAtCaret() : null,
      listLabels: frame.listLabels,
      // The notes ride every patch: inserting one changes one paragraph and
      // the list under the body, and the list is small.
      footnotes: frame.footnotes,
      endnotes: frame.endnotes,
      wordCount: frame.wordCount,
      characterCount: frame.characterCount,
      section: frame.section,
      // The bands too: a header, footer or watermark edit changes no block,
      // and without this the window kept the bands it opened with.
      bands: docBands(session),
      // And the bookmarks: adding one changes no block's text, and the
      // dialog lists them from the model it holds.
      bookmarks: frame.bookmarks,
      // The comments as well: deleting one may change no block's words, and
      // the Review tab's Delete and Show, and the Comments list, read them.
      comments: safely(() => view.doc?.comments?.()) || [],
      // Fields, the same reason: the Caption dialog's "Figure 3" preview
      // reads this rather than waiting for a block to change.
      fields: frame.fields,
      // The table of contents, read back: Update Table and Remove Table of
      // Contents only make sense once one exists, and neither ribbon button
      // has a block of its own to watch change.
      tableOfContents: frame.tableOfContents,
      // References: the sources, the citation style, the citations and
      // whether a bibliography is in — Manage Sources and Style change no block.
      references: frame.references,
      // Review → Track Changes: recording on or off — a document setting no
      // block carries, so a press of the ribbon button needs this to show.
      trackRevisions: frame.trackRevisions,
      // Every drawing on the page: the Selection Pane lists them, and an
      // Arrange command (an order, a rename, the eye) may change no block.
      drawings: frame.drawings,
      // Layout → Hyphenation: a setting of the document, which no block carries.
      hyphenation: frame.hyphenation,
      // Review → Restrict Editing: a setting and marks no block's words
      // show, and the page highlights and refuses by them.
      protection: frame.protection,
      // Mailings: the merge's kind, list and preview — Start Mail Merge,
      // Select Recipients and the record box change no block at all.
      mailMerge: mergeFacts(frame.mailMerge),
      sectionCount: frame.sectionCount,
      // An envelope added in front: a section of its own, which no block
      // change alone tells the page to draw at the envelope's size.
      envelope: frame.envelope,
      canUndo: view.canUndo,
      canRedo: view.canRedo,
    };

    if (!prev) return { model: docModel(session) };
    // The styles part changed under the edit (an envelope's styles written):
    // the whole model, so the page paints from the new styles too.
    if (view.stylesChanged) {
      view.stylesChanged = false;
      return { model: docModel(session) };
    }

    let head = 0;
    while (head < prev.length && head < next.length && prev[head] === next[head]) head++;
    let tail = 0;
    while (
      tail < prev.length - head &&
      tail < next.length - head &&
      prev[prev.length - 1 - tail] === next[next.length - 1 - tail]
    ) {
      tail++;
    }

    const removed = prev.length - head - tail;
    const inserted = frame.blocks.slice(head, next.length - tail);

    // A change touching more than a screenful is not worth splicing.
    if (inserted.length > 60) return { model: { ...frame, ...common, styles: view.paragraphStyles } };

    return { patch: { from: head, removed, blocks: inserted, ...common } };
  }

  /**
   * A deck session's picture blobs and slide thumbnails, kept for the session.
   *
   * One blob per picture part: a fifteen-megabyte deck held ten megabytes of
   * pictures afresh on every operation before this. One thumbnail per slide,
   * keyed on the slide part's own XML: a slide that changed is drawn again,
   * the eighteen that did not are not. `thumbnailOf(o, false)` answers from
   * the cache or not at all — the open model draws the slides near the one
   * shown and leaves the rest to the window, which asks after its first
   * paint, so a deck shows its slide before its sidebar is complete rather
   * than after.
   */
  function deckThumbnailer(session) {
    const deck = session.engine;
    const blobs = session.blobs || (session.blobs = new Map());
    const pictures = session.pictureBlobs || (session.pictureBlobs = new Map());

    // A picture's own source, or — for a shape filled *with* a picture
    // rather than drawn *as* one — its fill's, so the same resolver draws
    // both a `<p:pic>` and a rectangle with a picture fill.
    const resolveImage = (shape) => {
      const source = shape.source?.part ? shape.source : shape.fill?.type === 'picture' ? shape.fill.source : null;
      if (!source?.part) return null;
      // Held again when the part's bytes are new: a 3D model turned rewrites its picture in place.
      const bytes = deck.media(source.part);
      if (!bytes) return null;
      const known = pictures.get(source.part);
      if (known && known.bytes === bytes) return known.url;
      // The picture's old bytes are let go when it has new ones.
      if (known?.id) releaseBlob(known.id);
      // A window draws no metafile: an EMF or a WMF played as an SVG (an EMF
      // of bitmaps only, as a PNG), or the picture's empty frame when neither
      // can be made of it.
      if (metafileKind(bytes, source.part)) {
        const drawn = drawablePicture(Buffer.from(bytes), source.part);
        pictures.set(source.part, { bytes, url: null, id: null });
        if (!drawn) return null;
        const held = holdBlob(drawn.bytes, drawn.type, path.basename(source.part).replace(/\.[^.]+$/, () => (drawn.type === 'image/png' ? '.png' : '.svg')));
        pictures.set(source.part, { bytes, url: held.url, id: held.id });
        return held.url;
      }
      const type = source.part.endsWith('.png') ? 'image/png' : source.part.endsWith('.gif') ? 'image/gif' : source.part.endsWith('.bmp') ? 'image/bmp' : 'image/jpeg';
      const held = holdBlob(bytes, type, path.basename(source.part));
      pictures.set(source.part, { bytes, url: held.url, id: held.id });
      return held.url;
    };
    // Thumbnails, cached per slide against the slide part's own XML: a deck
    // of nineteen slides must not be drawn nineteen times per keystroke, and
    // a slide that changed must be drawn again.
    const thumbs = session.thumbs || (session.thumbs = new Map());
    const thumbnailOf = (o, compute = true) => {
      try {
        // The design stamp too: a new theme or a master edit redraws every slide on it.
        const key = `${deck.designStamp ?? 0}:${deck.pkg?.text ? deck.pkg.text(o.part) : String(o.index)}`;
        const hit = thumbs.get(o.part);
        if (hit && hit.key === key) return hit.svg;
        if (!compute) return null;
        const svg = renderThumbnail(deck.slide(o.index), 220, { resolveImage });
        thumbs.set(o.part, { key, svg });
        return svg;
      } catch {
        return null;
      }
    };
    // A video's or a sound's own bytes, for the stage and the show to play.
    const MEDIA_TYPES = { mp4: 'video/mp4', m4v: 'video/x-m4v', mov: 'video/quicktime', webm: 'video/webm', wmv: 'video/x-ms-wmv', avi: 'video/x-msvideo', mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', wma: 'audio/x-ms-wma', aac: 'audio/aac' };
    const resolveMedia = (media) => {
      const part = media?.source?.part;
      if (!part || media.source.external) return null;
      const known = blobs.get(part);
      if (known) return known;
      const bytes = deck.media(part);
      if (!bytes) return null;
      const url = holdBlob(bytes, MEDIA_TYPES[part.split('.').pop().toLowerCase()] || 'application/octet-stream', path.basename(part)).url;
      blobs.set(part, url);
      return url;
    };
    return { resolveImage, resolveMedia, thumbnailOf };
  }

  /**
   * Slide Master view's strip: each master, then its layouts, each drawn
   * with its prompts and placeholder frames — kept against the design
   * stamp, since only a master, a layout or a theme edit changes them.
   */
  function masterViewOf(session, current) {
    const deck = session.engine;
    const { resolveImage } = deckThumbnailer(session);
    // Notes Master and Handout Master: one page, its placeholders, and which way the page is turned.
    const notesKind = /^ppt\/notesMasters\//.test(current) ? 'notes' : /^ppt\/handoutMasters\//.test(current) ? 'handout' : null;
    if (notesKind) {
      const size = deck.notesSize;
      return {
        kind: notesKind,
        current,
        items: [{ part: current, kind: notesKind, name: notesKind === 'notes' ? 'Notes Master' : 'Handout Master', thumbnail: safely(() => renderThumbnail(deck.partScene(current), 220, { resolveImage, placeholderFrames: true })) || null }],
        placeholders: safely(() => deck.masterPlaceholders(current)) || {},
        portrait: size.cy >= size.cx,
      };
    }
    const cache = session.masterThumbs || (session.masterThumbs = new Map());
    const thumb = (part) => {
      const key = `${deck.designStamp}:${part}`;
      const hit = cache.get(part);
      if (hit && hit.key === key) return hit.svg;
      const svg = safely(() => renderThumbnail(deck.partScene(part), 220, { resolveImage, placeholderFrames: true })) || null;
      cache.set(part, { key, svg });
      return svg;
    };
    const items = [];
    for (const m of safely(() => deck.masterList()) || []) {
      items.push({ part: m.part, kind: 'master', name: m.name, preserve: m.preserve, hasTitle: m.hasTitle, hasFooters: m.hasFooters, thumbnail: thumb(m.part) });
      for (const l of m.layouts) items.push({ ...l, kind: 'layout', master: m.part, thumbnail: thumb(l.part) });
    }
    return { kind: 'slide', current, items };
  }

  function deckModel(session, { slide = 0, width = 960, master = null } = {}) {
    const deck = session.engine;
    const count = deck.slideCount;
    const index = Math.max(0, Math.min(slide, Math.max(0, count - 1)));
    // Slide Master view: the master or layout being edited stands where the
    // slide would, so the stage, its handles and the Format pane work on it
    // exactly as they do on a slide.
    const masterPart = master && typeof master === 'string' && Deck.isDesignPart(master) && safely(() => deck.partScene(master)) ? master : null;
    const current = masterPart ? deck.partScene(masterPart) : count ? deck.slide(index) : null;
    const { resolveImage, resolveMedia, thumbnailOf } = deckThumbnailer(session);
    return {
      // Slide Master view's strip and which part is on the stage, or null in the other views.
      masterView: masterPart ? masterViewOf(session, masterPart) : null,
      count,
      index,
      // The slides' own size, which a handout lays its slides out by.
      slideSize: deck.size,
      // A notes or handout master is a page of the notes' size.
      size: masterPart && /^ppt\/(notesMasters|handoutMasters)\//.test(masterPart) ? deck.notesSize : deck.size,
      outline: deck.outline().map((o) => ({ ...o, thumbnail: thumbnailOf(o, Math.abs(o.index - index) <= 2) })),
      // The deck's sections, for the headings in the strip and the sorter; none for most decks.
      sections: safely(() => deck.sections()) || [],
      // The deck's layouts, for the Designs pane. Read once per design:
      // reading them draws every placeholder of every one, and only a master
      // or theme edit (which moves the stamp) changes them.
      layouts: (session.layoutsAt === deck.designStamp && session.layouts) || ((session.layoutsAt = deck.designStamp), (session.layouts = safely(() => deck.layoutList()) || [])),
      // Review → every comment thread in the deck, and the name a new one is signed with.
      comments: safely(() => deck.comments()) || [],
      // Review → Compare: the slide on the stage by its own id, and the reviewer's changes as the deck now has them.
      slideId: count ? String(deck.slideParts[index]?.id ?? '') : null,
      review: session.review ? safely(() => reviewSummary(session, deckCompare)) : null,
      // Set Up Slide Show: who the show is for, looping, the range, the pen.
      showSettings: safely(() => deck.showSettings()),
      // Slide Show → Custom Slide Show: the named shows, each its slides in order.
      customShows: safely(() => deck.customShows()) || [],
      me: safeUserName() || 'Rutba Office user',
      // Design → the theme, colours, fonts and effects this deck has now, for the gallery to tick.
      design: safely(() => deck.designInfo(index)) || null,

      slide: current
        ? {
            ...current,
            // Each shape's drawing wrapped and tagged with its id, so the
            // show can hide, reveal and move one shape without a redraw.
            svg: renderSlide(current, { width, resolveImage, tagShapes: true, idPrefix: 'st_', placeholderFrames: Boolean(masterPart) }),
            // This slide's own background, distinct from `background` above
            // (which the scene shows, inherited when the slide states none)
            // — so the ribbon can tick the choice that is actually this slide's.
            ownBackground: safely(() => deck.background(masterPart || index)) ?? null,
            // Transitions → Sound: what plays as the slide comes in, and a URL to play it from.
            transitionSound: masterPart ? null : (() => {
              const s = safely(() => deck.transitionSound(index));
              return s ? { ...s, url: s.part ? resolveMedia({ source: { part: s.part } }) : null } : null;
            })(),
            shapes: current.shapes.map((s) => ({
              id: s.id,
              kind: s.kind,
              name: s.name,
              hidden: Boolean(s.hidden),
              // Which group (by id) this shape is a direct member of, or
              // null for one that sits straight on the slide — a group
              // itself is top-level too, so it also carries null unless it
              // is nested in another group.
              groupId: s.groupId ?? null,
              fill: s.fill ?? null,
              line: s.line ?? null,
              effects: s.effects ?? null,
              // Format Shape → 3-D Format and 3-D Rotation: the bevel, the depth and the camera.
              shape3d: s.shape3d ?? null,
              geometry: s.geometry,
              // Its outline, for Edit Points: the preset, or the path of its
              // own — left out past a size no one edits point by point (a map).
              preset: s.preset ?? null,
              path: s.path && s.path.d.length <= 60000 ? s.path : null,
              placeholder: s.placeholder,
              // Slide Master view: the words shown are the placeholder's prompt, not its own.
              prompt: Boolean(s.prompt),
              // Insert → Action: what a click on it does in the show.
              action: s.action ?? null,
              // Insert → Video and Audio: what it plays, and where the bytes are.
              media: s.media ? { kind: s.media.kind, url: resolveMedia(s.media) } : null,
              // Insert → Cameo: a shape the show fills with the camera, and the video Record took of it.
              cameo: Boolean(s.cameo),
              cameoRecording: Boolean(s.cameoRecording),
              // Insert → 3D Models: the view the model is drawn at.
              model3d: s.model3d ?? null,
              // A picture's alt text and title: a QR Code's text, for a double-click to open it again.
              descr: s.descr ?? null,
              // A picture's own part, for Redact to black out an area of it.
              picture: s.kind === 'picture' && s.source?.part ? { part: s.source.part } : null,
              title: s.title ?? null,
              // Insert → Object: the embedded document's program and name, for a double-click to open it.
              object: s.object ? { progId: s.object.progId, name: s.object.name, part: s.object.source?.part || null } : null,
              // What a run that states nothing is drawn with — the master's,
              // the layout's and the shape's own styles — so the ribbon shows
              // a title's real size rather than the ribbon's own default.
              textDefaults: s.textStyle?.[0] ? { size: s.textStyle[0].size ?? null, font: s.textStyle[0].font ?? null, color: s.textStyle[0].color ?? null, bold: s.textStyle[0].bold ?? null, italic: s.textStyle[0].italic ?? null, align: s.textStyle[0].align ?? null, rtl: s.textStyle[0].rtl ?? null } : null,
              text: (s.text || s.inheritedText)
                ? { paragraphs: (s.text || s.inheritedText).paragraphs.map((p) => ({ ...p, plain: p.runs.map((r) => r.text).join('') })), anchor: (s.text || s.inheritedText).anchor || 'top', vert: (s.text || s.inheritedText).vert || 'horz', columns: (s.text || s.inheritedText).columns || 1, warp: (s.text || s.inheritedText).warp ?? null }
                : null,
              // A table's rows and columns, plain data: each cell's words
              // the way a text box's are, and its box in slide pixels so the
              // window can put an editor exactly over the cell double-clicked.
              table: s.table
                ? {
                    rows: s.table.rows.length,
                    cols: s.table.columns.length,
                    // Which of its style's parts it takes — Table Design's options.
                    flags: s.table.flags || null,
                    cells: s.table.rows.map((row) => row.cells.map((cell) => ({
                      paragraphs: (cell.text?.paragraphs || []).map((p) => ({ ...p, plain: p.runs.map((r) => r.text).join('') })),
                      box: cell.box || null,
                      fill: cell.fill?.color || null,
                    }))),
                  }
                : null,
              // A chart's data, plain: the type, the title, the categories and
              // each series — read back through the engine's own reader, the
              // data-edit dialog's starting point.
              chart: s.kind === 'chart' ? safely(() => deck.chartData(index, s.id)) : null,
            })),
          }
        : null,
      canUndo: false,
      canRedo: false,
    };
  }

  function modelOf(session, opts) {
    if (session.kind === 'sheet') return sheetModel(session);
    if (session.kind === 'doc') return docModel(session);
    return deckModel(session, opts);
  }

  /* ── operations ───────────────────────────────────────────────────────── */

  const SHEET_OPS = {
    select: (v, a) => v.select(a.row, a.col, { extend: a.extend, add: a.add }),
    selectRow: (v, a) => v.selectRow(a.row, { extend: a.extend, add: a.add }),
    selectColumn: (v, a) => v.selectColumn(a.col, { extend: a.extend, add: a.add }),
    // Ctrl+A, and the corner above row 1 (whole: the sheet at once).
    selectAll: (v, a) => v.selectAll({ whole: Boolean(a?.whole) }),
    // The paper a file that names none is paged on: the window's starting paper (B66).
    unstatedPaper: (v, a) => v.setUnstatedPaper(a.paper),
    move: (v, a) => v.moveSelection(a.direction, a),
    // Home, Ctrl+Home and Ctrl+End, Shift stretching the selection there.
    homeEnd: (v, a) => v.homeEnd(a.to, { extend: Boolean(a.extend) }),
    scrollTo: (v, a) => v.scrollTo(a.x, a.y),
    viewport: (v, a) => {
      v.viewportWidth = a.width;
      v.viewportHeight = a.height;
    },
    beginEdit: (v, a) => v.beginEdit(a),
    updateDraft: (v, a) => v.updateDraft(a.text),
    cancelEdit: (v) => v.cancelEdit(),
    // What Data Validation said of the entry rides back as `opResult`: the
    // window says why a refused entry did not go in, or the rule's warning.
    commitEdit: (v, a) => {
      v.commitEdit(a);
      return v.refusal ? JSON.stringify({ refusal: v.refusal }) : undefined;
    },
    setCell: (v, a) => v.setCell(a.row, a.col, a.value),
    clear: (v) => v.clearSelection(),
    sheet: (v, a) => v.selectSheet(a.name),
    // The tabs: a new sheet, a renamed one, one taken out.
    addSheet: (v, a) => v.addSheet(a.name),
    renameSheet: (v, a) => v.renameSheet(a.from, a.to),
    removeSheet: (v, a) => v.removeSheet(a.name),
    merge: (v) => v.mergeSelection(),
    unmerge: (v) => v.unmergeSelection(),
    colWidth: (v, a) => v.setColWidth(a.col, a.width),
    rowHeight: (v, a) => v.setRowHeight(a.row, a.height),
    insertRows: (v, a) => v.insertRows(a.at, a.count || 1),
    deleteRows: (v, a) => v.deleteRows(a.at, a.count || 1),
    insertCols: (v, a) => v.insertCols(a.at, a.count || 1),
    deleteCols: (v, a) => v.deleteCols(a.at, a.count || 1),
    autoSum: (v, a) => v.autoSum(a.fn || 'SUM'),
    // Sort: the column it sorted by rides back, by its heading where the list has one.
    sort: (v, a) => {
      const plan = v.sortPlan();
      v.sortSelection({ ascending: a.ascending !== false, keys: Array.isArray(a.keys) ? a.keys : null });
      const key = Array.isArray(a.keys) && a.keys.length ? Number(a.keys[0].col) : plan.keyCol;
      const c = plan.columns.find((x) => x.col === key);
      return JSON.stringify({ column: c ? (c.heading ?? c.letter) : '', heading: Boolean(c?.heading), header: plan.header !== null });
    },
    // The Sort dialog's columns: the list's, named from its heading row.
    sortPlan: (v) => JSON.stringify(v.sortPlan()),
    paste: (v, a) => v.pasteText(a.text, a.html),
    // Data → From Picture → Receipt or Invoice: rows of typed values with their number formats, one step.
    putRecords: (v, a) => v.putRecords(a.rows),
    // Copy and Cut answer what goes on the system clipboard, the words and a table.
    copy: (v) => { v.markClipboard(); return JSON.stringify({ text: v.copyText(), html: v.copyHtml() }); },
    cut: (v) => { v.markClipboard({ cut: true }); return JSON.stringify({ text: v.copyText(), html: v.copyHtml() }); },
    pasteSpecial: (v, a) => v.pasteSpecial({ what: a.what, operation: a.operation, skipBlanks: Boolean(a.skipBlanks), transpose: Boolean(a.transpose), text: a.text ?? null, html: a.html ?? null }),
    fill: (v, a) => v.fill(a.target, { mode: a.mode || 'auto' }),
    refill: (v, a) => v.refill(a.mode),
    fillSeries: (v, a) => v.fillSeries({ direction: a.direction, type: a.type, unit: a.unit, step: a.step, stop: a.stop }),
    tab: (v, a) => v.tab(a.back),
    enter: (v, a) => v.enterKey(a.back),
    insertChart: (v, a) => v.insertChart(a),
    insertShape: (v, a) => v.insertShape(a),
    insertEquation: (v, a) => v.insertEquation(a),
    setEquation: (v, a) => v.setEquation(a),
    insertInk: (v, a) => v.insertInk({ strokes: a.strokes || [] }),
    insertShapeAt: (v, a) => v.insertShapeAt({ geometry: a.geometry, x: a.x, y: a.y, width: a.width, height: a.height, line: a.line || null }),
    insertWordArt: (v, a) => v.insertWordArt({ text: a.text, style: a.style || {}, size: Number(a.size) || 36 }),
    // Insert → SmartArt: the layout's shapes, laid out by the window, as one group at the selection; its id comes back.
    insertDiagram: (v, a) => v.insertDiagram({ name: a.name, shapes: a.shapes || [] }),
    setShapeText: (v, a) => v.setShapeText({ id: a.id, text: a.text }),
    // Shape Format → Text Effects → Transform: a shape's words along a preset's path, or straight again.
    setShapeWarp: (v, a) => v.setShapeWarp({ id: a.id, preset: a.preset ?? null }),
    formatBrush: (v, a) => v.markFormatBrush({ keep: Boolean(a.keep) }),
    formatBrushOff: (v) => v.clearFormatBrush(),
    paintFormat: (v) => v.paintFormat(),

    // Everything below was in the engine before it was in the ribbon. A cell
    // that cannot be made bold, a sheet that cannot be frozen and a column that
    // cannot be filtered are not missing features here — they were missing
    // buttons, which is the same thing to the person using it.
    setFormat: (v, a) => v.setFormat(a.delta || {}),
    cellStyle: (v, a) => v.applyCellStyle(a),
    updateCellStyle: (v) => { v.updateCellStyle(); },
    // The Data tab's tools: one column split on a delimiter; repeated rows removed.
    textToColumns: (v, a) => { v.lastResult = v.textToColumns({ delimiter: a.delimiter }); return v; },
    // Remove Duplicates: its dialog's columns first, then the rows removed
    // by the ticked ones; how many went and how many stay ride back.
    duplicatesPlan: (v) => JSON.stringify(v.duplicatesPlan()),
    removeDuplicates: (v, a) => {
      v.lastResult = v.removeDuplicates({ columns: a.columns ?? null, header: a.header ?? null });
      return JSON.stringify(v.lastResult);
    },
    // Data → Outline: Group and Ungroup (rows or columns), the + / − boxes
    // and level buttons of the gutter, Show and Hide Detail, Clear Outline.
    group: (v, a) => { v.group({ axis: a.axis, from: a.from, to: a.to }); },
    ungroup: (v, a) => { v.ungroup({ axis: a.axis, from: a.from, to: a.to }); },
    outlineToggle: (v, a) => { v.toggleOutlineGroup({ axis: a.axis || 'row', level: a.level, start: a.start }); },
    outlineLevel: (v, a) => { v.showOutlineLevel({ axis: a.axis || 'row', level: a.level }); },
    showDetail: (v) => { v.showDetail(); },
    hideDetail: (v) => { v.hideDetail(); },
    clearOutline: (v) => { v.clearOutline(); },
    autoOutline: (v) => { v.autoOutline(); },
    // Data → Subtotal and its Remove All; the count of groups rides back.
    subtotal: (v, a) => v.subtotal({
      groupBy: a.groupBy, fn: a.fn, columns: a.columns || [], replace: a.replace !== false, pageBreaks: Boolean(a.pageBreaks), summaryBelow: a.summaryBelow !== false,
    }).groups,
    removeSubtotals: (v) => v.removeSubtotals().removed,
    // Data → Advanced, and Clear; Data → Flash Fill (Ctrl+E). The count of
    // rows that passed, or of cells filled, rides back for the toast.
    advancedFilter: (v, a) => v.advancedFilter({
      list: a.list, criteria: a.criteria, action: a.action === 'copy' ? 'copy' : 'filter', copyTo: a.copyTo ?? null, unique: Boolean(a.unique),
    }).matched,
    clearAdvancedFilter: (v) => v.clearAdvancedFilter().shown,
    flashFill: (v) => v.flashFill().filled,
    // The list round the cell and its columns, for the Subtotal and Advanced
    // Filter dialogs — as text, since only a primitive rides back.
    listFields: (v) => JSON.stringify(v.listFields()),
    // Data → Consolidate and Data → Forecast Sheet; what each dialog opens
    // on, and what each made, ride back as text.
    consolidateInfo: (v) => JSON.stringify(v.consolidateInfo()),
    consolidate: (v, a) => JSON.stringify(v.consolidate({
      fn: a.fn || 'sum', refs: Array.isArray(a.refs) ? a.refs : [], topRow: Boolean(a.topRow), leftCol: Boolean(a.leftCol), links: Boolean(a.links),
    })),
    forecastInfo: (v) => JSON.stringify(v.forecastInfo()),
    forecastPreview: (v, a) => JSON.stringify(v.forecastPreview({
      timeline: a.timeline, values: a.values, end: a.end, kind: a.kind === 'column' ? 'column' : 'line',
      confidence: a.confidence === null ? null : Number(a.confidence ?? 0.95),
      seasonality: a.seasonality === 'auto' || a.seasonality === undefined ? 'auto' : Number(a.seasonality),
      completion: a.completion === 0 ? 0 : 1, aggregation: Number(a.aggregation || 1),
    }, { width: Number(a.width) || 580, height: Number(a.height) || 250 })),
    forecastSheet: (v, a) => JSON.stringify(v.forecastSheet({
      timeline: a.timeline, values: a.values, end: a.end, kind: a.kind === 'column' ? 'column' : 'line',
      confidence: a.confidence === null ? null : Number(a.confidence ?? 0.95),
      seasonality: a.seasonality === 'auto' || a.seasonality === undefined ? 'auto' : Number(a.seasonality),
      completion: a.completion === 0 ? 0 : 1, aggregation: Number(a.aggregation || 1),
    })),
    freeze: (v, a) => v.freezePanes(a.rows ?? 0, a.cols ?? 0),
    // View → Normal / Page Break Preview, and Split: kept in the sheet's
    // view the way Excel keeps them. The top and left panes of a split
    // scroll on their own (scrollSplit), which changes nothing in the file.
    setViewMode: (v, a) => { v.setViewMode(a.mode === 'pageBreakPreview' || a.mode === 'pageLayout' ? a.mode : 'normal'); },
    // Page Layout → Sheet Right-to-Left, kept in the sheet's view.
    setRightToLeft: (v, a) => { v.setRightToLeft(a.on !== false); },
    // View → Ruler in Page Layout; View → Custom Views (Show answers the
    // zoom it kept, as text); Page Layout → Background and its Delete.
    setShowRuler: (v, a) => { v.setShowRuler(a.on !== false); },
    addCustomView: (v, a) => v.addCustomView({
      name: a.name, printSettings: a.printSettings !== false, hiddenRowCol: a.hiddenRowCol !== false, zoom: a.zoom ?? 1, windowWidth: a.windowWidth, windowHeight: a.windowHeight,
    }),
    showCustomView: (v, a) => JSON.stringify(v.showCustomView(a.name)),
    deleteCustomView: (v, a) => { v.deleteCustomView(a.name); },
    setBackground: (v, a) => v.setBackground({ contentType: a.contentType, data: Buffer.isBuffer(a.data) ? a.data : a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64') }),
    deleteBackground: (v) => { v.deleteBackground(); },
    toggleSplit: (v) => { v.toggleSplit(); },
    setSplit: (v, a) => { v.setSplit({ width: a.width, height: a.height, top: a.top, left: a.left }); },
    scrollSplit: (v, a) => { v.scrollSplit({ rows: a.rows, cols: a.cols }); },
    // The page setup belongs to the workbook, not to a dialog that closes:
    // Excel keeps it in the sheet and in two defined names, and so does this,
    // so the person who opens the file next gets the setup it was made with.
    setPageSetup: (v, a) => writePageSetup(v, a.sheet || v.activeSheet, a.setup || {}),
    // Review → Protect Sheet / Protect Workbook, each with an optional
    // password hashed as Excel hashes one; Allow Edit Ranges, and a range's
    // password typed once (Unlock Range), which changes nothing in the file.
    protect: (v, a) => { v.protect({ password: a.password || '' }); },
    unprotect: (v, a) => { v.unprotect({ password: a.password || '' }); },
    protectWorkbook: (v, a) => { v.protectWorkbook({ password: a.password || '' }); },
    unprotectWorkbook: (v, a) => { v.unprotectWorkbook({ password: a.password || '' }); },
    setEditRange: (v, a) => { v.setEditRange({ was: a.was ?? null, title: a.title, ref: a.ref, password: a.password ?? null }); },
    deleteEditRange: (v, a) => { v.deleteEditRange(a.title); },
    unlockRange: (v, a) => { v.unlockRange(a.title, a.password || ''); },
    // The tabs' Hide, Unhide and Move, refused while the workbook is locked.
    // Rows or columns the selection runs through, hidden and shown again.
    hideLines: (v, a) => { v.hideLines(a.axis); },
    unhideLines: (v, a) => { v.unhideLines(a.axis, { all: Boolean(a.all) }); },
    unhideAllLines: (v) => { v.unhideAllLines(); },
    hideSheet: (v, a) => { v.hideSheet(a.name); },
    unhideSheet: (v, a) => { v.unhideSheet(a.name); },
    moveSheet: (v, a) => { v.moveSheet(a.name, a.to); },
    // A tab's colour ('#RRGGBB'), or null to take it off.
    tabColor: (v, a) => { v.setTabColor(a.name, a.color ?? null); },
    // A copy of a sheet after it. What the copy left on the first sheet
    // (charts, tables and the like) rides back as `opResult`, comma-joined.
    copySheet: (v, a) => v.copySheet(a.name).left.join(','),
    conditional: (v, a) => v.addConditionalRule(a.spec || {}),
    clearConditional: (v, a) => v.clearConditionalRules({ all: Boolean(a.all) }),
    // One rule taken off, the rest left: the rules list's Remove.
    removeConditional: (v, a) => { v.removeConditionalRule({ sqref: a.sqref, priority: a.priority }); },
    validation: (v, a) => v.addValidationRule(a.spec || {}),
    clearValidation: (v, a) => v.clearValidationRules({ all: Boolean(a.all) }),
    // The value found rides back as `opResult`, for the dialog's result line.
    goalSeek: (v, a) => JSON.stringify({ goalSeek: { converged: true, value: v.goalSeek({ set: a.set, to: a.to, by: a.by }).value, reached: Number(a.to) } }),
    dataTable: (v, a) => v.dataTable({ range: a.range, rowInput: a.rowInput, colInput: a.colInput }),
    defineName: (v, a) => v.defineName(a.name, a.ref),
    // Formulas → Create from Selection: a name a column, from the header row.
    namesFromSelection: (v) => { v.lastResult = v.namesFromSelection(); return v; },
    // Formulas → Error Checking: a toggle, not an edit — it changes nothing
    // in the file, only whether sheetModel builds the `errors` list. With no
    // `on` the ribbon button flips it; the pane's Close button passes false.
    errorCheck: (v, a) => { v.errorChecking = a.on === undefined ? !v.errorChecking : Boolean(a.on); return true; },
    // Formulas → Watch Window: watchOpen toggles the pane the same way
    // errorCheck does; watchAdd and watchRemove edit the list of watched
    // cells itself, which the pane keeps showing whether it is open or not.
    watchOpen: (v, a) => { v.watchOpen = a.on === undefined ? !v.watchOpen : Boolean(a.on); return true; },
    watchAdd: (v, a) => { v.watches = addWatches(v.watches || [], a.refs || []); return true; },
    watchRemove: (v, a) => { v.watches = removeWatch(v.watches || [], a.ref); return true; },
    // Formulas → Calculation: the workbook's mode (auto, autoNoTable, manual),
    // and Calculate Now / Calculate Sheet — the count worked out rides back.
    setCalcMode: (v, a) => { v.setCalcMode(a.mode); },
    calculate: (v, a) => v.calculate({ scope: a.scope || 'workbook' }),
    setHyperlink: (v, a) => v.setHyperlink(a),
    removeHyperlink: (v, a) => v.removeHyperlink(a),
    // A note signed by whoever the window says, else by the account at the keyboard.
    setNote: (v, a) => v.setNote({ ...a, author: a.author || safeUserName() }),
    removeNote: (v, a) => v.removeNote(a),
    // Review → comments: a thread, a reply, an edit, a deletion, resolve
    // and reopen — signed the way a note and a tracked change are, by the
    // account at the keyboard unless the window says otherwise. The new
    // comment's id rides back.
    addComment: (v, a) => v.addComment({ row: a.row, col: a.col, text: a.text, author: a.author || commentAuthor() }),
    editComment: (v, a) => { v.editComment({ id: a.id, text: a.text }); },
    deleteComment: (v, a) => v.deleteComment({ id: a.id }),
    deleteThread: (v, a) => v.deleteThread({ row: a.row, col: a.col }),
    resolveComment: (v, a) => { v.resolveComment({ row: a.row, col: a.col, done: a.done !== false }); },
    // Show Comments opens the pane the way Error Checking does; Previous and
    // Next select the thread before or after the active cell.
    commentsOpen: (v, a) => { v.commentsOpen = a.on === undefined ? !v.commentsOpen : Boolean(a.on); return true; },
    stepComment: (v, a) => v.stepComment(a.direction === 'prev' ? 'prev' : 'next'),
    // `addSparklines` returns the view itself (so it chains like the rest of
    // the engine's authoring calls); that is not an `opResult` a session
    // wants to cross the IPC wire, so it is dropped here rather than handed
    // back verbatim the way `v.addSparklines(...)` alone would.
    addSparklines: (v, a) => { v.addSparklines({ type: a.type, data: a.data, at: a.at }); },
    removeSparklines: (v, a) => v.removeSparklines(a.at),
    // How a sparkline group looks: line or column, colour, axis, points picked out.
    setSparklineGroup: (v, a) => v.setSparklineGroup(a.at, a.changes || {}),
    formatAsTable: (v, a) => v.formatAsTable(a),
    // The table under the active cell: its Total Row switch, what one
    // total cell totals, and its style or banded rows changed later.
    setTotalRow: (v, a) => { v.setTotalRow(a.on ?? null); },
    setTotalFunction: (v, a) => { v.setTotalFunction(a.fn ?? null); },
    setTableStyle: (v, a) => { v.setTableStyle({ style: a.style, stripes: a.stripes }); },
    insertPicture: (v, a) => v.insertPicture(a),
    pictureSource: (v, a) => { const src = v.pictureSource({ id: a.id }); return JSON.stringify({ data: Buffer.from(src.data).toString('base64'), contentType: src.contentType, name: src.name }); },
    replacePicture: (v, a) => v.replacePicture({ id: a.id, data: a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64'), contentType: a.contentType || 'image/png', aspect: a.aspect ?? null, alt: a.alt ?? null }),
    deleteName: (v, a) => v.deleteName(a.name),
    gotoName: (v, a) => v.gotoName(a.name),
    // The Name Box and Go To: a typed cell, range, columns or rows, on any sheet.
    goToRef: (v, a) => { v.goToRef(a.ref); },
    autoFilter: (v) => v.toggleAutoFilter(),
    applyFilter: (v, a) => v.applyFilter(a.table, a.column, a.values),
    // Number, Text and Date Filters: a comparison, a span, the top or bottom few.
    applyFilterRule: (v, a) => { v.applyFilterRule(a.table, a.column, a.rule); },
    // A header's filter arrow: its menu opened on a column (or closed, with
    // no table), and the menu's Sort A to Z and Z to A.
    filterPanel: (v, a) => { v.openFilterPanel(a.table ?? null, a.column); },
    sortFilter: (v, a) => { v.sortFilterColumn(a.table, a.column, a.ascending !== false); },
    findNext: (v, a) => v.findNext(a.text, a),
    // The Find box and Find and Replace: where the search went and which match of how many, and Find All's list.
    findStep: (v, a) => JSON.stringify(v.findStep(a.text, a)),
    findList: (v, a) => JSON.stringify(v.findAll(a.text, a).slice(0, 5000)),
    replaceNext: (v, a) => v.replaceNext(a.find, a.replace, a),
    replaceAll: (v, a) => v.replaceAll(a.find, a.replace, a),
    // Insert → PivotTable, and PivotChart & PivotTable on data (a `chart`
    // kind); the new pivot's name rides back.
    pivot: (v, a) => v.createPivot({
      name: a.name, source: a.source, target: a.target, rowFields: a.rowFields || [], colFields: a.colFields || [],
      dataFields: a.dataFields || [], chart: a.chart || null, fileName: a.fileName || null,
    }).name,
    // Without a name it is every pivot, and what was said of those left alone rides back.
    refreshPivot: (v, a) => { const { left } = v.refreshPivot(a.name) ?? {}; return left?.length ? JSON.stringify(left) : undefined; },
    // Get & Transform: a CSV source is read here, and only a delimited text file.
    addQuery: (v, a) => JSON.stringify(v.addQuery({ name: a.name, source: a.source, steps: a.steps || [], read: readChosenQuerySource })),
    editQuery: (v, a) => JSON.stringify(v.editQuery({ id: a.id, name: a.name, source: a.source, steps: a.steps, read: readChosenQuerySource })),
    refreshQueries: (v, a) => v.refreshQueries({ id: a.id ?? null, read: readSavedQuerySource }),
    removeQuery: (v, a) => v.removeQuery({ id: a.id }),
    previewQuery: (v, a) => JSON.stringify(v.previewQuery({ source: a.source, steps: a.steps || [], upTo: a.upTo ?? null, read: readChosenQuerySource, limit: a.limit || 100 })),
    // From Table/Range: the table at the active cell, or the block of data round it.
    querySourceHere: (v) => JSON.stringify(v.querySourceHere()),
    // Append and Merge: the workbook's tables and queries, another of which a query may read.
    querySources: (v) => JSON.stringify({ tables: v.workbook.tables().map((t) => ({ name: t.name, sheet: t.sheet })), queries: v.queries().map((q) => ({ id: q.id, name: q.name, table: q.load?.table || null })) }),
    // Automate → scripts: the workbook as a script reads it, and the edits it made applied as one undo step.
    scriptSnapshot: (v) => JSON.stringify(v.scriptSnapshot()),
    applyScript: (v, a) => v.applyScriptEdits(Array.isArray(a.edits) ? a.edits : []),
    // Queries & Connections → Edit: the query whole, steps and all.
    queryInfo: (v, a) => JSON.stringify(v.queries().find((q) => q.id === a.id) || null),
    // PivotTable Fields: the rows, columns and values of a pivot changed, and the pivot laid out again.
    pivotLayout: (v, a) => { v.setPivotLayout(a.name, { rows: a.rows || [], cols: a.cols || [], values: a.values || [], filters: a.filters }); },
    groupPivot: (v, a) => { v.groupPivotField(a.name, a.field, a.by ?? null); },
    // A row or column field's items sorted: by label, or by a value, up or down.
    pivotSort: (v, a) => { v.sortPivotField(a.name, a.field, { by: a.by ?? 'label', descending: Boolean(a.descending) }); },
    // Insert → PivotChart with the cursor in a pivot.
    insertPivotChart: (v, a) => { v.insertPivotChart({ kind: a.kind || 'column', title: a.title || '', fileName: a.fileName || null }); },
    // Insert → Slicer: what the cursor is in and its fields (for the
    // dialog, as text), the panels made, a panel's buttons pressed or its
    // filter cleared, its caption and columns.
    slicerSources: (v) => JSON.stringify(v.slicerSources()),
    insertSlicers: (v, a) => v.insertSlicers({ fields: Array.isArray(a.fields) ? a.fields : [] }).length,
    slicerSelect: (v, a) => { v.setSlicerSelection({ name: a.name, values: Array.isArray(a.values) ? a.values : null }); },
    slicerProps: (v, a) => { v.setSlicerProps({ name: a.name, caption: a.caption, columns: a.columns }); },
    // A drawing moved or resized by hand, and drawings deleted.
    drawingBox: (v, a) => { v.setDrawingBox({ id: a.id, x: a.x, y: a.y, width: a.width, height: a.height }); },
    deleteDrawings: (v, a) => v.deleteDrawings({ ids: Array.isArray(a.ids) ? a.ids : [] }),
    // Page Layout → Arrange: order, align and distribute, rotate and flip,
    // group and ungroup; the Selection Pane's show, hide and rename; several
    // picked drawings moved together.
    drawingBoxes: (v, a) => v.setDrawingBoxes({ boxes: Array.isArray(a.boxes) ? a.boxes : [] }),
    reorderDrawings: (v, a) => { v.reorderDrawings({ ids: a.ids || [], to: a.to }); },
    alignDrawings: (v, a) => { v.alignDrawings({ ids: a.ids || [], edge: a.edge }); },
    distributeDrawings: (v, a) => { v.distributeDrawings({ ids: a.ids || [], axis: a.axis }); },
    rotateDrawings: (v, a) => { v.rotateDrawings({ ids: a.ids || [], by: Number(a.by) || 0, to: a.to ?? null, flip: a.flip ?? null }); },
    groupDrawings: (v, a) => v.groupDrawings({ ids: a.ids || [] }),
    ungroupDrawings: (v, a) => v.ungroupDrawings({ ids: a.ids || [] }),
    drawingHidden: (v, a) => { v.setDrawingHidden({ id: a.id, hidden: a.hidden !== false }); },
    allDrawingsHidden: (v, a) => { v.setAllDrawingsHidden({ hidden: Boolean(a.hidden) }); },
    renameDrawing: (v, a) => { v.renameDrawing({ id: a.id, name: a.name }); },
    // Chart Design → Chart Title: the picked chart's title, or none.
    chartTitle: (v, a) => { v.setChartTitle({ id: a.id, title: a.title ?? '' }); },
    // Chart Design: an axis's title, data labels, the legend's place, a series' own colour.
    chartAxisTitle: (v, a) => { v.setChartAxisTitle({ id: a.id, axis: a.axis, title: a.title ?? '' }); },
    chartDataLabels: (v, a) => { v.setChartDataLabels({ id: a.id, on: Boolean(a.on) }); },
    chartLegend: (v, a) => { v.setChartLegend({ id: a.id, place: a.place }); },
    chartSeriesColour: (v, a) => { v.setChartSeriesColour({ id: a.id, series: a.series ?? 0, colour: a.colour ?? null }); },
    // Page Layout → Themes, Colours, Fonts and Effects: one of the suite's
    // themes, a palette (or Customise Colours' twelve), a font pair (or
    // Customise Fonts' two), a format scheme.
    workbookTheme: (v, a) => { v.setWorkbookTheme({ theme: a.theme, colors: a.colors, fonts: a.fonts, effects: a.effects, name: a.name }); },
  };

  /** What the ribbon calls a format, and what the document engine calls it. */
  const RUN_FORMATS = {
    bold: 'b',
    italic: 'i',
    underline: 'u',
    strike: 's',
    strikethrough: 's',
  };

  const DOC_OPS = {
    // Design → Themes, Colours, Fonts, Effects: the theme part redesigned —
    // `spec` is `{ theme }`, `{ colors }`, `{ fonts }` or `{ effects }` —
    // one undo step, and the styles read afresh from it.
    setDocTheme: (v, a) => {
      const d = v.doc.doc;
      const part = d.themePart();
      if (part) d._undoParts?.add(part);
      return v._edit('theme', null, () => {
        d.setThemePart(designedThemePart(part ? d.pkg.text(part) : null, a.spec || {}));
        v._stylesWritten();
        v._invalidate();
        return true;
      });
    },
    setSelection: (v, a) => v.setSelection(a.anchor, a.focus ?? a.anchor),
    moveCaret: (v, a) => v.moveCaret(a.direction, { extend: a.extend }),
    selectAll: (v) => v.selectAll(),
    insertText: (v, a) => v.insertText(a.text),
    deleteBackward: (v) => v.deleteBackward(),
    deleteForward: (v) => v.deleteForward(),
    deleteSelection: (v) => v.deleteSelection(),
    splitParagraph: (v) => v.splitParagraph(),
    // The renderer speaks in words and the engine in OOXML's letters. The
    // translation belongs here rather than in the ribbon, which should not have
    // to know that bold is called "b".
    toggleFormat: (v, a) => v.toggleFormat(RUN_FORMATS[a.tag] ?? a.tag),
    setRunFormat: (v, a) => v.setRunFormat(a.delta),
    clearFormat: (v) => v.clearFormat(),
    setParagraphFormat: (v, a) => v.setParagraphFormat(a.delta),
    // Home → Styles → right-click: Modify, and Update to Match Selection.
    modifyStyle: (v, a) => v.modifyStyle(a.styleId, a.spec || {}),
    updateStyleToMatch: (v, a) => v.updateStyleToMatch(a.styleId || null),
    setLink: (v, a) => v.setLink(a.url),
    insertTable: (v, a) => v.insertTable(a),
    // The bytes reach this process as a Uint8Array over the IPC, not a
    // Buffer: a picture inserted from the window's own file dialog was
    // written as the digits of its array until they were normalised here.
    insertImage: (v, a) => v.insertImage({ ...a, data: Buffer.isBuffer(a.data) ? a.data : a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64') }),
    insertObject: (v, a) => v.insertObject({ data: a.data ? Buffer.from(a.data) : (a.ext === 'xlsx' ? TEMPLATES.sheet() : a.ext === 'pptx' ? TEMPLATES.deck() : TEMPLATES.doc()), ext: a.ext, name: a.name, icon: Buffer.from(a.icon), widthPx: a.widthPx, heightPx: a.heightPx }),
    insertSignatureLine: (v, a) => v.insertSignatureLine({ ...a, png: Buffer.isBuffer(a.png) ? a.png : a.png instanceof Uint8Array ? Buffer.from(a.png) : Buffer.from(String(a.png ?? ''), 'base64') }),
    removeImage: (v, a) => v.removeImage({ block: a.block, image: a.image ?? 0 }),
    // Wrap Text and Position: a picture in the line, or floating with the text round it.
    setImageLayout: (v, a) => v.setImageLayout(a),
    setImageSize: (v, a) => v.setImageSize(a),
    // Edit in Image: the picture's bytes out (base64 JSON), and the edited picture back in its place.
    pictureSource: (v, a) => { const src = v.pictureSource(a.block, a.image ?? 0); return JSON.stringify({ data: Buffer.from(src.data).toString('base64'), contentType: src.contentType, name: src.name }); },
    replacePicture: (v, a) => v.replacePicture({ block: a.block, image: a.image ?? 0, data: a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64'), contentType: a.contentType || 'image/png', widthPx: a.widthPx ?? null, heightPx: a.heightPx ?? null, alt: a.alt ?? null }),
    // Insert → 3D Models: the model's .glb for the window to draw again, and its picture at a new view.
    model3dSource: (v, a) => { const src = v.model3dSource(a.block, a.image ?? 0); return JSON.stringify({ data: Buffer.from(src.data).toString('base64'), view: src.view }); },
    setModel3dView: (v, a) => v.setModel3dView(a.block, a.image ?? 0, { png: a.png instanceof Uint8Array ? Buffer.from(a.png) : Buffer.from(String(a.png ?? ''), 'base64'), view: a.view || {} }),
    // Insert → Text Box, and Arrange on the page's drawings: each change
    // names drawings by the id Word gave them.
    insertTextBox: (v, a) => { v.insertTextBox(a.spec || {}); return v.lastDrawing; },
    updateDrawings: (v, a) => v.updateDrawings(a.changes || []),
    orderDrawings: (v, a) => v.orderDrawings(a.ids || [], a.how),
    groupDrawings: (v, a) => { v.groupDrawings(a.ids || [], { rects: a.rects || [], place: a.place || null }); return v.lastDrawing; },
    ungroupDrawing: (v, a) => v.ungroupDrawing(a.id, { place: a.place || null }),
    removeDrawing: (v, a) => v.removeDrawing(a.ids ?? a.id, { emptyParagraph: Boolean(a.inline) }),
    insertInk: (v, a) => { v.insertInk({ block: a.block, strokes: a.strokes || [] }); return v.lastDrawing; },
    // Insert → SmartArt: the layout's shapes, laid out by the window, as one group after the caret's paragraph; its id comes back.
    insertDiagram: (v, a) => { v.insertDiagram({ name: a.name, shapes: a.shapes || [] }); return v.lastDrawing; },
    insertFloatingShape: (v, a) => { v.insertFloatingShape({ block: a.block, preset: a.preset, x: a.x, y: a.y, width: a.width, height: a.height, colour: a.colour, widthPt: a.widthPt }); return v.lastDrawing; },
    // Layout → Hyphenation: None, Automatic and the Hyphenation Options.
    setHyphenation: (v, a) => v.setHyphenation(a.spec || {}),
    insertPageBreak: (v) => v.insertPageBreak(),
    // Insert → Drop Cap: the ribbon's spec, or null to take one off.
    setDropCap: (v, a) => v.setDropCap(a.spec ?? null),
    insertChart: (v, a) => v.insertChart(a),
    insertShape: (v, a) => v.insertShape(a),
    replaceAll: (v, a) => v.replaceAll(a.find, a.replace, { matchCase: a.matchCase, matchDiacritics: Boolean(a.matchDiacritics) }),
    pasteText: (v, a) => v.pasteText(a.text),
    // What another program copied, with its formatting: { html, text }.
    pasteHtml: (v, a) => pasteHtml(v, a),
    // A copy made in Documents, by its token; the words alone once it is no longer held.
    pasteOwn: (v, a) => pasteCopy(v, { copy: copyFor(a.token), text: a.text }),
    // Insert → Equation: the editor sends the linear form (or, from the
    // gallery and a paste, the OMML itself); it is built up here into the
    // OMML Word writes. A mistake in the linear form is a sentence, not a
    // crash — the editor shows it before OK is pressed.
    insertEquation: (v, a) => v.insertEquation({ xml: equationXml(a) }),
    replaceEquation: (v, a) => v.replaceEquation({ block: a.block, offset: a.offset, xml: equationXml(a) }),
    // A paste from within the suite that carries equations, as themselves; whole, while the copy is held.
    pasteRuns: (v, a) => pasteCopy(v, { copy: copyFor(a.token), instead: () => v.pasteRuns(a.lines) }),
    // Developer → Controls and Legacy Tools: a form field at the caret,
    // filled, given its properties; a picture control's picture.
    insertControl: (v, a) => v.insertControl({ kind: a.kind, props: a.props || {}, legacy: Boolean(a.legacy) }),
    setControlValue: (v, a) => v.setControlValue({ block: a.block, offset: a.offset, value: a.value }),
    setControlProps: (v, a) => v.setControlProps({ block: a.block, offset: a.offset, props: a.props || {} }),
    setControlPicture: (v, a) => v.setControlPicture({ block: a.block, offset: a.offset, picture: a.picture || {} }),
    // Insert → Quick Parts: the selection as a building block keeps it, and a block put in.
    buildingBlock: (v) => JSON.stringify(v.buildingBlock()),
    insertBuildingBlock: (v, a) => v.insertBuildingBlock(a.block),
    setPageSetup: (v, a) => v.setPageSetup(a.spec),
    // Design → Page Colour: a colour behind every page, kept as Word keeps it.
    setPageColour: (v, a) => v.setPageColour(a.colour ?? null),
    setPageBorders: (v, a) => v.setPageBorders(a.borders ?? null),
    setLineNumbers: (v, a) => v.setLineNumbers(a.spec ?? null),
    sortParagraphs: (v, a) => v.sortParagraphs({ descending: Boolean(a.descending) }),
    textToTable: (v, a) => v.textToTable({ separator: a.separator || 'tab' }),
    updateTableFormulas: (v) => v.updateTableFormulas(),
    drawTable: (v, a) => v.drawTable({ widthTwips: a.widthTwips, heightTwips: a.heightTwips }),
    // Table Layout: the operation by its kind (the action's own `op` names this one), on the caret's table.
    tableOp: (v, a) => v.tableOp(a.kind, a.arg ?? {}),
    // A border dragged on the page: the columns either side of it, or a row's height.
    setTableColumnWidths: (v, a) => v.setTableColumnWidths(a),
    setTableRowHeight: (v, a) => v.setTableRowHeight(a),
    // Signed as a tracked change is: the account at the keyboard (the screens
    // build's invented person), not left blank as 2.17.1 left it.
    addComment: (v, a) => v.addComment(a.text, { author: a.author || commentAuthor() }),
    deleteComments: (v, a) => v.deleteComments(Array.isArray(a.ids) ? a.ids : [a.ids]),
    // Insert → Bookmark: name a span of paragraphs, take the name off again,
    // or jump to it — the last one only moves the caret (see CLEAN_OPS).
    addBookmark: (v, a) => v.addBookmark(a.name),
    removeBookmark: (v, a) => v.removeBookmark(a.name),
    gotoBookmark: (v, a) => v.gotoBookmark(a.name),
    // Insert → Cross-reference: a REF field naming a bookmark. References →
    // Update Fields refreshes every one; the count it returns rides back as
    // `opResult` (see `apply`, below) so the ribbon can toast how many.
    insertCrossReference: (v, a) => v.insertCrossReference(a.name),
    updateFields: (v) => v.updateFields(),
    // References → Table of Contents: a real field built from the current
    // headings, not text. `pages`, when the window has them from its own
    // on-screen pagination, is a page number per heading in document order.
    insertTableOfContents: (v, a) => v.insertTableOfContents({ levels: a.levels, pages: a.pages }),
    updateTableOfContents: (v, a) => v.updateTableOfContents({ pages: a.pages }),
    removeTableOfContents: (v) => v.removeTableOfContents(),
    // References → Citations & Bibliography: a citation at the caret, the
    // document's list of sources as Manage Sources leaves it, the style, the
    // bibliography's building block, and Update Citations and Bibliography.
    insertCitation: (v, a) => v.insertCitation({ tags: a.tags, pages: a.pages || '', lcid: a.lcid || 1033 }),
    setSources: (v, a) => v.setSources({ sources: a.sources || [] }),
    setBibliographyStyle: (v, a) => v.setBibliographyStyle(a.style),
    insertBibliography: (v, a) => v.insertBibliography({ heading: a.heading === undefined ? 'Bibliography' : a.heading }),
    updateCitations: (v) => v.updateCitations(),
    // References → Index: an XE field after the selected words (or one in
    // every paragraph, Mark All), and the INDEX field built from them with
    // the pages the window laid each paragraph on.
    markIndexEntry: (v, a) => v.markIndexEntry(a),
    insertIndex: (v, a) => v.insertIndex({ columns: a.columns, rightAlign: a.rightAlign, leader: a.leader, runIn: a.runIn, lcid: a.lcid || 1033, pages: a.pages || null }),
    updateIndex: (v, a) => v.updateIndex({ pages: a.pages || null }),
    markCitation: (v, a) => v.markCitation({ long: a.long, short: a.short, category: a.category, all: Boolean(a.all), text: a.text ?? null }),
    insertTableOfAuthorities: (v, a) => v.insertTableOfAuthorities({ category: a.category ?? 'all', passim: a.passim !== false, keepFormatting: a.keepFormatting !== false, leader: a.leader || 'dot', pages: a.pages || null }),
    updateTablesOfAuthorities: (v, a) => v.updateTablesOfAuthorities({ pages: a.pages || null }),
    // References → Insert Table of Figures and Update Table, from the captions.
    insertTableOfFigures: (v, a) => v.insertTableOfFigures({ label: a.label || 'Figure', includeLabel: a.includeLabel !== false, pages: a.pages || null, pageNumbers: a.pageNumbers !== false, rightAlign: a.rightAlign !== false, leader: a.leader || 'dot' }),
    updateTablesOfFigures: (v, a) => v.updateTablesOfFigures({ pages: a.pages || null }),
    // Insert → Quick Parts → Field: PAGE, NUMPAGES, DATE, TIME, FILENAME,
    // AUTHOR or TITLE at the caret, its result worked out from what the
    // window knows (the caret's page, the count, the file's name).
    insertDocField: (v, a) => v.insertDocField(a),
    // F9 and printing: tables of figures, the index and the document fields,
    // from the window's own page layout.
    refreshReferences: (v, a) => v.refreshReferences(a),
    // Review → Track Changes: the author is whoever the window says, else
    // the account at the keyboard, the same rule a note's author follows.
    toggleTrackChanges: (v, a) => v.setTrackChanges(a.on, a.author || safeUserName() || 'Rutba Office user'),
    // Review → Restrict Editing: Start Enforcing Protection (and the
    // settings written unenforced), Stop Protection with its password, and
    // Exceptions → Everyone on the selected paragraphs.
    setProtection: (v, a) => v.setProtection({ edit: a.edit || 'readOnly', formatting: Boolean(a.formatting), enforced: a.enforced !== false, password: a.password || null }),
    stopProtection: (v, a) => v.stopProtection(a.password ?? ''),
    setPermission: (v, a) => v.setPermission(a.on !== false),
    acceptChanges: (v, a) => v.acceptChanges({ all: a.all }),
    rejectChanges: (v, a) => v.rejectChanges({ all: a.all }),
    // Review → Next and Previous: the change selected, so This Change acts on it.
    nextChange: (v, a) => v.nextChange(a.direction ?? 1),
    // Insert → Captions → Insert Caption: a label, a live SEQ number and the
    // caller's own words, as a new paragraph after the caret's.
    insertCaption: (v, a) => v.insertCaption({ label: a.label, text: a.text ?? '' }),
    insertNote: (v, a) => v.insertNote(a.kind ?? 'footnote', a.text),
    setNoteText: (v, a) => v.setNoteText(a.kind ?? 'footnote', a.id, a.text),
    tabCell: (v, a) => v.tabCell({ back: a.back }),
    // Headers and footers. A report without a page number is a draft, and the
    // engine has been able to write one since bands existed.
    setBand: (v, a) => v.setBand(a.band, a.lines ?? [a.text ?? '']),
    setWatermark: (v, a) => v.setWatermark(a.text ?? null, { colour: a.colour ?? 'silver', rotation: a.rotation ?? 315 }),
    // Design → Watermark → Picture: its size read from the picture itself, fitted inside the margins by the engine.
    setPictureWatermark: (v, a) => {
      const bytes = Buffer.from(a.data);
      const probed = probeImage(bytes);
      return v.setPictureWatermark(bytes, { contentType: ({ png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' })[probed?.format] || a.contentType || 'image/png', widthPx: probed?.width || 400, heightPx: probed?.height || 300, washout: a.washout !== false, name: a.name || 'Watermark' });
    },
    // Mailings. Start Mail Merge names the kind of main document (null is
    // Normal Word Document); the recipient list itself arrives through
    // `mailMerge` below, which reads files; these change what the window shows.
    startMailMerge: (v, a) => v.startMailMerge(a.type ?? null),
    setMergeRecipients: (v, a) => v.setMergeRecipients({ excluded: a.excluded, sort: a.sort }),
    setMergeMapping: (v, a) => v.setMergeMapping(a.overrides || {}),
    setMergeEmail: (v, a) => v.setMergeEmail({ toField: a.toField, subject: a.subject }),
    mergePreview: (v, a) => v.setMergePreview({ on: a.on, record: a.record }),
    // Find Recipient: the record's number in the list, or 0 — as `opResult`.
    findRecipient: (v, a) => v.findMergeRecipient(a.text, { field: a.field || null }),
    insertMergeField: (v, a) => v.insertMergeField(a.name),
    insertAddressBlock: (v, a) => v.insertAddressBlock(a.spec || {}),
    insertGreetingLine: (v, a) => v.insertGreetingLine(a.spec || {}),
    insertMergeRule: (v, a) => v.insertMergeRule(a.kind, a.spec || {}),
    // Nothing changes: the window asks for the merge it holds to be sent again.
    mergeRefresh: () => true,
    // Envelopes: one in front of the letter (Add to Document), or the whole
    // document one envelope (Start Mail Merge → Envelopes).
    addEnvelope: (v, a) => v.addEnvelope(a.spec || {}),
    setEnvelopeDocument: (v, a) => v.setEnvelopeDocument(a.spec || {}),
    // Labels: the document a sheet of labels; Update Labels answers how many it filled.
    setLabelSheet: (v, a) => v.setLabelSheet(a.spec || {}),
    updateLabels: (v) => v.updateLabels(),
  };

  const DECK_OPS = {
    setText: (d, a) => d.setText(a.slide, a.shape, a.paragraphs),
    setGeometry: (d, a) => d.setGeometry(a.slide, a.shape, a),
    applyDesignIdea: (d, a) => d.applyDesignIdea(a.slide, a.idea),
    // Edit Points: the box fitted to the path first, then the path in it.
    setShapePath: (d, a) => {
      if (a.geometry) d.setGeometry(a.slide, a.shape, a.geometry);
      return d.setShapePath(a.slide, a.shape, a);
    },
    removeShape: (d, a) => d.removeShape(a.slide, a.shape),
    // Draw → Pen, Pencil, Highlighter: strokes as ink shapes; the last one's id answers.
    addInk: (d, a) => d.addInk(a.slide, a.strokes || []).pop() ?? null,
    removeShapes: (d, a) => { for (const id of a.shapes || []) d.removeShape(a.slide, id); },
    // A shape copied with shapeClip, put on a slide with a fresh id and its relationships.
    pasteShape: (d, a) => d.pasteShape(a.slide, a.clip, a.geometry || null),
    addTextBox: (d, a) => d.addTextBox(a.slide, a),
    duplicateSlide: (d, a) => d.duplicateSlide(a.slide),
    removeSlide: (d, a) => d.removeSlide(a.slide),
    moveSlide: (d, a) => d.moveSlide(a.from, a.to),
    // A deck could only grow by duplicating a slide it already had, which meant
    // a new presentation could never gain a second one.
    insertSlide: (d, a) => d.insertSlide(a.after ?? a.slide ?? d.slideCount - 1, a),
    setNotes: (d, a) => d.setNotes(a.slide, a.text ?? ''),
    // A picture on a slide, sized from its own header when the caller gives
    // no size: it keeps its aspect, fits within the slide, and sits in the
    // middle of it. The engine does not decode pictures; this reads the size
    // out of the first bytes the way the photo viewer does.
    addPicture: (d, a) => d.addPicture(a.slide, picturePlacement(d, a)),
    // Insert → Cameo, and Camera Format → Camera Shape.
    addCameo: (d, a) => d.addCameo(a.slide, { shape: a.shape || 'rect' }),
    // Shape Format → Text Effects → Transform: the words along a preset's path, or straight again.
    setTextWarp: (d, a) => d.setTextWarp(a.slide, a.shape, a.preset ?? null),
    // Record with the camera: each slide's recording put in its cameo's place; Reset to Cameo; the slides that have one.
    addCameoRecording: (d, a) => d.addCameoRecording(a.slide, { data: Buffer.from(a.data instanceof Uint8Array ? a.data : String(a.data ?? ''), a.data instanceof Uint8Array ? undefined : 'base64'), contentType: a.contentType || 'video/webm', poster: a.poster instanceof Uint8Array ? Buffer.from(a.poster) : Buffer.from(String(a.poster ?? ''), 'base64') }),
    resetCameo: (d, a) => d.resetCameo(a.slide),
    cameoSlides: (d) => JSON.stringify(d.cameoSlides()),
    setCameoShape: (d, a) => d.setCameoShape(a.slide, a.shape, a.preset),
    // Insert → 3D Models: the model and the picture the window drew of it, placed as a picture is.
    addModel3d: (d, a) => {
      const placed = picturePlacement(d, { ...a, data: a.png });
      const model = Buffer.isBuffer(a.model) ? a.model : a.model instanceof Uint8Array ? Buffer.from(a.model) : Buffer.from(String(a.model ?? ''), 'base64');
      return d.addModel3d(a.slide, { model, png: placed.data, view: a.view || {}, name: a.name || '3D Model', x: placed.x, y: placed.y, w: placed.w, h: placed.h }).id;
    },
    // The model's .glb, for the window to draw it again at another view.
    model3dSource: (d, a) => { const src = d.model3dSource(a.slide, a.shape); return JSON.stringify({ data: Buffer.from(src.data).toString('base64'), view: src.view }); },
    pictureSource: (d, a) => { const src = d.pictureSource(a.slide, a.shape); return JSON.stringify({ data: Buffer.from(src.data).toString('base64'), contentType: src.contentType, name: src.name }); },
    replacePicture: (d, a) => d.replacePicture(a.slide, a.shape, { data: a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64'), contentType: a.contentType || 'image/png', aspect: a.aspect ?? null, alt: a.alt ?? null }),
    // 3D Model Views, a turn, Reset: the picture drawn again at the new view.
    setModel3dView: (d, a) => d.setModel3dView(a.slide, a.shape, { png: a.png instanceof Uint8Array ? Buffer.from(a.png) : Buffer.from(String(a.png ?? ''), 'base64'), view: a.view || {} }),
    setTransitionSound: (d, a) => d.setTransitionSound(a.slide, a.sound == null ? null : { ...a.sound, data: a.sound.data ? (Buffer.isBuffer(a.sound.data) ? a.sound.data : Buffer.from(a.sound.data)) : undefined }),
    // Record: a slide's narration (its WAV and length), and taking narration or timings off.
    addNarration: (d, a) => d.addNarration(a.slide, { data: Buffer.from(a.data), contentType: a.contentType || 'audio/wav', durationMs: Number(a.durationMs) || 0, poster: { data: Buffer.from(a.poster), contentType: 'image/png' } }),
    // Clear Narration on one slide or several (`slides`): answers how many narrations went, so the window says so only when there were any.
    clearNarration: (d, a) => (Array.isArray(a.slides) ? a.slides.reduce((n, i) => n + d.clearNarration(Number(i)), 0) : d.clearNarration(a.slide)),
    // Insert → Object: a document from this computer, or a new blank one, embedded with its icon.
    addObject: (d, a) => d.addObject(a.slide, { data: a.data ? Buffer.from(a.data) : (a.ext === 'xlsx' ? TEMPLATES.sheet() : a.ext === 'pptx' ? TEMPLATES.deck() : TEMPLATES.doc()), ext: a.ext, name: a.name, icon: Buffer.from(a.icon), x: a.x, y: a.y, w: a.w, h: a.h }),
    addMedia: (d, a) => {
      const bytes = (v) => (Buffer.isBuffer(v) ? v : v instanceof Uint8Array ? Buffer.from(v) : Buffer.from(String(v ?? ''), 'base64'));
      // A screen recording comes as the scratch file it was written to, read
      // here and let go, rather than the whole of it in one message.
      const scratch = a.path != null ? String(a.path) : null;
      if (scratch != null && !/[\\/]rutba-office-[^\\/]+[\\/]scratch\.[a-z0-9]+$/i.test(scratch)) throw new Error('Only a scratch file of this suite is taken as a recording.');
      try {
        return d.addMedia(a.slide, { kind: a.kind, data: scratch != null ? fs.readFileSync(scratch) : bytes(a.data), contentType: a.contentType, poster: { data: bytes(a.poster), contentType: 'image/png' }, name: a.name, x: a.x, y: a.y, w: a.w, h: a.h }).id;
      } finally {
        // The file, then its folder if nothing else is in it.
        if (scratch != null) { fs.rmSync(scratch, { force: true }); try { fs.rmdirSync(path.dirname(scratch)); } catch { /* not empty, or gone */ } }
      }
    },
    // A preset shape in the theme's colours; the ribbon picks the preset.
    addShape: (d, a) => d.addShape(a.slide, a),
    // Insert → SmartArt: the layout's shapes, laid out by the window, as one group; its id comes back.
    addDiagram: (d, a) => d.addDiagram(a.slide, { name: a.name, shapes: a.shapes || [] }),
    // The Layers pane's verbs: the drawing order, a shape hidden or shown, a name.
    reorderShape: (d, a) => d.reorderShape(a.slide, a.shape, a.to),
    // Home → Arrange: align/distribute the selected shapes, rotate or flip
    // them, and Group/Ungroup. `ids` names top-level shapes (a group counts
    // as one); align and distribute default to the selection's own bounds
    // for two or more shapes, and to the slide for one — `to: 'slide'`
    // forces every shape to the slide's own edges instead.
    alignShapes: (d, a) => d.alignShapes(a.slide, a.ids, a.edge, { to: a.to }),
    distributeShapes: (d, a) => d.distributeShapes(a.slide, a.ids, a.axis, { to: a.to }),
    rotateShapes: (d, a) => d.rotateShapes(a.slide, a.ids, a.delta),
    flipShapes: (d, a) => d.flipShapes(a.slide, a.ids, a.axis),
    groupShapes: (d, a) => d.groupShapes(a.slide, a.ids),
    // The members' own ids, comma-joined: only a primitive rides back as
    // `opResult` (see `apply`, below), and the ribbon selects them all again
    // once the group is gone, the way PowerPoint leaves them selected.
    ungroupShape: (d, a) => d.ungroupShape(a.slide, a.shape).join(','),
    setShapeHidden: (d, a) => d.setShapeHidden(a.slide, a.shape, Boolean(a.hidden)),
    // Transitions: this slide's transition set, changed (only what `spec`
    // names) or taken off (`spec` null); and Apply To All, which answers
    // how many other slides changed.
    setTransition: (d, a) => d.setTransition(a.slide, a.spec ?? null),
    applyTransitionToAll: (d, a) => d.applyTransitionToAll(a.slide),
    // Animations: an effect added to a shape (answering its place in the
    // sequence), one changed, taken out or moved (answering where it went),
    // and every effect on a shape taken out — the gallery's None.
    addAnimation: (d, a) => d.addAnimation(a.slide, a.shape, a.spec || {}, a.at ?? null),
    setAnimation: (d, a) => d.setAnimation(a.slide, a.index, a.patch || {}),
    // Review → Show Changes: the deck's fingerprint, kept on this computer to compare with next time.
    deckFingerprint: (d) => JSON.stringify(deckFingerprint(d)),
    // Effect Options → Sequence: as one object, all at once, or by paragraph.
    setAnimationSequence: (d, a) => d.setAnimationSequence(a.slide, a.index, a.how),
    removeAnimation: (d, a) => d.removeAnimation(a.slide, a.index),
    moveAnimation: (d, a) => d.moveAnimation(a.slide, a.index, a.to),
    removeShapeAnimations: (d, a) => d.removeShapeAnimations(a.slide, a.shape),
    // Slide Show → Hide Slide: this slide left out of the show.
    setSlideHidden: (d, a) => d.setSlideHidden(a.slide, Boolean(a.hidden)),
    // Design → Slide Size: the slides' size, everything on them scaled to Ensure Fit or Maximize.
    setSlideSize: (d, a) => d.setSlideSize(a.cx, a.cy, { fit: a.fit === 'maximize' ? 'maximize' : 'ensure' }),
    renameShape: (d, a) => d.renameShape(a.slide, a.shape, a.name),
    // The Designs pane: this slide on another of the deck's layouts.
    applyLayout: (d, a) => d.applyLayout(a.slide, a.layout),
    // Home → Reset: the placeholders back where the layout puts them.
    resetSlide: (d, a) => d.resetSlide(a.slide),
    // A text body's anchor, direction and columns, on a:bodyPr.
    setBodyProps: (d, a) => d.setBodyProps(a.slide, a.shape, { anchor: a.anchor, vert: a.vert, columns: a.columns }),
    // The Format pane: a shape's fill and outline.
    setShapeStyle: (d, a) => d.setShapeStyle(a.slide, a.shape, { fill: a.fill ?? null, line: a.line ?? null, effects: a.effects ?? null }),
    // `patch`, one of bevel, depth, its colour and the camera, keeps the
    // others as the deck has them now, not as the window last saw them: a
    // second change sent before the first came back no longer undoes it.
    setShape3d: (d, a) => {
      if (!a.patch) return d.setShape3d(a.slide, a.shape, a.spec || {});
      const now = d.slide(a.slide).shapes.find((s) => String(s.id) === String(a.shape))?.shape3d || {};
      return d.setShape3d(a.slide, a.shape, { bevel: now.bevel ?? null, depth: now.depth ?? 0, depthColor: now.depthColor ?? null, camera: now.camera ?? 'orthographicFront', ...a.patch });
    },
    // Home → Clear all formatting: the selected shape's words keep only their links.
    clearTextFormat: (d, a) => d.clearTextFormat(a.slide, a.shape),
    // Insert → Link: an address on the selected shape's words, or none.
    setLink: (d, a) => d.setLink(a.slide, a.shape, a.url ?? null),
    setAction: (d, a) => d.setAction(a.slide, a.shape, a.action ?? null),
    // Home → Editing: the words replaced across every slide.
    replaceText: (d, a) => d.replaceText(a.find, a.replace, { matchCase: Boolean(a.matchCase), matchDiacritics: Boolean(a.matchDiacritics) }),
    // The find pane's Next/Previous and Replace: one hit, exactly as
    // `deckFind` (below) gave it, rewritten in place; and its Replace All,
    // counted precisely rather than the shape-by-shape count `replaceText` gives.
    replaceHit: (d, a) => d.replace(a.hit, a.replacement),
    replaceAllHits: (d, a) => d.replaceAll(a.find, a.replace, { matchCase: Boolean(a.matchCase), matchDiacritics: Boolean(a.matchDiacritics) }),
    // Home → Section: a section before this slide, its name, one taken away, or all of them.
    addSection: (d, a) => d.addSection(a.slide, a.name ?? 'Untitled Section'),
    renameSection: (d, a) => d.renameSection(a.section, a.name),
    removeSection: (d, a) => d.removeSection(a.section),
    removeAllSections: (d) => d.removeAllSections(),
    // Insert → Header & Footer: this slide, or every slide.
    setFooter: (d, a) => {
      const slides = a.all ? Array.from({ length: d.slideCount }, (_, i) => i) : [a.slide];
      for (const s of slides) d.setFooter(s, { footer: a.footer, slideNumber: a.slideNumber, date: a.date });
      return true;
    },
    // Design → Background Styles: this slide's own background, or every slide's.
    setBackground: (d, a) => {
      const slides = a.all ? Array.from({ length: d.slideCount }, (_, i) => i) : [a.slide];
      for (const s of slides) d.setBackground(s, a.spec ?? null);
      return true;
    },
    // Insert → Table: a grid of cells, PowerPoint's own default style.
    addTable: (d, a) => d.addTable(a.slide, a),
    // A cell's words rewritten in place, its runs kept the way a text box's are.
    setTableCell: (d, a) => d.setTableCell(a.slide, a.shape, a.row, a.col, a.paragraphs),
    // Right-click a cell: a row or column added or taken away.
    insertTableRow: (d, a) => d.insertTableRow(a.slide, a.shape, a.at),
    removeTableRow: (d, a) => d.removeTableRow(a.slide, a.shape, a.at),
    insertTableColumn: (d, a) => d.insertTableColumn(a.slide, a.shape, a.at),
    setTableLook: (d, a) => d.setTableLook(a.slide, a.shape, a.flags || {}),
    setTableCellFill: (d, a) => d.setTableCellFill(a.slide, a.shape, a.cells ?? null, a.fill ?? null),
    removeTableColumn: (d, a) => d.removeTableColumn(a.slide, a.shape, a.at),
    // Insert → Chart: a chart part written with the writer Documents and Worksheets
    // already use, framed the way PowerPoint frames one.
    addChart: (d, a) => d.addChart(a.slide, a),
    // The chart data dialog's Apply: the part rewritten from new values; the frame is untouched.
    setChartData: (d, a) => d.setChartData(a.slide, a.shape, a),
    // Design → Themes, Variants, Colours, Fonts and Effects: the theme part
    // every master points at, rewritten; no slide is touched.
    applyTheme: (d, a) => d.applyTheme(a.theme, { variant: Number(a.variant) || 0 }),
    applyVariant: (d, a) => d.applyVariant(Number(a.variant) || 0, a.slide ?? 0),
    setThemeColors: (d, a) => d.setThemeColors(a.palette ?? a.colors, a.name ?? null),
    setThemeFonts: (d, a) => d.setThemeFonts(a.pair ?? { major: a.major, minor: a.minor }, a.name ?? null),
    setThemeEffects: (d, a) => d.setThemeEffects(a.effects),
    // Slide Master view: layouts added, renamed and deleted; the title and
    // footers a layout (or the master) offers; background graphics hidden;
    // Preserve; a placeholder inserted; and the text styles a master's
    // title and body placeholders give every slide.
    insertLayout: (d, a) => d.insertLayout(a.master || null, { name: a.name || 'Custom Layout' }),
    ensureMaster: (d, a) => d.ensureMaster(a.kind),
    setMasterPlaceholder: (d, a) => d.setMasterPlaceholder(a.part, a.type, Boolean(a.on)),
    setNotesOrientation: (d, a) => d.setNotesOrientation(Boolean(a.portrait)),
    insertMaster: (d, a) => d.insertMaster(a.from || null, { name: a.name || 'Custom Design' }),
    renamePart: (d, a) => d.renamePart(a.part, a.name),
    removeLayout: (d, a) => d.removeLayout(a.part),
    setMasterPlaceholders: (d, a) => d.setMasterPlaceholders(a.part, { title: a.title, footers: a.footers }),
    setHideBackgroundGraphics: (d, a) => d.setHideBackgroundGraphics(a.part ?? a.slide, Boolean(a.hide)),
    setMasterPreserve: (d, a) => d.setMasterPreserve(a.part, Boolean(a.on)),
    insertPlaceholder: (d, a) => d.insertPlaceholder(a.part, a.kind || 'content', a.geometry || null),
    setTextStyle: (d, a) => d.setTextStyle(a.slide, a.shape, a.props || {}),
    // Review → Comments: a thread on a slide or one of its shapes, by whoever
    // the window says or else the account at the keyboard (the rule a note's
    // and a tracked change's author follow); a reply; Resolve; Delete.
    setShowSettings: (d, a) => { d.setShowSettings(a.settings || {}); },
    // File → Print's choices, kept in the deck as PowerPoint keeps them.
    setPrintSettings: (d, a) => { d.setPrintSettings(a.settings || {}); },
    setCustomShows: (d, a) => { d.setCustomShows(a.shows || []); },
    addComment: (d, a) => d.addComment(a.slide, { text: a.text, author: a.author || safeUserName() || 'Rutba Office user', shape: a.shape ?? null, x: a.x ?? null, y: a.y ?? null }),
    replyComment: (d, a) => d.replyComment(a.slide, a.id, { text: a.text, author: a.author || safeUserName() || 'Rutba Office user' }),
    resolveComment: (d, a) => d.resolveComment(a.slide, a.id, a.resolved !== false),
    // Review → Comments: a comment's or a reply's words edited, as PowerPoint 365's Edit comment.
    editComment: (d, a) => d.editComment(a.slide, a.id, { text: a.text, reply: a.reply || null }),
    removeComment: (d, a) => d.removeComment(a.slide, a.id, { reply: a.reply ?? null }),
    removeAllComments: (d, a) => d.removeAllComments(a.all ? null : a.slide),

  };

  function picturePlacement(deck, a) {
    const data = Buffer.isBuffer(a.data) ? a.data : a.data instanceof Uint8Array ? Buffer.from(a.data) : Buffer.from(String(a.data ?? ''), 'base64');
    if (a.w > 0 && a.h > 0) return { ...a, data };
    const probe = safely(() => probeImage(data)) || null;
    const iw = probe?.width > 0 ? probe.width : 4;
    const ih = probe?.height > 0 ? probe.height : 3;
    // Never larger than six tenths of the slide; a small picture is drawn at
    // its own size unless that would be a speck, in which case it gets a
    // hand's width and the user resizes from there.
    const scale = Math.min((deck.size.width * 0.6) / iw, (deck.size.height * 0.6) / ih, Math.max(1, 240 / Math.max(iw, ih)));
    const w = Math.max(1, Math.round(iw * scale));
    const h = Math.max(1, Math.round(ih * scale));
    return {
      ...a,
      data,
      w,
      h,
      x: a.x ?? Math.round((deck.size.width - w) / 2),
      y: a.y ?? Math.round((deck.size.height - h) / 2),
    };
  }


  /* ── Restrict Editing, enforced ────────────────────────────────────────
   *
   * A document protected by Review → Restrict Editing refuses here what the
   * protection refuses, whichever way the operation came — a keystroke, a
   * paste, a ribbon button — with Word's own sentence. The window refuses
   * the obvious ones first so a person is not left typing into nothing;
   * this is the rule itself.
   */
  const PROTECTION_OPS = new Set(['setProtection', 'stopProtection', 'setPermission']);
  /** Operations that change the words at the selection. */
  const TEXT_OPS = new Set(['insertText', 'deleteBackward', 'deleteForward', 'deleteSelection', 'splitParagraph', 'pasteText', 'pasteHtml', 'pasteOwn', 'pasteRuns', 'insertBuildingBlock', 'tabCell', 'insertEquation', 'replaceEquation', 'insertImage', 'removeImage', 'setImageLayout', 'setImageSize', 'insertPageBreak', 'insertMergeField', 'insertNote', 'setNoteText', 'insertTable', 'insertChart', 'insertShape', 'insertCaption', 'insertCrossReference', 'tableOp', 'setTableColumnWidths', 'setTableRowHeight', 'textToTable', 'updateTableFormulas', 'drawTable']);
  /** Operations that fill in a form field: all that Filling in forms allows. */
  const FORM_OPS = new Set(['setControlValue', 'setControlPicture']);
  /** Operations that format the selection directly. */
  const FORMAT_OPS = new Set(['toggleFormat', 'setRunFormat', 'clearFormat', 'setParagraphFormat', 'setLink', 'setDropCap']);

  function guardProtection(view, op) {
    if (CLEAN_OPS.has(op.op) || PROTECTION_OPS.has(op.op) || typeof view.protection !== 'function') return;
    const p = view.protection();
    if (!p?.enforced) return;
    const { from, to } = view.selection;
    const region = p.regions.find((r) => from.block >= r.from && to.block <= r.to);
    // Backspace at a region's very start, or Delete at its very end, would
    // join a locked paragraph to it: outside the region, so refused.
    const collapsed = from.block === to.block && from.offset === to.offset;
    const edgeOut =
      region && collapsed &&
      ((op.op === 'deleteBackward' && from.block === region.from && from.offset === 0) ||
        (op.op === 'deleteForward' && to.block === region.to && to.offset >= (view.block?.(to.block)?.text?.length ?? Infinity)));
    const inRegion = Boolean(region) && !edgeOut;
    const editsText = TEXT_OPS.has(op.op) || FORM_OPS.has(op.op) || op.op === 'insertControl' || op.op === 'setControlProps';
    const formats = FORMAT_OPS.has(op.op);
    // Formatting limited to styles: a style may be applied, nothing direct.
    const styleOnly = op.op === 'setParagraphFormat' && Object.keys(op.delta || {}).every((k) => k === 'style');
    if (p.formatting && formats && !styleOnly) {
      throw new Error('This document is protected: formatting is limited to styles.');
    }
    switch (p.edit) {
      case 'none':
        return;
      case 'trackedChanges':
        if (op.op === 'toggleTrackChanges' && !op.on) throw new Error('Track Changes stays on: the document is protected for tracked changes.');
        if (op.op === 'acceptChanges' || op.op === 'rejectChanges') throw new Error('Changes cannot be accepted or rejected while the document is protected for tracked changes.');
        return;
      case 'comments':
        if (op.op === 'addComment') return;
        if (inRegion && (editsText || formats)) return;
        throw new Error('This document is protected: only comments can be added here.');
      case 'forms':
        if (FORM_OPS.has(op.op)) return;
        throw new Error('This document is protected for filling in forms: only its form fields can be changed.');
      default:
        if (inRegion && (editsText || formats || op.op === 'addComment')) return;
        throw new Error('This modification is not allowed because the selection is locked.');
    }
  }

  const OPS = { sheet: { ...SHEET_OPS, ...proof.ops.sheet }, doc: { ...DOC_OPS, ...proof.ops.doc }, deck: { ...DECK_OPS, ...proof.ops.deck } };

  // Operations that only move the cursor or the viewport do not make a file
  // dirty; a document that says "unsaved changes" because somebody scrolled is
  // a document nobody trusts.
  /** Operations that move the selection and change nothing else. */
  const NAV_OPS = new Set(['select', 'selectRow', 'selectColumn', 'move', 'tab', 'enter', 'selectAll']);
  const CLEAN_OPS = new Set(['unstatedPaper', 'select', 'selectRow', 'selectColumn', 'move', 'tab', 'enter', 'findNext', 'gotoName', 'goToRef', 'scrollTo', 'viewport', 'beginEdit', 'cancelEdit', 'setSelection', 'moveCaret', 'selectAll', 'findStep', 'findList', 'copy', 'cut', 'buildingBlock', 'formatBrush', 'formatBrushOff', 'sheet', 'gotoBookmark', 'nextChange', 'errorCheck', 'watchOpen', 'watchAdd', 'watchRemove', 'listFields', 'calculate', 'commentsOpen', 'stepComment', 'scrollSplit', 'mergePreview', 'findRecipient', 'setMergeMapping', 'mergeRefresh', 'unlockRange', 'consolidateInfo', 'forecastInfo', 'forecastPreview', 'slicerSources', 'cameoSlides', 'model3dSource', 'pictureSource', 'deckFingerprint', 'previewQuery', 'querySourceHere', 'queryInfo', 'querySources', 'scriptSnapshot', 'filterPanel', 'sortPlan']);


  /* ── passwords, hashed off this thread ────────────────────────────────── */

  /**
   * The hashes a list of operations will ask for, as `[{ spec, fresh }]`:
   * a new password's (`fresh`, its salt chosen now) or the hash a typed
   * password is checked against, found by running the engine's own check
   * (which only reads) with every hash it asks for listed instead of spun.
   * Empty for an operation with no password, or one that would do nothing.
   */
  function passwordWork(session, ops) {
    const out = [];
    const v = session.engine;
    const fresh = (password, word = false) => out.push({ spec: newPasswordSpec(password, { word }), fresh: true });
    const checked = (check) => {
      for (const spec of collectPasswordHashes(check)) out.push({ spec, fresh: false });
    };
    for (const op of ops || []) {
      try {
        if (session.kind === 'sheet') {
          const pw = op.password || '';
          if (op.op === 'protect' && pw && !v.protection().sheet) fresh(pw);
          else if (op.op === 'protectWorkbook' && pw && !v.workbookProtection().structure) fresh(pw);
          else if (op.op === 'setEditRange' && typeof op.password === 'string' && pw) fresh(pw);
          else if (op.op === 'unprotect' && v.protection().sheet) checked(() => v.workbook.checkSheetPassword(v.activeSheet, pw));
          else if (op.op === 'unprotectWorkbook') checked(() => v.workbook.checkWorkbookPassword(pw));
          else if (op.op === 'unlockRange') checked(() => v.workbook.checkRangePassword(v.activeSheet, op.title, pw));
        } else if (session.kind === 'doc') {
          if (op.op === 'setProtection' && op.enforced !== false && op.password) fresh(String(op.password), true);
          else if (op.op === 'stopProtection' && v.protection?.()?.enforced) checked(() => v.doc.checkProtectionPassword(op.password ?? ''));
        }
      } catch {
        /* the operation says what is wrong when it runs */
      }
    }
    return out;
  }

  /**
   * Every hash `passwordWork` lists, spun on the password threads and
   * handed to the engine, with a new password's salt, so the
   * operation finds it waiting. One that fails is left for the operation
   * to work out itself, as it always could.
   */
  async function preparePasswords(session, ops) {
    await Promise.all(
      passwordWork(session, ops).map(({ spec, fresh }) =>
        passwordHost()
          .hash(spec)
          .then((value) => {
            rememberPasswordHash(spec, value);
            if (fresh) offerPasswordSalt(spec);
          })
          .catch(() => {}),
      ),
    );
  }

  function applyNow({ id, ops, width, slide, master = null, delta = true }) {
    const session = get(id);
    if ((session.kind === 'sheet' || session.kind === 'deck') && ops?.length === 1 && ops[0].op === 'holdEntry') {
      holdEntry(session, ops[0]);
      return { id };
    }
    const table = OPS[session.kind];
    // A selection move on a sheet that scrolls nothing is answered with
    // the selection and the active cell's fields, not a frame (below).
    const view = session.kind === 'sheet' ? session.engine : null;
    const before = view ? { x: view.scrollX, y: view.scrollY, sheet: view.activeSheet, editing: Boolean(view.editing) } : null;
    let touched = false;
    // The last op's own return value, e.g. Update Fields' count of fields
    // changed; most ops answer `this` (the engine, for chaining) or
    // nothing, neither of which crosses IPC; only a plain primitive rides
    // along, so a caller after a specific number or string gets it and
    // everything else stays silent rather than failing the whole call.
    let opResult;
    // A deck keeps its own undo: the package as it stood before this
    // call, kept once the call has changed something: one step per
    // apply, however many ops it carried.
    const snap = session.kind === 'deck' && typeof session.engine.snapshot === 'function' && (ops || []).some((op) => !CLEAN_OPS.has(op.op)) ? session.engine.snapshot() : null;
    try {
      for (const op of ops || []) {
        const fn = table[op.op];
        if (!fn) throw new Error(`${session.kind} documents have no operation "${op.op}"`);
        if (session.kind === 'doc') guardProtection(session.engine, op);
        const result = fn(session.engine, op);
        if (['number', 'string', 'boolean'].includes(typeof result)) opResult = result;
        if (!CLEAN_OPS.has(op.op)) touched = true;
      }
    } finally {
      if (snap && touched) session.engine.pushUndo(snap);
    }
    if (touched) {
      session.dirty = true;
      session.version++;
    }
    if (session.entry && !session.openEntry) letEntryGo(session);
    if (
      before &&
      (ops || []).length &&
      ops.every((op) => NAV_OPS.has(op.op)) &&
      view.scrollX === before.x &&
      view.scrollY === before.y &&
      view.activeSheet === before.sheet &&
      !view.editing &&
      !before.editing
    ) {
      return { ...session.meta(), patch: view.selectionFrame() };
    }
    // A document answers with the difference; the other kinds are already
    // small: a sheet sends only the viewport, a deck one slide.
    if (session.kind === 'doc' && delta) return { ...session.meta(), ...docDelta(session), opResult };
    return { ...session.meta(), model: modelOf(session, { width, slide, master }), opResult };
  }

  /** One window Save (`saveAsync`), in its turn: the bytes taken now, compressed off the main thread, then written. */
  /**
   * The format a file of this name is written in. A text, comma or tab file
   * opened by what is in it keeps the ending it has (.log, .yml, .conf, .tab,
   * or none), and is written back as what it is (B215): only where the words
   * nobody touched come back exactly as they were, since a program reads
   * them. Otherwise the ending is the format, and `exportTo` refuses the ones
   * it does not know, with the file untouched.
   */
  function formatFor(session, target) {
    const ext = path.extname(String(target || '')).slice(1).toLowerCase();
    const own = session.ownEnding;
    if (!own || own.ext !== ext) return ext;
    if (own.format === 'txt') {
      const plain = session.plain;
      if (plain.same === undefined) plain.same = plain.lossless && plainWords(plain, wordsOf(plainDocx(plain.text), session.name)) === plain.text;
      return plain.same ? own.format : ext;
    }
    // .tab says what it is: its quotes may be written the plainer way, as a .tsv's are.
    return (ext === 'tab' ? session.delimited?.lossless : session.delimited?.same) ? own.format : ext;
  }

  /**
   * Save, or Save As, to a format the engine does not write as its own: an
   * export. Saved as one of the other formats its kind writes (a .rtf, .odt,
   * .txt, .md, .html, .csv, .tsv, .ods or .odp), the document becomes that
   * file, as in Office: the window takes its name, the unsaved mark goes, and
   * the next Save writes it again, never the file it was before (B91 for
   * workbooks, B205 for documents and presentations). A PDF stays an export.
   */
  function savedAsOther(session, to, asked, version = session.version, { delimited, ...done } = exportTo(session, to, asked)) {
    const format = formatName(asked);
    if (format === 'pdf' || !EXPORTS[session.kind]?.includes(format)) return { ...done, path: to, ...saidPlain(session, to, format, { copy: true }) };
    session.path = to;
    if (session.version === version) session.dirty = false;
    becomes(session, format, delimited);
    forgetRecovery(session);
    return { ...session.meta(), ...done, path: to, ...saidPlain(session, to, format) };
  }

  /**
   * What a save adds to its answer when the file it wrote holds no password and
   * the document has one: the format, for the window to say so. Once for each
   * file; a copy (a PDF) is a new file each time.
   */
  function saidPlain(session, to, format, { copy = false } = {}) {
    if (!session.password || (!copy && session.toldPlain === to)) return {};
    if (!copy) session.toldPlain = to;
    return { noPassword: formatName(format).toUpperCase() };
  }

  /**
   * The open document is now a file in a format that is not Office's own, with
   * the converted state that opening that file would give it. A Markdown file's
   * front matter, links and footnotes have no place in a document: they are
   * kept on the session for the next .md written.
   */
  function becomes(session, asked, delimited = null) {
    const format = formatName(asked);
    if (session.converted?.markdown) session.markdown = session.converted.markdown;
    session.source = format;
    session.converted = {
      from: format,
      writesBack: true,
      ...(delimited ? { delimiter: delimited.delimiter } : {}),
      ...(format === 'md' && session.markdown ? { markdown: session.markdown } : {}),
    };
    if (delimited) session.delimited = delimited;
  }

  /** Saved in one of Office's own formats: no longer a converted file. */
  function ownFormat(session, ext) {
    session.toldPlain = null;
    if (!session.converted) return;
    if (session.converted.markdown) session.markdown = session.converted.markdown;
    session.source = ext.replace('.', '');
    session.converted = null;
  }

  async function saveAsyncNow(session, { path: target, conformance = null }) {
    if (conformance) session.conformance = conformance;
    let to = target || session.path;
    if (!to) throw new Error('This document has never been saved, so it needs a name.');
    staysInLocker(session, to, { beside: true });
    const ext = path.extname(to).toLowerCase();
    const native = { sheet: ['.xlsx', '.xlsm', '.xltx'], doc: ['.docx', '.docm', '.dotx'], deck: ['.pptx', '.pptm', '.potx', '.ppsx'] }[session.kind];
    if (inMemory(to)) return saveToMemory(session, to, ext, native.includes(ext));
    if (!native.includes(ext)) {
      const format = formatFor(session, to);
      if (!keepFile) return writing(to, () => savedAsOther(session, to, format));
      const version = session.version;
      const done = writing(to, () => exportTo(session, to, format));
      return savedAsOther(session, (await keepFile(to, fs.readFileSync(to), session.id)) || to, format, version, done);
    }
    const version = session.version;
    const bytes = await session.fileBytesAsync(ext);
    if (keepFile) to = (await keepFile(to, bytes, session.id)) || to;
    await writingAsync(to, () => writeWholeAsync(to, bytes));
    session.path = to;
    if (session.version === version) session.dirty = false;
    ownFormat(session, ext);
    forgetRecovery(session);
    return { ...session.meta(), path: to, stat: { size: fs.statSync(to).size } };
  }

  /* ── the namespace ────────────────────────────────────────────────────── */

  const service = {
    new: ({ kind = 'doc', template, design = null, templateFile = null }, win) => {
      // File → New → a template of one's own: a new, untitled document made
      // from it, as Word, Excel and PowerPoint make one, the template left as
      // it is; its main part labelled as the document it makes.
      if (templateFile) {
        const ext = path.extname(String(templateFile)).toLowerCase();
        const made = { '.dotx': ['doc', '.docx'], '.xltx': ['sheet', '.xlsx'], '.potx': ['deck', '.pptx'] }[ext];
        if (!made) throw new Error(`${path.basename(String(templateFile))} is not a template (.dotx, .xltx or .potx).`);
        const bytes = labelledFor(fs.readFileSync(templateFile), made[1], path.basename(templateFile));
        const engine = engineFor(made[0], bytes);
        const session = new Session({ id: nextId(), kind: made[0], filePath: null, engine, source: 'new' });
        session.windowId = win?.id ?? null;
        session.template = templateFile;
        sessions.set(session.id, session);
        return { ...session.meta(), model: modelOf(session) };
      }
      // File > New > a template from the gallery (by its id, or a launcher
      // quick start the gallery now stands behind): an untitled copy of it,
      // the template itself never opened.
      const galleryApp = { word: 'word', doc: 'word', sheets: 'sheets', sheet: 'sheets', slides: 'slides', deck: 'slides' }[kind] || null;
      const gallery = template ? templateById(template) || (galleryApp ? templateForLegacy(galleryApp, template) : null) : null;
      if (gallery && (!galleryApp || gallery.app === galleryApp)) {
        const madeKind = KIND_FOR_APP[gallery.app];
        const engine = engineFor(madeKind, readTemplate(gallery.id));
        const session = new Session({ id: nextId(), kind: madeKind, filePath: null, engine, source: 'new' });
        session.windowId = win?.id ?? null;
        session.gallery = gallery.id;
        sessions.set(session.id, session);
        return { ...session.meta(), model: modelOf(session) };
      }
      const make = TEMPLATES[template] || TEMPLATES[KIND_FOR_APP[kind] || kind] || TEMPLATES.doc;
      const bytes = make();
      const resolved = template && TEMPLATES[template] ? (['budget', 'invoice', 'sheet'].includes(template) ? 'sheet' : ['pitch', 'deck'].includes(template) ? 'deck' : 'doc') : KIND_FOR_APP[kind] || kind;
      const engine = engineFor(resolved, bytes);
      // Design → Set as Default: a new blank document starts in the theme and
      // styles that were set as the default, as Word's Normal template does —
      // unmodified, since nothing has been done to it yet.
      if (resolved === 'doc' && design && (!template || template === 'doc')) safely(() => applyDefaultDesign(engine, design));
      const session = new Session({ id: nextId(), kind: resolved, filePath: null, engine, source: 'new' });
      session.windowId = win?.id ?? null;
      sessions.set(session.id, session);

      return { ...session.meta(), model: modelOf(session) };
    },

    /**
     * File > New's gallery: every template, its app, its categories, and the
     * picture the suite drew of it (a data address, read once), with the
     * categories in order. `app` limits it to one app's templates.
     */
    gallery: ({ app = null } = {}) => ({
      categories: GALLERY_CATEGORIES,
      // A template a newer Office is needed for is listed with the version it needs, to be offered as an update.
      templates: GALLERY.filter((t) => !app || t.app === app).map((t) => ({ id: t.id, app: t.app, name: t.name, description: t.description, categories: t.categories, thumbnail: galleryThumb(t), needs: needsFor(process.env.RUTBA_APP_VERSION, t), page: templatePage(t.id) })),
    }),

    open: (args, win) => openNow(openSteps(args, win)),
    // The windows open through this one (see main.js): the same steps, waited on.
    openAsync: (args, win) => openWaiting(openSteps(args, win)),

    close: ({ id }) => {
      forgetRecovery(sessions.get(id));
      sessions.delete(id);
      return true;
    },

    /** Not on the bridge: the main process calls it when a window closes. */
    /** Close every document a window held open; answers with their ids. */
    closeWindow: (winId) => {
      const gone = [];
      for (const [id, s] of sessions) {
        if (s.windowId === winId) {
          // A window that closes has been asked about its unsaved work
          // already — the guard in the window does that — so whatever it
          // held is not a crash and its recovery copy is not wanted.
          forgetRecovery(s);
          sessions.delete(id);
          gone.push(id);
        }
      }
      return gone;
    },

    /**
     * Let go of what a window held without its having been asked: a window that was lost and not
     * closed. Its unsaved documents are copied first, and the copies stay to be offered.
     */
    leaveWindow: (winId) => {
      service.autosave({ now: true, window: winId });
      const gone = [];
      for (const [id, s] of sessions) {
        if (s.windowId !== winId) continue;
        sessions.delete(id);
        gone.push(id);
      }
      return gone;
    },

    /**
     * Write a copy of everything unsaved. Called on a timer by the main
     * process; answers with what it wrote, so a run can say so. `now` does not
     * wait for the half minute, and `window` is one window's documents alone.
     */
    autosave: ({ now = false, window: only = null } = {}) => {
      if (!recoveryDir) return [];
      const written = [];
      const list = recovery.index();
      for (const session of sessions.values()) {
        if (!copyDue(session, { now, only })) continue;
        if (inMemory(session.path)) {
          sealCopy(session);
          continue;
        }
        const entry = copyEntry(session);
        const started = Date.now();
        try {
          fs.mkdirSync(recoveryDir, { recursive: true });
          // A document with a password is copied encrypted with the same
          // password, as Save would write it: the copy on disk is never the
          // document in the clear, and recovering it asks for the password.
          writeThenRename(path.join(recoveryDir, entry.file), session.fileBytes(null, { entry: true }));
        } catch {
          // One still being packed may yet be written: it is newer than what is there.
          continue;
        }
        dropPacking(session);
        copyWritten(session, entry, { version: session.copyVersion, cost: Date.now() - started, list });
        written.push(entry);
      }
      if (written.length) recovery.write(list);
      return written;
    },

    /**
     * `autosave` for the half minute's timer (main.js), each copy packed off this thread, one document
     * after another. A document whose copy is still being packed is left to it. A window that is lost
     * (`leaveWindow`) has its copies made at once, by the one above.
     */
    autosaveAsync: async ({ now = false, window: only = null } = {}) => {
      if (!recoveryDir) return [];
      sweepPacking();
      const written = [];
      for (const session of sessions.values()) {
        if (session.packing || !copyDue(session, { now, only })) continue;
        if (inMemory(session.path)) {
          sealCopy(session);
          continue;
        }
        const entry = await packCopy(session);
        if (entry) written.push(entry);
      }
      return written;
    },

    /**
     * What a crash left behind: the copies whose documents were never saved
     * or closed. An entry whose file has gone is dropped rather than offered.
     */
    recoverable: () => {
      if (!recoveryDir) return [];
      const list = recovery.index();
      const alive = list.filter((e) => {
        try {
          return fs.statSync(path.join(recoveryDir, e.file)).size > 0;
        } catch {
          return false;
        }
      });
      if (alive.length !== list.length) recovery.write(alive);
      return alive.map((e) => ({ ...e, from: e.path || null, size: fs.statSync(path.join(recoveryDir, e.file)).size }));
    },

    /**
     * Open a recovered copy as the document it came from: the same name and
     * the same path, and dirty, because what is on screen is not what is on
     * disk and the person has to decide which one wins.
     */
    recover: (args, win) => openNow(recoverSteps(args, win)),

    /** `recover` with the password tried on the password threads: the windows call this one (main.js). */
    recoverAsync: (args, win) => openWaiting(recoverSteps(args, win)),

    /**
     * Design → Set as Default: the document's theme and styles, for new
     * documents to start in. The window keeps them in the settings and hands
     * them to `new`.
     */
    design: ({ id }) => {
      const d = get(id).engine?.doc?.doc;
      if (!d) throw new Error('Only a document has a design to set as the default.');
      const part = d.themePart();
      return {
        theme: part ? d.pkg.text(part) : null,
        styles: d.pkg.has('word/styles.xml') ? d.pkg.text('word/styles.xml') : null,
        name: readThemeDesign(part ? d.pkg.text(part) : null).name,
      };
    },

    /**
     * Insert → Photo Album: a new presentation of the pictures named — a
     * title slide, then one, two or four to a slide, captioned when asked —
     * as a session of its own, Photo Album1, for a window to adopt, unsaved.
     */
    /**
     * Review → Compare: two .docx files compared — a new document, the
     * revised one with what changed marked as revisions by `author` — for a
     * window to adopt.
     */
    /**
     * Insert → Object, double-clicked: the embedded document written out to
     * a file of its own, for its app to open — a copy; the deck keeps its own.
     */
    objectFile: ({ id, part }) => {
      const session = get(id);
      // An object in a document from the Locker would be written out in the clear for another program to open.
      staysInLocker(session, null);
      const deck = session.kind === 'deck' && /^ppt\/embeddings\//.test(String(part || ''));
      const word = session.kind === 'doc' && /^word\/embeddings\//.test(String(part || ''));
      if (!deck && !word) throw new Error('That is not an embedded document.');
      const pkg = word ? session.engine.doc?.doc?.pkg : null;
      const bytes = deck ? session.engine.media(part) : pkg?.has(part) ? pkg.read(part) : null;
      if (!bytes) throw new Error('The embedded document is missing from the deck.');
      const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-object-'));
      objectDirs.add(dir);
      const file = path.join(dir, path.basename(part).replace(/\d+(\.\w+)$/, '$1'));
      fs.writeFileSync(file, bytes);
      return { path: file };
    },

    compare: ({ original, revised, author = null }) => {
      // A comparison is a new, untitled document with both files' words in it: one from the Locker stays there.
      for (const file of [original, revised]) {
        if (file && memoryFiles()?.isLocked(String(file))) throw Object.assign(new Error(`${path.basename(String(file))} is in the Locker, so it is not compared into a new document. To compare it, unlock it in the Locker first.`), { code: 'LOCKER_ONLY' });
      }
      const read = (file) => {
        try { return fs.readFileSync(file); } catch (err) { throw new Error(plainFsError(err, file) || plainRefusal(err, file)); }
      };
      const { bytes, changes } = compareDocx(read(original), read(revised), { author: author || safeUserName() || 'Compare' });
      const n = (mergedCount.get('Compare Result') || 0) + 1;
      mergedCount.set('Compare Result', n);
      const made = new Session({ id: nextId(), kind: 'doc', filePath: null, engine: openDocx(Buffer.from(bytes)), source: 'compare' });
      made.untitled = `Compare Result ${n}`;
      made.dirty = true;
      made.windowId = null;
      orphan(made);
      sessions.set(made.id, made);
      return { id: made.id, name: made.name, changes };
    },

    photoAlbum: ({ files = [], perSlide = 1, captions = false, title = 'Photo Album', subtitle = '' }) => {
      const TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' };
      const pictures = (Array.isArray(files) ? files : []).map((file) => {
        const ext = path.extname(String(file)).slice(1).toLowerCase();
        if (!TYPES[ext]) throw new Error(`${path.basename(String(file))} is not a picture a photo album can hold (PNG, JPEG, GIF or BMP).`);
        let data;
        try {
          data = fs.readFileSync(file);
        } catch (err) {
          throw new Error(plainFsError(err, file) || plainRefusal(err, file));
        }
        const probe = safely(() => probeImage(data)) || {};
        return { data, contentType: TYPES[ext], name: path.basename(String(file)), width: probe.width, height: probe.height };
      });
      const engine = photoAlbum({ pictures, perSlide: Number(perSlide) || 1, captions: Boolean(captions), title: String(title || 'Photo Album'), subtitle: String(subtitle || '') });
      const n = (mergedCount.get('Photo Album') || 0) + 1;
      mergedCount.set('Photo Album', n);
      const made = new Session({ id: nextId(), kind: 'deck', filePath: null, engine, source: 'album' });
      made.untitled = `Photo Album${n}`;
      made.dirty = true;
      made.windowId = null;
      orphan(made);
      sessions.set(made.id, made);
      return { id: made.id, name: made.name, slides: engine.slideCount };
    },

    /**
     * A window takes over a session a merge made for it — Finish & Merge →
     * Edit Individual Documents opens the merged letters in a window of
     * their own, unsaved, the way Word opens Letters1.
     */
    adopt: ({ id }, win) => {
      const session = get(id);
      session.windowId = win?.id ?? session.windowId ?? null;
      return { ...session.meta(), model: modelOf(session) };
    },

    /**
     * Mailings, the parts that read or write files or make documents:
     *   records        — the list Edit Recipient List shows
     *   attach         — Use an Existing List: `path`, and `sheet` for a workbook
     *   sheets         — a workbook's sheets, for the Select Table step
     *   attachContacts — Choose from Contacts: the cards the window read
     *   createList     — Type a New List: `fields` and `rows`, saved to `path`
     *   errors         — Check for Errors: merge fields the list has no column for
     *   finish         — a merged document as a session of its own: `range`
     *   messages       — a message per record: `range`, `toField`, `subject`, `format`
     * After one that changes the merge, the window asks for `mergeRefresh`.
     */
    mailMerge: ({ id, action, ...a }) => mailMergeAction(get(id), action, a),

    /**
     * Review: the accessibility findings, the spelling pass's next word, a
     * word's suggestions, the person's own dictionary — see main/proofing.js.
     */
    proof: ({ id, action, ...a }, win) => proof.act(id ? get(id) : null, action, a, win),

    /**
     * A recovery copy of a document a window holds itself rather than in a
     * session here: the Video app's project lives in its window, so the window
     * hands over the bytes (a .rvid) while it has unsaved work, and drops the
     * copy when it saves or closes properly. What a crash leaves is offered
     * by the launcher with the documents' copies (`recoverable`).
     */
    keepCopy: ({ key, kind = 'video', name = '', path: from = null, bytes }) => {
      if (!recoveryDir) return null;
      const safe = String(key || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64);
      if (!safe) throw new Error('A recovery copy needs a key.');
      // A window's work on a file opened from the Locker is sealed by the Locker, never copied here in the clear.
      if (inMemory(from)) {
        const held = memoryFiles().entry(from);
        if (!held?.recover) return null;
        const data = Buffer.isBuffer(bytes) ? Buffer.from(bytes) : Buffer.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || []));
        const saves = held.info?.saves ?? null;
        lockerCopies.set(safe, from);
        // On its way to the Locker until it is sealed or refused: a lock waits for it (memoryBusy).
        savingStarts(from);
        Promise.resolve().then(() => held.recover(data, { kind, key: safe, saves })).catch(() => {}).finally(() => {
          data.fill(0);
          savingEnds(from);
        });
        return { file: null, kind, name: String(name || ''), path: from, at: Date.now(), version: 0, encrypted: true, locker: true };
      }
      const ext = kind === 'video' ? '.rvid' : kind === 'image' ? '.rimg' : kind === 'pdf' ? '.pdf' : '.bin';
      const file = `window-${safe}${ext}`;
      const data = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || []));
      try {
        fs.mkdirSync(recoveryDir, { recursive: true });
        writeThenRename(path.join(recoveryDir, file), data);
      } catch {
        return null;
      }
      const list = recovery.index().filter((e) => e.file !== file);
      const entry = { file, kind, name: String(name || ''), path: from || null, at: Date.now(), version: 0, encrypted: false };
      list.push(entry);
      recovery.write(list);
      return entry;
    },

    /**
     * A file opened from the Locker: the unsaved work of the document that has it open, or null. The
     * Locker asks before it locks, from the main process, when this service runs on its own thread.
     */
    unsavedBytes: ({ path: p }) => {
      const got = unsavedFor(p);
      if (!got) return null;
      // Bytes of their own (not a view into a pool another buffer shares), copied to the main process and
      // cleared here once the answer is on its way.
      const out = new Uint8Array(got.bytes.length);
      out.set(got.bytes);
      got.bytes.fill(0);
      setImmediate(() => out.fill(0));
      return { ...got, bytes: out };
    },

    /** Whether a save of this file from the Locker is on its way (the Locker asks before it lets the file go). */
    memoryBusy: ({ path: p }) => busyFor(p),

    /** The window saved, or closed without wanting its work: its copy goes. */
    dropCopy: ({ key }) => {
      const safe = String(key || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64);
      // A window's work on a file from the Locker, saved or given up: its sealed copy goes, and it is no longer unsaved.
      if (safe && lockerCopies.has(safe)) {
        const from = lockerCopies.get(safe);
        lockerCopies.delete(safe);
        const held = memoryFiles()?.entry(from);
        if (held?.forget) Promise.resolve().then(() => held.forget()).catch(() => {});
        return { dropped: true };
      }
      const list = recovery.index();
      const gone = list.filter((e) => e.file.startsWith(`window-${safe}.`));
      if (!safe || !gone.length) return { dropped: false };
      for (const e of gone) {
        try {
          fs.rmSync(path.join(recoveryDir, e.file), { force: true });
        } catch {
          /* gone already */
        }
      }
      recovery.write(list.filter((e) => !gone.includes(e)));
      return { dropped: true };
    },

    /** A window's recovered copy, read for the window the launcher opened on it. */
    readCopy: ({ file }) => {
      const entry = recovery.index().find((e) => e.file === file);
      if (!entry) throw new Error('That recovered work is no longer there.');
      const bytes = fs.readFileSync(path.join(recoveryDir, entry.file));
      return { bytes: new Uint8Array(bytes), name: entry.name, path: entry.path || null, at: entry.at, kind: entry.kind };
    },

    /** Throw a recovered copy away: the person has decided they do not want it. */
    discardRecovery: ({ file }) => {
      const list = recovery.index();
      const entry = list.find((e) => e.file === file);
      if (!entry) return { discarded: false };
      try {
        fs.rmSync(path.join(recoveryDir, entry.file), { force: true });
      } catch {
        /* gone already */
      }
      recovery.write(list.filter((e) => e.file !== file));
      return { discarded: true };
    },


    meta: ({ id }) => get(id).meta(),

    /** Presentations: Review → Compare, a reviewed copy merged in as changes, each accepted or rejected (review-tools.js). */
    deckReview: (args) => deckReviewAction(get(args.id), args, { Deck, compare: deckCompare }),

    /** Redact: what the marks find across the file, or the redacted copy written and read back (review-tools.js). */
    redact: (args) => redactAction(get(args.id), args, { writeWhole: (target, bytes) => { staysInLocker(get(args.id), target); return writing(target, () => writeWhole(target, bytes)); } }),

    /**
     * Inspect: what the file holds, kind by kind; or kinds removed from the
     * open document, which is then reopened from its package as it now is
     * (as in Office, not a step Undo takes back).
     */
    inspect: (args) => inspectAction(get(args.id), args, {
      reload: (session, bytes) => {
        session.engine = engineFor(session.kind, bytes);
        session.dirty = true;
        session.version++;
        session.lastBlocks = null;
      },
    }),

    /**
     * File → Info → Protect → Encrypt with Password: from the next save on,
     * the file is written encrypted with this password; an empty one goes
     * back to a plain save. The document is changed by it, as in Office, so
     * the window's Save has something to write.
     */
    setPassword: ({ id, password }) => {
      const session = get(id);
      const next = password ? String(password) : null;
      if (next !== session.password) {
        session.setPassword(next);
        session.dirty = true;
        session.version++;
        // The key the next save encrypts with, spun now on the password
        // threads while the person goes on working.
        session.warmKey();
      }
      const meta = session.meta();
      if (!next || meta.encrypted) return meta;
      return { ...meta, noPassword: (session.converted?.from || path.extname(session.path || '').slice(1)).toUpperCase() };
    },

    model: ({ id, ...opts }) => modelOf(get(id), opts),

    /**
     * The window's edits. An operation that hashes a password (Protect
     * Sheet or Workbook and Allow Edit Ranges with one, their Unprotect and
     * Unlock Range, Restrict Editing on and off) answers with a promise:
     * the 100,000 rounds are worked out on the password threads first
     * (`preparePasswords`), and the operation then runs here at once with
     * the hash it wants, so every other window's edits go on being answered
     * meanwhile. Whatever the same document is sent while one waits waits
     * behind it, in order. Everything else answers as it always has.
     */
    apply: (args) => {
      const session = get(args.id);
      if (!session.passwordQueue && !passwordWork(session, args.ops).length) return applyNow(args);
      const run = (session.passwordQueue || Promise.resolve()).then(async () => {
        await preparePasswords(session, args.ops);
        return applyNow(args);
      });
      const queued = run.then(() => {}, () => {});
      session.passwordQueue = queued;
      queued.then(() => {
        if (session.passwordQueue === queued) session.passwordQueue = null;
      });
      return run;
    },

    viewport: ({ id, width, height, x, y }) => {
      const session = get(id);
      if (session.kind !== 'sheet') return modelOf(session);
      const view = session.engine;
      if (width) view.viewportWidth = width;
      if (height) view.viewportHeight = height;
      if (x != null || y != null) view.scrollTo(x ?? view.scrollX, y ?? view.scrollY);
      return sheetModel(session);
    },

    undo: ({ id, width, slide, master }) => {
      const session = get(id);
      // Whatever Undo goes back to, the file on disk is not it any more.
      if (session.engine.undo?.()) session.dirty = true;
      session.version++;
      return { ...session.meta(), model: modelOf(session, { width, slide, master }) };
    },

    redo: ({ id, width, slide, master }) => {
      const session = get(id);
      if (session.engine.redo?.()) session.dirty = true;
      session.version++;
      return { ...session.meta(), model: modelOf(session, { width, slide, master }) };
    },

    /** What saving to this path would leave out of the file: words for each are the window's. */
    saveLosses: ({ id, path: target }) => {
      const session = get(id);
      const ext = session.kind === 'sheet' ? formatFor(session, target || session.path) : '';
      if (session.kind !== 'sheet' || !['csv', 'tsv', 'ods'].includes(ext)) return { lost: [] };
      return { lost: sheetLosses(session.engine, ext, session) };
    },

    save: ({ id, path: target, conformance = null, warmed = false }) => {
      const session = get(id);
      // Save As Strict Open XML, or as the usual form: what this save and the ones after it write.
      if (conformance) session.conformance = conformance;
      // The password's key spun on its thread first: spun here it held every
      // window for a fifth of a second when Save came soon after Encrypt.
      // With the key ready, or no password, Save is as it was.
      // Waited once: should the thread fail, the save spins the key itself, as before.
      if (!warmed && !session.keyReady()) return session.warmKey().then(() => service.save({ id, path: target, conformance, warmed: true }));
      const to = target || session.path;
      if (!to) throw new Error('This document has never been saved, so it needs a name.');
      staysInLocker(session, to, { beside: true });
      const ext = path.extname(to).toLowerCase();

      // Saving to a format the engine does not write is an export, and is
      // routed as one rather than writing a mislabelled file.
      const native = { sheet: ['.xlsx', '.xlsm', '.xltx'], doc: ['.docx', '.docm', '.dotx'], deck: ['.pptx', '.pptm', '.potx', '.ppsx'] }[session.kind];
      if (inMemory(to)) return saveToMemory(session, to, ext, native.includes(ext));
      if (!native.includes(ext)) {
        return writing(to, () => savedAsOther(session, to, formatFor(session, to)));
      }

      // Labelled for the name it goes under — a show, a template, a
      // macro-enabled file — and encrypted with the document's password when
      // Info set one.
      const bytes = session.fileBytes(ext);
      writing(to, () => writeWhole(to, bytes));
      session.path = to;
      session.dirty = false;
      ownFormat(session, ext);
      // What is on disk is now what is on screen, so the recovery copy is
      // not wanted: leaving it would offer a person their own saved work
      // back after the next crash, as if it had been lost.
      forgetRecovery(session);
      return { ...session.meta(), path: to, stat: { size: fs.statSync(to).size } };
    },

    /**
     * The windows save through this one (see main.js): the same steps as
     * `save`, the compression off the main thread. An edit made while it
     * runs is not in the file, and leaves the document marked unsaved.
     */
    saveAsync: ({ id, ...how }) => {
      let session;
      try {
        session = get(id);
      } catch (err) {
        return Promise.reject(err);
      }
      // Two saves of one document go one after the other, each taking its bytes when its turn
      // comes. Taken at once, the later save could finish compressing first and be written
      // first, and the earlier bytes would then land over it. A save with none before it
      // starts at once, so it holds the document as it was when Save was pressed.
      // A save of a file from the Locker counts as on its way from now, while it waits its turn too.
      const held = session.path && inMemory(session.path) ? session.path : null;
      if (held) savingStarts(held);
      const run = session.savingAsync
        ? session.savingAsync.catch(() => {}).then(() => saveAsyncNow(session, how))
        : saveAsyncNow(session, how);
      session.savingAsync = run;
      const done = () => {
        if (session.savingAsync === run) session.savingAsync = null;
        if (held) savingEnds(held);
      };
      run.then(done, done);
      return run;
    },

    export: ({ id, format, path: target, warmed = false }) => {
      staysInLocker(get(id), null);
      if (!warmed && !get(id).keyReady()) return get(id).warmKey().then(() => service.export({ id, format, path: target, warmed: true }));
      return writing(target, () => {
        const { delimited, ...done } = exportTo(get(id), target, format);
        // A copy in a format that holds no password is told of, as Save As tells of it (B215).
        const plain = EXPORTS[get(id).kind].includes(formatName(done.format));
        return { ...done, ...(plain ? saidPlain(get(id), target, done.format, { copy: true }) : {}) };
      });
    },

    /* ── printing ─────────────────────────────────────────────────────────
     *
     * What a printer needs, worked out here where the engines are, and handed
     * over as either a page of HTML or a finished PDF. Nothing in this file
     * knows what a printer is: laying the sheet out on pages is a decision
     * about the document, and turning that into ink is Chromium's job, which
     * lives in main/print.js.
     */

    /** The page setup this file carries, which is where a print dialog starts. */
    /**
     * Formulas → Evaluate Formula: the state of the dialog after a list of
     * presses on the active cell's formula, replayed from the start.
     */
    evaluateFormula: ({ id, row, col, actions }) => {
      const session = get(id);
      if (session.kind !== 'sheet') return null;
      return session.engine.evaluateFormula({ row: Number(row) || 0, col: Number(col) || 0, actions: Array.isArray(actions) ? actions : [] });
    },

    /** Formulas → Trace: the cells a formula reads, or the formulas that read a cell. */
    trace: ({ id, kind, row, col }) => {
      const session = get(id);
      if (session.kind !== 'sheet') return null;
      return session.engine.traceOf(Number(row) || 0, Number(col) || 0, kind === 'dependents' ? 'dependents' : 'precedents');
    },

    /** A slide's shape as something to paste: its XML and the relationships it needs. */
    shapeClip: ({ id, slide, shape }) => {
      const session = get(id);
      if (session.kind !== 'deck') return null;
      // A master's or a layout's part comes as its name, a slide as its number.
      return session.engine.shapeClip(typeof slide === 'string' ? slide : Number(slide) || 0, shape);
    },

    /** Home → Find: every occurrence across the deck, for the find pane to walk. */
    deckFind: ({ id, query, options }) => {
      const session = get(id);
      if (session.kind !== 'deck') return [];
      return session.engine.find(query, { matchCase: Boolean(options?.matchCase), matchDiacritics: Boolean(options?.matchDiacritics) });
    },

    pageSetup: ({ id, sheet }) => {
      const session = get(id);
      if (session.kind === 'deck') return session.engine.printSettings();
      if (session.kind === 'doc') return docPageSetup(session.engine);
      if (session.kind !== 'sheet') return null;
      return readPageSetup(session.engine, sheet || session.engine.activeSheet);
    },

    /** How many pages, at what scale, before anything is drawn. */
    /**
     * Lay the document's equations out for paper before it is printed or
     * written as a PDF — the print service calls this first. Answers how
     * many equations were measured afresh.
     */
    prepareMath: ({ id }) => prepareMath(get(id)),

    /** Throws LOCKER_ONLY when the document is from the Locker and `to` is not its own file (print.js asks before a PDF is written). */
    staysInLocker: ({ id, to = null }) => staysInLocker(get(id), to),

    printSummary: ({ id, options = {} }) => {
      const session = get(id);
      if (session.kind === 'sheet') return { kind: 'sheet', name: session.name, ...sheetPrintSummary(session.engine, options) };
      if (session.kind === 'deck') return { kind: 'deck', name: session.name, ...deckPrintSummary(session.engine, options) };
      const rendered = renderPdf(session.engine, { title: session.name, unicodeFont: unicodeFont() }) || {};
      return { kind: 'doc', name: session.name, pages: rendered.pages ?? 0, setup: docPageSetup(session.engine) };
    },

    /**
     * The document as something a window can print.
     *
     * A workbook and a deck become a page of HTML — Chromium already knows
     * how to break pages, embed fonts and talk to a printer, and the layout
     * decision above it is the part worth owning. A document is already
     * written as a PDF by the engine that paginates it, which lays the page
     * out rather than photographing a screen, so that is what comes back.
     */
    printSource: ({ id, options = {} }) => {
      const session = get(id);
      // A document from the Locker is printed from memory, never through a file in the temp folder (print.js).
      const locked = Boolean(session.path && memoryFiles()?.isLocked(session.path));
      // `orientation` is the way the pages were laid out: the one chosen, or, with none chosen, the one the
      // sheet's or the slides' own shape asked for. The printer is told the same way (print.js).
      if (session.kind === 'sheet') {
        const orientation = sheetOrientation(session.engine, options);
        return { kind: 'sheet', name: session.name, locked, orientation, html: sheetPrintHtml(session.engine, { ...options, orientation, file: session.name, title: session.name }) };
      }
      if (session.kind === 'deck') {
        const { orientation } = deckPrintSetup(options, session.engine);
        return { kind: 'deck', name: session.name, locked, orientation, html: deckPrintHtml(session.engine, { ...options, orientation, title: session.name }) };
      }
      const { buffer } = renderPdf(session.engine, { title: session.name, unicodeFont: unicodeFont() }) || {};
      if (!buffer) throw new Error(`${session.name} could not be laid out for printing.`);
      return { kind: 'doc', name: session.name, locked, pdf: new Uint8Array(buffer) };
    },

    search: ({ id, query, options }) => {
      const session = get(id);
      if (session.kind === 'doc' && typeof session.engine.render === 'function') {
        const frame = session.engine.render();
        const hits = [];
        // Matched as the engines' own Find matches: case and Arabic's marks aside unless asked.
        const matching = { matchCase: Boolean(options?.matchCase), matchDiacritics: Boolean(options?.matchDiacritics) };
        (frame.blocks || []).forEach((block, index) => {
          const text = (block.runs || []).map((r) => r.text).join('') || block.text || '';
          for (const m of findAll(text, query, matching)) {
            hits.push({ block: index, offset: m.start, length: m.end - m.start, preview: text.slice(Math.max(0, m.start - 30), m.end + 30) });
          }
        });
        return hits;
      }
      if (session.kind === 'sheet') {
        const view = session.engine;
        const hits = [];
        const bounds = view.bounds;
        const needle = String(query ?? '');
        const matching = { matchCase: Boolean(options?.matchCase), matchDiacritics: Boolean(options?.matchDiacritics) };
        for (let r = 0; r <= Math.min(bounds.maxRow, 5000) && needle; r++) {
          for (let c = 0; c <= Math.min(bounds.maxCol, 200); c++) {
            const text = String(view.displayValue(r, c)?.text ?? '');
            if (text && includesFolded(text, needle, matching)) hits.push({ row: r, col: c, preview: text });
            if (hits.length >= 500) return hits;
          }
        }
        return hits;
      }
      return [];
    },

    // Copy in Documents: what is selected, kept with its formatting for a
    // paste of the same token. `version` is the document the window has
    // drawn: places in an older one would be the wrong words.
    takeCopy: ({ id, token, version, anchor, focus }) => {
      const session = get(id);
      ownCopy = null;
      if (session.kind !== 'doc' || !token || version !== session.version) return false;
      const copy = takeCopy(session.engine, { from: anchor || focus, to: focus });
      if (copy) ownCopy = { token, copy };
      return Boolean(copy);
    },

    asset: ({ id, ref }) => {
      const session = get(id);
      // A sheet's own picture parts — a background — straight from the open
      // package, typed by their extension so a window can draw them.
      if (session.kind === 'sheet' && /^xl\/media\//.test(String(ref)) && session.engine.pkg.has(ref)) {
        const ext = String(ref).split('.').pop().toLowerCase();
        const type = { png: 'image/png', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' }[ext] || 'image/jpeg';
        return holdBlob(session.engine.pkg.read(ref), type, path.basename(ref), { group: `asset:${id}`, generation: String(ref) });
      }
      if (session.kind === 'deck') {
        const bytes = session.engine.media(ref);
        if (!bytes) return null;
        const type = ref.endsWith('.png') ? 'image/png' : ref.endsWith('.gif') ? 'image/gif' : ref.endsWith('.svg') ? 'image/svg+xml' : 'image/jpeg';
        return holdBlob(bytes, type, path.basename(ref));
      }
      const pkg = OoxmlPackage.read(Buffer.from(session.engine.serialize ? session.engine.serialize() : session.engine.save()));
      if (!pkg.has(ref)) return null;
      return holdBlob(pkg.read(ref), 'application/octet-stream', path.basename(ref));
    },

    /**
     * Design → Design Ideas: the layouts the slide's own content suits, each
     * with the slide drawn as it would be, by the deck's own renderer.
     */
    designIdeas: ({ id, slide = 0, width = 200 }) => {
      const session = get(id);
      if (session.kind !== 'deck') return [];
      const deck = session.engine;
      if (!deck.slideCount) return [];
      const index = Math.max(0, Math.min(Number(slide) || 0, deck.slideCount - 1));
      const { resolveImage } = deckThumbnailer(session);
      const scene = deck.slide(index);
      return (safely(() => deck.designIdeas(index)) || []).map((idea) => ({
        id: idea.id,
        name: idea.name,
        svg: safely(() => renderThumbnail(previewIdea(scene, idea), width, { resolveImage })) || null,
      }));
    },

    /**
     * Design → the gallery for one of Themes, Variants, Colours, Fonts or
     * Effects: what each choice is called and, for themes and variants, the
     * current slide drawn under it by the deck's own renderer, so the
     * gallery shows this deck and not a stock picture.
     */
    deckDesign: ({ id, slide = 0, kind = 'themes', width = 176 }) => {
      const session = get(id);
      if (session.kind !== 'deck') return null;
      const deck = session.engine;
      const index = Math.max(0, Math.min(Number(slide) || 0, deck.slideCount - 1));
      const info = safely(() => deck.designInfo(index)) || {};
      const { resolveImage } = deckThumbnailer(session);
      const draw = (spec) => safely(() => renderThumbnail(deck.previewSlide(index, spec), width, { resolveImage })) || null;
      const same = (a, b) => a && b && Object.keys(a).every((k) => String(a[k]).replace('#', '').toUpperCase() === String(b[k] || '').replace('#', '').toUpperCase());
      let items = [];
      if (kind === 'themes') {
        items = DECK_THEMES.map((t) => ({ id: t.id, name: t.name, fonts: t.fonts, colors: t.palette, dark: Boolean(t.dark), current: info.builtIn === t.id, svg: deck.slideCount ? draw({ theme: t.id }) : null }));
      } else if (kind === 'variants') {
        items = (safely(() => deck.variants(index)) || []).map((v, i) => ({ id: i, name: v.name, colors: v.colors, dark: v.dark, current: info.variant === i, svg: deck.slideCount ? draw({ variant: i }) : null }));
      } else if (kind === 'colours') {
        items = DECK_PALETTES.map((p) => ({ id: p.id, name: p.name, colors: p.colors, current: same(p.colors, info.colors) }));
      } else if (kind === 'fonts') {
        items = DECK_FONT_PAIRS.map((p) => ({ id: p.id, name: p.name, major: p.major, minor: p.minor, current: p.major === info.fonts?.major && p.minor === info.fonts?.minor }));
      } else if (kind === 'effects') {
        items = DECK_EFFECTS.map((p) => ({ id: p.id, name: p.name, description: p.description, current: info.effects === p.id, svg: safely(() => renderThumbnail(deck.effectsSample(p.id, index), 150)) || null }));
      }
      return { info, items };
    },

    /**
     * Insert → Equation on a slide, or an equation there edited again: the
     * linear form built into Office Math by Word's own builder, laid out by
     * Chromium's MathML (the page the Word printout measures with) for its
     * size and its picture — the PNG PowerPoint keeps as the fallback — and
     * written as PowerPoint writes one. One undo step. Without a measurer
     * (a test, the service outside Electron) the size is estimated and the
     * fallback holds the linear form as words.
     */
    deckEquation: async ({ id, slide = 0, shape = null, linear, display = true, size = 28, width = 1280 }) => {
      const session = get(id);
      if (session.kind !== 'deck') throw new Error('Equations here are for a presentation.');
      const deck = session.engine;
      const built = linearToOmml(String(linear ?? ''), { display: display !== false });
      if (!built.ok) throw new Error(`That equation cannot be built: ${built.error}.`);
      const mathml = ommlToMathml(built.xml);
      let measured = null;
      if (measureMath) {
        try {
          const got = await measureMath([{ key: 'deck-eq', mathml, display: display !== false }]);
          measured = got.get('deck-eq') || null;
        } catch {
          measured = null;
        }
      }
      // The box: the equation at the type size, with the text box's own insets round it.
      const w = measured ? Math.ceil(measured.widthEm * size + 14.4) : Math.max(120, Math.min(deck.size.width * 0.8, String(linear).length * size * 0.55 + 14.4));
      const h = measured ? Math.ceil(measured.heightEm * size + 7.2) : Math.ceil(size * 2.2);
      const png = measured?.png || null;
      const snap = deck.snapshot();
      let result;
      if (shape != null) {
        deck.setEquation(slide, shape, { omml: built.xml, png, w, h });
        result = String(shape);
      } else {
        // In the middle of the slide, as PowerPoint puts one — or, when that
        // spot is taken, the first free one below it, so a new equation is
        // never drawn over one already there.
        const boxes = (safely(() => deck.slide(slide).shapes) || []).filter((s) => s.geometry && s.groupId == null && !s.placeholder).map((s) => s.geometry);
        const x = (deck.size.width - w) / 2;
        let y = (deck.size.height - h) / 2;
        const clashes = (top) => boxes.some((g) => x < g.x + g.w && x + w > g.x && top < g.y + g.h && top + h > g.y);
        while (clashes(y) && y + h + 24 < deck.size.height) {
          const below = Math.max(...boxes.filter((g) => x < g.x + g.w && x + w > g.x && y < g.y + g.h && y + h > g.y).map((g) => g.y + g.h));
          y = below + 16;
        }
        if (y + h > deck.size.height) y = (deck.size.height - h) / 2;
        result = String(deck.addEquation(slide, { omml: built.xml, png, x, y, w, h, size, linear: String(linear) }));
      }
      deck.pushUndo(snap);
      session.dirty = true;
      session.version++;
      return { ...session.meta(), model: modelOf(session, { width, slide }), opResult: result };
    },

    // The thumbnails an open model left out, drawn on request and cached
    // with the rest; the window asks a few at a time after its first paint.
    thumbnails: ({ id, indexes = [] }) => {
      const session = get(id);
      if (session.kind !== 'deck') return {};
      const { thumbnailOf } = deckThumbnailer(session);
      const out = {};
      for (const i of indexes) {
        const part = session.engine.slideParts[i]?.part;
        if (part) out[i] = thumbnailOf({ index: i, part }, true);
      }
      return out;
    },

    sessions: () => [...sessions.values()].map((s) => s.meta()),

  };
  return service;

  function exportTo(session, target, format) {
    const ext = formatName((format || path.extname(target).replace('.', '')).toLowerCase());

    // A copy in another of the kind's own formats — Presentations' Save as
    // Show, a template — labelled for its name, with the open document left
    // under the name it has.
    const siblings = { doc: ['docx', 'docm', 'dotx'], sheet: ['xlsx', 'xlsm', 'xltx'], deck: ['pptx', 'pptm', 'potx', 'ppsx'] }[session.kind];
    if (siblings?.includes(ext)) {
      writeWhole(target, session.fileBytes('.' + ext));
      return { path: target, format: ext };
    }

    // Only a document has a PDF writer. A workbook and a deck fall through to
    // the refusal at the end, which names what they CAN be written as — the
    // message here used to say the export "is done from the window", and
    // nothing in any window does it, so the Worksheets PDF button and the
    // Presentation one sent people looking for a door that is not there.
    if (ext === 'pdf') {
      if (session.kind === 'doc') {
        // The document engine has its own PDF writer, which lays the document
        // out rather than photographing a screen.
        // renderPdf answers { buffer, pages }, not bytes. Handed straight to
        // Buffer.from it threw "The first argument must be of type string or
        // an instance of Buffer" — which is what Export as PDF put in front of
        // anyone who pressed it, every time.
        const { buffer, pages } = renderPdf(session.engine, { title: session.name, unicodeFont: unicodeFont() }) || {};
        if (buffer) {
          writeWhole(target, Buffer.from(buffer));
          return { path: target, format: 'pdf', pages };
        }
      }
    }

    // OpenDocument, which the installer registers this suite as the editor
    // of: the values, formulas and value types of every sheet; the frame's
    // blocks of a document; the text boxes, pictures and notes of a deck.
    if (session.kind === 'sheet' && ext === 'ods') {
      const view = session.engine;
      const current = view.activeSheet;
      const sheets = [];
      try {
        for (const name of view.sheetNames()) {
          view.selectSheet(name);
          const bounds = { ...styledBounds(view, name, view.bounds) };
          const notes = new Map(view.workbook.comments(name).map((n) => [n.ref, { author: n.author, text: n.text }]));
          const validations = view.validations.get(name) || [];
          // Past the last cell with words a note or a rule still has a cell to be on, within reason.
          for (const ref of notes.keys()) {
            const at = parseRef(ref);
            bounds.maxRow = Math.max(bounds.maxRow, at.row);
            bounds.maxCol = Math.max(bounds.maxCol, at.col);
          }
          for (const rule of validations) {
            for (const range of rule.ranges || []) {
              bounds.maxRow = Math.max(bounds.maxRow, Math.min(range.bottom, 4999));
              bounds.maxCol = Math.max(bounds.maxCol, Math.min(range.right, 255));
            }
          }
          const rows = [];
          for (let r = 0; r <= bounds.maxRow; r++) {
            const row = [];
            for (let c = 0; c <= bounds.maxCol; c++) {
              const input = view.editValue(r, c);
              const look = odsLookOf(view.styleFor(r, c));
              const comment = notes.get(`${colName(c)}${r + 1}`);
              if (input === '') {
                // An empty cell keeps its fill and borders: a shaded band is a real thing.
                row.push(look && (look.fill || look.borders) ? { look, comment } : comment ? { comment } : null);
                continue;
              }
              const value = view.calc.getValue(name, r, c);
              // The `@` shown on a formula with no array mark is the one always implied, and ODF has no `@`:
              // written as the .xlsx writes it (fileShape), without it, so the file reads back as it was.
              let formula = input.startsWith('=') ? input : null;
              if (formula?.includes('@')) {
                const held = view.calc.cell(name, r, c);
                const shape = held?.ast ? view.calc.fileShape(held) : null;
                if (shape?.plain) formula = shape.text;
              }
              row.push({ value, text: view.displayValue(r, c)?.text ?? '', formula, format: view.formatFor(r, c), ...(comment ? { comment } : {}), ...(look ? { look } : {}) });
            }
            rows.push(row);
          }
          // Its columns' widths and rows' heights where they are not the default, and its merged cells.
          const widths = {};
          const heights = {};
          for (const [c, px] of view.geo.colWidths || []) if (c <= bounds.maxCol + 32) widths[c] = px;
          for (const [r, px] of view.geo.rowHeights || []) if (r <= bounds.maxRow + 32) heights[r] = px;
          sheets.push({ name, rows, widths, heights, merges: view.merges.get(name) || [], drawings: odsDrawingsOf(view, name), validations, hiddenRows: [...(view.geo?.hiddenRows || [])], hiddenCols: [...(view.geo?.hiddenCols || [])] });
        }
      } finally {
        if (current) view.selectSheet(current);
      }
      writeWhole(target, writeOds({ sheets, title: session.name, names: view.workbook.definedNames() }));
      return { path: target, format: 'ods', sheets: sheets.length };
    }
    if (session.kind === 'deck' && ext === 'odp') {
      const deck = session.engine;
      const slides = [];
      for (let i = 0; i < deck.slideCount; i++) {
        const slide = deck.slide(i);
        const shapes = [];
        for (const s of slide.shapes || []) {
          if (s.hidden) continue;
          const g = s.geometry || {};
          const box = { name: s.name, x: g.x, y: g.y, w: g.w, h: g.h, rot: g.rot || 0, flipH: g.flipH, flipV: g.flipV };
          const paragraphs = s.text?.paragraphs?.filter((p) => (p.runs || []).some((r) => r.text)) || [];
          if (s.kind === 'picture' && s.source?.part && !s.source.external) {
            const data = deck.media(s.source.part);
            const ext = path.extname(s.source.part).slice(1).toLowerCase();
            const type = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' }[ext];
            if (data && type) shapes.push({ kind: 'picture', data: Buffer.from(data), contentType: type, ...box });
          } else if (s.kind === 'connector' || (s.kind === 'shape' && /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(s.preset || ''))) {
            shapes.push({ kind: 'line', ...box, line: s.line });
          } else if (s.kind === 'table' && s.table?.rows?.length) {
            const plain = (t) => (t?.paragraphs || []).map((p) => (p.runs || []).map((r) => r.text || '').join('')).join('\n');
            shapes.push({ kind: 'table', ...box, rows: s.table.rows.map((r) => r.cells.map((c) => (c.merged ? { covered: true } : { text: plain(c.text), colspan: c.colspan || 1, rowspan: c.rowspan || 1 }))) });
          } else if (s.kind === 'chart' && s.spec?.series?.length) {
            const kind = s.spec.type === 'pie' || s.spec.type === 'doughnut' || s.spec.type === 'line' || s.spec.type === 'area' || s.spec.type === 'scatter' ? s.spec.type : s.spec.type === 'bar' ? 'bar' : 'column';
            shapes.push({ kind: 'chart', ...box, chart: { kind, title: s.spec.title || null, ...(s.spec.stacked ? { grouping: s.spec.percent ? 'percentStacked' : 'stacked' } : {}), categories: { values: s.spec.categories || [] }, series: s.spec.series.map((x) => ({ name: x.name, values: x.values || [] })) } });
          } else if (s.kind === 'shape' && !s.placeholder && (s.preset && s.preset !== 'rect' || (s.fill && s.fill.type !== 'none') || (s.line && s.line.color))) {
            // A drawn shape: its preset (with an outline for an ODF reader that has not got it) or its own path, its look and words.
            const own = s.path?.d ? parseDeckPath(s.path.d, { w: s.path.w, h: s.path.h }) : null;
            const presetOutline = !own && s.preset ? presetOutlineCommands(s.preset) : null;
            shapes.push({
              kind: 'shape', ...box, preset: s.preset, fill: s.fill, line: s.line, paragraphs,
              ...(own ? { commands: own, pathW: s.path.w, pathH: s.path.h } : {}),
              ...(own && s.path.figures?.length ? { figures: s.path.figures.map((fig) => ({ commands: parseDeckPath(fig.d, { w: fig.w || s.path.w, h: fig.h || s.path.h, width: s.path.w, height: s.path.h }), fill: fig.filled, stroke: fig.stroked })) } : {}),
              ...(presetOutline ? { presetCommands: presetOutline } : {}),
            });
          } else if (paragraphs.length) {
            shapes.push({ kind: 'text', placeholder: s.placeholder?.type, paragraphs, ...box });
          }
        }
        slides.push({ name: slide.name, shapes, notes: slide.notes || '', background: slide.background ?? null });
      }
      writeWhole(target, writeOdp({ slides, size: deck.size, title: session.name }));
      return { path: target, format: 'odp', slides: slides.length };
    }

    if (session.kind === 'sheet' && (ext === 'csv' || ext === 'tsv')) {
      const view = session.engine;
      const bounds = view.bounds;
      // A field the cell still means is written as the file had it: 1,234 or 1.50 was never
      // changed by anyone, so neither is it here. The file's own separator and line endings stay too.
      const was = session.delimited;
      const name = view.activeSheet;
      const rows = [];
      for (let r = 0; r <= bounds.maxRow; r++) {
        const row = [];
        const source = was?.rows[r];
        for (let c = 0; c <= bounds.maxCol; c++) {
          const field = source?.[c];
          row.push(field !== undefined && stillAsRead(field, view.calc.getValue(name, r, c)) ? field : view.displayValue(r, c)?.text ?? '');
        }
        // A short line stays short: the longest line's width is not everyone's.
        if (source) while (row.length > source.length && row[row.length - 1] === '') row.pop();
        rows.push(row);
      }
      const delimiter = was?.from === ext ? was.delimiter : ext === 'tsv' ? '\t' : ',';
      const eol = was?.eol || '\r\n';
      writeWhole(target, encodeText(`${writeDelimited(rows, { delimiter, eol })}${was?.finalEol ? eol : ''}`, { encoding: was?.encoding, bom: Boolean(was?.bom) }));
      if (was) session.delimited = { ...was, rows };
      // How it was written, for a Save As that makes this file the window's own (B91).
      const written = { ...was, rows, from: ext, delimiter, bom: Boolean(was?.bom), eol, finalEol: Boolean(was?.finalEol) };
      return { path: target, format: ext, rows: rows.length, delimited: written };
    }

    if (session.kind === 'doc' && (ext === 'txt' || ext === 'md' || ext === 'html' || ext === 'rtf' || ext === 'odt')) {
      // The document as the engine holds it — headings, lists at their levels with their numbers, tables
      // with their spans, pictures, the page — not the frame's plain paragraphs, from which every one of
      // them was written as a line.
      const whole = () => ({ ...readDocxDocument(Buffer.from(session.engine.serialize ? session.engine.serialize() : session.engine.save())), title: session.name });

      if (ext === 'odt') {
        writeWhole(target, writeOdtDocument(whole()));
        return { path: target, format: 'odt' };
      }

      // Rich Text, which the installer has been claiming this suite edits:
      // runs in their weight, slant, size, font and colour, links, pictures,
      // list labels at their indents, and tables with their widths and spans.
      if (ext === 'rtf') {
        writeWhole(target, writeRtfDocument(whole()), 'utf8');
        return { path: target, format: 'rtf' };
      }

      // Markdown goes back through the bridge that brought it in, which knows
      // what each paragraph style meant and still holds the parts of the file
      // a document cannot carry.
      if (ext === 'md') {
        const frame = session.engine.render();
        writeWhole(target, paragraphsToMarkdown(frame.blocks || [], session.converted?.markdown || session.markdown || {}, frame.listLabels || null), 'utf8');
        return { path: target, format: 'md' };
      }

      if (ext === 'txt' && session.plain) {
        // A file that came as text goes back as it came: its line endings, its encoding, its empty lines.
        const text = plainWords(session.plain, writePlainDocument(whole(), { exact: true }));
        writeWhole(target, plainBytes(session.plain, text));
        session.plain = { ...session.plain, text };
        return { path: target, format: ext };
      }

      writeWhole(target, ext === 'txt' ? writePlainDocument(whole()) : writeHtmlDocument(whole()), 'utf8');
      return { path: target, format: ext };
    }

    // What it can write, so the sentence ends somewhere useful rather than
    // leaving a person to guess which format to try next.
    const can = EXPORTS[session.kind] || [];
    const native = { doc: '.docx', sheet: '.xlsx', deck: '.pptx' }[session.kind];
    throw new Error(
      `Rutba Office cannot write ${ext ? ext.toUpperCase() : path.basename(target)} yet. Use Save as to write ${native}` +
        (can.length ? ` or ${can.map((e) => `.${e}`).join(', ')}.` : '.')
    );
  }
}
