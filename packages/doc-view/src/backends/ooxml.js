/**
 * OOXML backend — Workspace's `.docx`.
 *
 * Nearly a pass-through, because `@rutba/ooxml`'s `Document` was already shaped
 * around paragraphs and runs. That is the point: the port was extracted from
 * working code rather than designed in the abstract, so it fits.
 *
 * This is the ONLY file in `@rutba/doc-view` that imports `@rutba/ooxml`. Mail
 * imports the HTML backend instead and never pulls the format layer in.
 */
import { Document, withToggle, hasToggle, langElement, themeColourHex, esc, unesc, STANDARD_PARAGRAPH_STYLES, parseSection, splitFormatChange, joinFormatChange, withFormatChange, formatChangeOf, splitParagraphChange, joinParagraphChange, withParagraphChange, attrs as parseAttrs, readBidi, parseRuns, renderRuns } from '@rutba/ooxml';
import { parseChartXml, parseShapeXml, buildChart, buildShape, svgDataUri, scene } from '@rutba/drawing';
import { ommlToMathml, ommlToLinear, ommlInfo, asciiLinear } from '@rutba/ooxml/math';
import { mergeToDocument, mergeMessages } from '@rutba/ooxml/mailmerge-run';
import { DocView } from '../view.js';
import { sliceRuns } from '../positions.js';
import { readControl, withControlValue, withControlProps, withControlPicture } from '@rutba/ooxml/forms';
import { portableParagraph, fitParagraph } from '@rutba/ooxml/blocks';

export class OoxmlBackend {
  constructor(doc) { this.doc = doc; }

  static open(buf) { return new OoxmlBackend(Document.open(buf)); }

  // The editor's paragraph index is the EDIT address space — every editable
  // paragraph in document order, table-cell paragraphs included, each block
  // carrying the `container` key of the cell it lives in (null for prose).
  // `Document.paragraphs()` still exists for prose-only callers; the editor
  // stopped being one the day a caret could enter a table.
  paragraphCount() { return this.doc.editParagraphCount(); }
  paragraph(index) { return withDrawingsPainted(this.doc.editParagraph(index)); }

  setParagraphRuns(index, runs) { this.doc.setEditParagraphRuns(index, runs); return this; }
  splitParagraph(index, runIndex, offset) { this.doc.splitEditParagraph(index, runIndex, offset); return this; }
  mergeWithNext(index) { this.doc.mergeEditWithNext(index); return this; }
  /** The mark between paragraph `index` and the next taken away: one paragraph, with the next one's properties — the mark that is left held them. */
  joinParagraphMark(index) { if (!this.doc.joinParagraphMark(index)) this.doc.mergeEditWithNext(index); return this; }
  removeParagraph(index) { this.doc.removeEditParagraph(index); return this; }
  insertParagraphAfter(index, runs, opts) { this.doc.insertEditParagraphAfter(index, runs, opts); return this; }

  /** Insert a fresh table after a body paragraph — the ribbon's Insert table. */
  insertTable(index, rows, cols) { this.doc.insertTableAfter(index, rows, cols); return this; }
  /** Insert a picture as its own paragraph — the ribbon's Insert picture. */
  insertImage(index, spec) { this.doc.insertImageParagraph(index, spec); return this; }
  insertSignatureLine(index, spec) { this.doc.insertSignatureLineParagraph(index, spec); return this; }
  insertObject(index, spec) { this.doc.insertObjectParagraph(index, spec); return this; }
  sortParagraphs(from, to, options) { this.doc.sortParagraphs(from, to, options); return this; }
  /** `xmlns:m` on the document, before an equation is written into it. */
  ensureMathNamespace() { this.doc.ensureMathNamespace(); return this; }
  removeImage(index, image) { this.doc.removeImage(index, image); return this; }
  setImageLayout(index, image, spec) { this.doc.setImageLayout(index, image, spec); return this; }
  setImageSize(index, image, spec) { this.doc.setImageSize(index, image, spec); return this; }
  /** Insert → 3D Models: the model's .glb, and its picture drawn again at a view — see document.js. */
  model3dSource(index, image) { return this.doc.model3dSource(index, image); }
  prepareModel3d(index, image) { this.doc.prepareModel3d(index, image); return this; }
  pictureSource(index, image) { return this.doc.pictureSource(index, image); }
  preparePicture(index, image) { this.doc.preparePicture(index, image); return this; }
  replacePicture(index, image, spec) { this.doc.replacePicture(index, image, spec); return this; }
  setModel3dView(index, image, spec) { this.doc.setModel3dView(index, image, spec); return this; }
  /** Layout → Hyphenation: the document's settings — see document.js. */
  hyphenation() { return this.doc.hyphenation(); }
  /** Before a settings edit: its undo is to put settings.xml back too. */
  prepareHyphenation() { this.doc.willEditPart('word/settings.xml'); return this; }
  setHyphenation(spec) { this.doc.setHyphenation(spec); return this; }
  /** Floating drawings: text boxes, Arrange, groups — see document.js. */
  drawings() { return this.doc.drawings(); }
  insertTextBox(index, spec) { return this.doc.insertTextBox(index, spec); }
  insertInk(index, strokes) { return this.doc.insertInk(index, strokes); }
  /** Forms: new fields' XML, a field read for the page, a picture's run, a placeholder kept in the glossary, see document.js. */
  newControlXml(kind, props) { return this.doc.newControlXml(kind, props); }
  newLegacyFieldXml(kind, props) { return this.doc.newLegacyFieldXml(kind, props); }
  controlView(xml) { return this.doc.controlView(xml); }
  pictureRunXml(spec) { return this.doc.pictureRunXml(spec); }
  addGlossaryPlaceholder(text) { return this.doc.addGlossaryPlaceholder(text); }
  /** A field filled: its new XML, an emptied one showing the placeholder its glossary keeps. */
  controlWithValue(xml, value) { return withControlValue(xml, value, { placeholder: this.doc.controlView(xml).placeholder }); }
  /** A picture control holding a picture: `{ data, contentType, widthPx, heightPx }`. */
  controlWithPicture(xml, picture) {
    const c = readControl(xml);
    if (c.noEdit) throw new Error('This content control cannot be edited: its contents are locked.');
    return withControlPicture(xml, this.doc.pictureRunXml({ ...picture, name: c.title || 'Picture' }));
  }
  /** Properties: a placeholder of one's own is kept in the glossary, as Word keeps it. */
  controlWithProps(xml, props = {}) {
    const c = readControl(xml);
    const own = { ...props };
    if (!c.legacy && props.placeholder != null && props.placeholder !== '') {
      if (props.placeholder !== this.doc.controlView(xml).placeholder) own.docPart = this.doc.addGlossaryPlaceholder(props.placeholder);
      else delete own.placeholder;
    }
    return withControlProps(xml, own);
  }
  insertFloatingShape(index, spec) { return this.doc.insertFloatingShape(index, spec); }
  insertDiagram(index, spec) { return this.doc.insertDiagram(index, spec); }
  textBoxBlocks(id) { return this.doc.textBoxBlocks(id); }
  updateDrawing(id, patch) { this.doc.updateDrawing(id, patch); return this; }
  orderDrawings(ids, how) { this.doc.orderDrawings(ids, how); return this; }
  moveDrawing(id, toIndex) { this.doc.moveDrawing(id, toIndex); return this; }
  removeDrawing(id, opts) { this.doc.removeDrawing(id, opts); return this; }
  groupDrawings(ids, opts) { return this.doc.groupDrawings(ids, opts); }
  ungroupDrawing(id, opts) { return this.doc.ungroupDrawing(id, opts); }
  /** A chart after a table, its data literal in the part; a preset shape. */
  insertChartAfterTable(tableStart, spec) { this.doc.insertChartAfterTable(tableStart, spec); return this; }
  insertShapeParagraph(index, spec) { this.doc.insertShapeParagraph(index, spec); return this; }
  /** Orientation, paper size and margins — the Layout tab. */
  setPageSetup(spec) { this.doc.setPageSetup(spec); return this; }
  /** Mint a link token for a URL — a relationship plus wrapper attributes. */
  makeLink(url) { return this.doc.makeLink(url); }
  /** What a link token points at, for the toolbar and the painter. */
  linkTarget(token) { return this.doc.linkTarget(token); }

  // ---- building blocks: Insert → Quick Parts --------------------------------
  /** Paragraph `index` as a building block keeps it — see blocks.js. */
  portableParagraph(index) {
    const p = this.doc.editParagraph(index);
    return p ? portableParagraph(p.xml, { linkTarget: (rId) => this.doc.linkTarget(`r:id="${rId}"`) }) : null;
  }
  /** Runs — the selected words of one paragraph — as a paragraph a block keeps. */
  portableRuns(runs) {
    return portableParagraph('<w:p>' + renderRuns(runs) + '</w:p>', { linkTarget: (rId) => this.doc.linkTarget(`r:id="${rId}"`) });
  }
  /** A kept paragraph's runs, for words put in at the caret. */
  runsOfXml(xml) { return parseRuns(String(xml)); }
  /** A kept paragraph with each of its runs marked as put in — what tracking makes of it. */
  markInserted(xml, meta) {
    const pPr = /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/.exec(String(xml))?.[0] ?? '';
    return '<w:p>' + pPr + renderRuns(parseRuns(String(xml)).map((r) => ({ ...r, ins: meta }))) + '</w:p>';
  }
  /**
   * Kept paragraphs put in after paragraph `index` (-1: before the first),
   * fitted to this document first: a style or a list it has no definition
   * for is taken off them.
   */
  insertParagraphsXml(index, xmls, options) {
    const styles = new Set(Object.keys(this.doc.paragraphStyles() || {}));
    const charStyles = new Set(Object.keys(this.doc.characterStyles() || {}));
    const numIds = new Set(Object.keys(this.doc.numberingDefs() || {}));
    return this.doc.insertParagraphsXml(index, xmls.map((x) => fitParagraph(x, { styles, charStyles, numIds })), options);
  }
  // ---- a paste with its formatting: office-formats/html-paste.js -------------
  addPicture(bytes, contentType, ext) { return this.doc.addPicture(bytes, contentType, ext); }
  addLinks(urls) { return this.doc.addLinks(urls); }
  addNumbering(write) { this.doc.addNumbering(write); return this; }
  headingStyleId(n, fallback) { return this.doc.headingStyleId(n, fallback); }
  nextDrawingId() { return this.doc._nextDrawingId(); }
  textRoom() { return this.doc.textRoom(); }
  /** The part of a paragraph's runs from one text offset to another, for a copy: office-formats/own-copy.js. */
  sliceRuns(runs, from, to) { return sliceRuns(runs, from, to); }
  insertBlocksXml(index, xml, options) { return this.doc.insertBlocksXml(index, xml, options); }
  /** A paragraph for each of `lines`, like `xml` with the line for its word `mark`, or `blank` where the line is empty. */
  linesLike(xml, mark, lines, blank) {
    // Word's own id of a paragraph is for one paragraph only.
    const [like, none] = [xml, blank].map((one) => one.replace(/^<w:p\b[^>]*>/, (open) => open.replace(/\s[\w]+:(?:paraId|textId)="[^"]*"/g, '')));
    const runs = parseRuns(like);
    const first = like.search(/<w:(?:r|ins|hyperlink)\b(?![^>]*\/>)/);
    const start = like.indexOf('</w:pPr>') >= 0 ? like.indexOf('</w:pPr>') + 8 : first;
    return lines.map((line) => (line === '' ? none
      : like.slice(0, start) + renderRuns(runs.map((r) => (r.text === mark ? { ...r, text: line } : r))) + '</w:p>')).join('');
  }
  /** Does this paragraph end a section? It then cannot be put away. */
  endsSection(index) { return /<w:sectPr\b/.test(this.doc.editParagraph(index)?.pPr ?? ''); }
  /** Append a row to the table whose container key starts `t<tableStart>`. */
  appendTableRow(tableStart) { this.doc.appendTableRow(tableStart); return this; }
  /** Restructure an existing table — the contextual Table tab. */
  insertTableRow(tableStart, rowIndex, where) { this.doc.insertTableRow(tableStart, rowIndex, where); return this; }
  deleteTableRow(tableStart, rowIndex) { this.doc.deleteTableRow(tableStart, rowIndex); return this; }
  insertTableColumn(tableStart, cellIndex, where) { this.doc.insertTableColumn(tableStart, cellIndex, where); return this; }
  deleteTableColumn(tableStart, cellIndex) { this.doc.deleteTableColumn(tableStart, cellIndex); return this; }
  deleteTable(tableStart) { this.doc.deleteTable(tableStart); return this; }
  mergeTableCellRight(tableStart, rowIndex, cellIndex) { this.doc.mergeTableCellRight(tableStart, rowIndex, cellIndex); return this; }
  mergeTableCells(tableStart, r1, c1, r2, c2) { this.doc.mergeTableCells(tableStart, r1, c1, r2, c2); return this; }
  splitTableCell(tableStart, rowIndex, cellIndex) { this.doc.splitTableCell(tableStart, rowIndex, cellIndex); return this; }
  setTableColumnWidth(tableStart, cellIndex, twips) { this.doc.setTableColumnWidth(tableStart, cellIndex, twips); return this; }
  setTableColumnWidths(tableStart, widths) { this.doc.setTableColumnWidths(tableStart, widths); return this; }
  setTableRowHeight(tableStart, rowIndex, twips) { this.doc.setTableRowHeight(tableStart, rowIndex, twips); return this; }
  setTableDirection(tableStart, rtl) { this.doc.setTableDirection(tableStart, rtl); return this; }
  setTableHeaderRows(tableStart, count) { this.doc.setTableHeaderRows(tableStart, count); return this; }
  setTableCellVAlign(tableStart, rowIndex, cellIndex, v) { this.doc.setTableCellVAlign(tableStart, rowIndex, cellIndex, v); return this; }
  setTableCellShading(tableStart, rowIndex, cellIndex, fill) { this.doc.setTableCellShading(tableStart, rowIndex, cellIndex, fill); return this; }
  setTableStyle(tableStart, styleId) { this.doc.setTableStyle(tableStart, styleId); return this; }
  sortTableRows(tableStart, cellIndex, options) { this.doc.sortTableRows(tableStart, cellIndex, options); return this; }
  tableToText(tableStart, separator) { this.doc.tableToText(tableStart, separator); return this; }
  splitTable(tableStart, rowIndex) { this.doc.splitTable(tableStart, rowIndex); return this; }
  setTableAlign(tableStart, align) { this.doc.setTableAlign(tableStart, align); return this; }
  setTableAltText(tableStart, alt) { this.doc.setTableAltText(tableStart, alt); return this; }
  setTableWidth(tableStart, width) { this.doc.setTableWidth(tableStart, width); return this; }
  setTableRowCantSplit(tableStart, rowIndex, on) { this.doc.setTableRowCantSplit(tableStart, rowIndex, on); return this; }
  insertTableFormula(tableStart, rowIndex, cellIndex, formula, format) { this.doc.insertTableFormula(tableStart, rowIndex, cellIndex, formula, format); return this; }
  updateTableFormulas() { return this.doc.updateTableFormulas(); }
  splitTableCellInto(tableStart, rowIndex, cellIndex, options) { this.doc.splitTableCellInto(tableStart, rowIndex, cellIndex, options); return this; }
  eraseTableLine(tableStart, rowIndex, cellIndex, side) { this.doc.eraseTableLine(tableStart, rowIndex, cellIndex, side); return this; }
  setTableCellMargins(tableStart, margins) { this.doc.setTableCellMargins(tableStart, margins); return this; }
  setTableCellDirection(tableStart, rowIndex, cellIndex, dir) { this.doc.setTableCellDirection(tableStart, rowIndex, cellIndex, dir); return this; }
  setTableAutoFit(tableStart, mode) { this.doc.setTableAutoFit(tableStart, mode); return this; }
  textToTable(from, to, separator) { this.doc.textToTable(from, to, separator); return this; }
  setTableCellBorders(tableStart, rowIndex, cellIndex, sides) { this.doc.setTableCellBorders(tableStart, rowIndex, cellIndex, sides); return this; }
  setTableLook(tableStart, flags) { this.doc.setTableLook(tableStart, flags); return this; }

  /**
   * Formatting is a verbatim `<w:rPr>` edit — fonts and colours ride along.
   * The editor's tag vocabulary is its own; only this file knows that its
   * `s` is stored as `<w:strike>` (never to be confused with `w:dstrike`,
   * which rides through untouched like every unmodelled property).
   */
  toggleRunFormat(rPr, tag, on) {
    const docxTag = { b: 'b', i: 'i', u: 'u', s: 'strike' }[tag];
    if (!docxTag) throw new Error('unknown format: ' + tag);
    return withToggle(rPr, docxTag, on);
  }

  /**
   * Set or clear a VALUE run property — font family, size (points) or colour.
   *
   * The counterpart to `toggleRunFormat` for the properties that carry a value
   * rather than being on/off. A non-null value writes the docx element; `null`
   * strips it. Everything else in `<w:rPr>` is preserved exactly, the same way
   * the toggles preserve fonts and colours around them.
   */
  setRunProp(rPr, prop, value) {
    // Glow is the one property whose write depends on the FILE, not just the
    // run: it needs its own namespace declared once, either on the element
    // itself or, when the document already carries it, not at all.
    // A tracked change's record of before stays as it was, last in the rPr.
    const { own, change } = splitFormatChange(rPr);
    return joinFormatChange(withRunProp(own, prop, value, prop === 'glow' ? this._declaresW14() : false), change);
  }

  /**
   * Review → Track Changes: `after` recorded as a change of formatting from
   * `before` (a `w:rPrChange`), and what a run's change says it was.
   */
  withFormatChange(before, after, meta) { return withFormatChange(before, after, meta); }

  /** A run's change of formatting: who, when, and how it looked before — the toggles and the values. */
  formatChangeOf(rPr) {
    const change = formatChangeOf(rPr);
    if (!change) return null;
    const was = change.rPr;
    const look = this.readRunProps(was);
    return {
      id: change.id, author: change.author, date: change.date,
      was: {
        bold: hasToggle(was, 'b'), italic: hasToggle(was, 'i'), underline: hasToggle(was, 'u'), strike: hasToggle(was, 'strike'),
        ...Object.fromEntries(['fontName', 'fontSize', 'fontColour', 'highlight', 'vertAlign'].filter((k) => look[k] != null).map((k) => [k, look[k]])),
      },
    };
  }

  /** Whether `<w:document>` already declares xmlns:w14 — glow can then ride bare. */
  _declaresW14() {
    const open = /<w:document\b[^>]*>/.exec(this.doc.xml || '');
    return Boolean(open && /\bxmlns:w14=/.test(open[0]));
  }

  /** Read family/size/colour back off an rPr — the toolbar's caret state. */
  readRunProps(rPr) {
    // How the run looks now: a tracked change's record of before is not it.
    rPr = splitFormatChange(rPr).own;
    if (typeof this.doc.themeFonts !== 'function') return readRunProps(rPr, null);
    return readRunProps(rPr, { ...this.doc.themeFonts(), colours: typeof this.doc.themeColours === 'function' ? this.doc.themeColours() : null });
  }

  /**
   * An equation run as a painter wants it: MathML for the page, the linear
   * form for the editor and a plain printout, and the display equation's
   * justification. Read once per distinct equation — every frame renders
   * every block, and an equation's XML does not change under a keystroke
   * beside it.
   */
  mathView(math) { return mathViewOf(math); }

  /**
   * Read a paragraph's alignment, left indentation and named style — the
   * paragraph-level counterpart of `readRunProps`. Alignment comes back in the
   * editor's neutral vocabulary ('left'|'center'|'right'|'justify'), never the
   * docx spelling, so the format-free view above never has to learn that
   * justify is stored as "both". Indentation is in twips (1/20 point), the unit
   * the port speaks. `style` is the `<w:pStyle>` id, or null for a paragraph
   * riding the document default.
   */
  getParagraphProps(index) {
    const p = this.doc.editParagraph(index);
    if (!p) return null;
    // As formatted now: a tracked change's record of before is not it.
    const props = readParagraphProps(splitParagraphChange(p.pPr).own);
    // List membership is a paragraph property too, but its VOCABULARY is neutral
    // ('bullet'|'number'|null) rather than the numId a docx stores: the numId is
    // meaningless outside this file, and classifying it here means the view — and
    // an HTML backend supplying the same shape for an `<ol>`/`<ul>` — never has to
    // learn that a bullet is a numbering definition whose level-0 numFmt is
    // "bullet". Anything that is not a bullet counts as a number.
    props.listType = this._listTypeOf(p.numbering);
    // And how deep in its list it sits — 0 at the top — for Increase indent to move.
    props.listLevel = p.numbering ? Number(p.numbering.level) || 0 : null;
    return props;
  }

  /** A paragraph's `numbering:{numId,level}` -> 'bullet' | 'number' | null. */
  _listTypeOf(numbering) {
    if (!numbering) return null;
    const defs = typeof this.doc.numberingDefs === 'function' ? this.doc.numberingDefs() : null;
    const levels = defs ? defs[numbering.numId] : null;
    const format = levels ? (levels[numbering.level]?.format ?? levels[0]?.format) : null;
    return format === 'bullet' ? 'bullet' : 'number';
  }

  /**
   * Set or clear ONE paragraph property — alignment or left indentation — by
   * splicing `<w:jc>`/`<w:ind>` into the paragraph's `<w:pPr>`. The paragraph
   * counterpart of `setRunProp`: every other pPr child (numbering, style,
   * spacing) is preserved, an emptied pPr collapses to nothing, and the runs are
   * spliced back verbatim so formatting a paragraph never rewrites a run.
   *
   *   prop 'align'          value 'left'|'center'|'right'|'justify' or null to clear
   *   prop 'indentTwips'    value a twip count (0 or null clears)
   *   prop 'style'          value a paragraph style id from the document's own
   *                         catalogue, or null to clear back to the default
   *   prop 'lineSpacing'    value a multiplier (1, 1.15, 1.5, 2…), null clears
   *   prop 'spaceBeforePts' value points of space above, null clears
   *   prop 'spaceAfterPts'  value points of space below, null clears
   *   prop 'pageBreakBefore' true starts the paragraph on a fresh page, falsy clears
   *   prop 'dropCap'         { kind: 'drop'|'margin', lines } frames the paragraph
   *                         as a drop cap's letter; null clears the frame
   *   prop 'leftTwips'      an explicit left indent, zero included; null clears
   *   prop 'firstLineTwips' a first-line indent (clears a hanging one); null clears
   *   prop 'hangingTwips'   a hanging indent (clears a first-line one); null clears
   *   prop 'rightTwips'     a right indent; null clears
   *   prop 'tabs'           the paragraph's own stops, [{ align, posTwips, leader }];
   *                         an empty list or null removes them
   */
  setParagraphProp(index, prop, value) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (prop === 'style' && value != null) {
      // Validate FIRST — a refused id must not leave a new part behind. The
      // catalogue offers the standard set when the file has no styles part,
      // so a standard id passes here and the ensure below gives it somewhere
      // to point; an unknown id refuses before anything is written.
      if (!this.paragraphStyleCatalogue().some((s) => s.id === value)) {
        // Writing a pStyle the file cannot resolve would be a dangling reference
        // dressed up as formatting — Word shows nothing and so would we. The
        // ribbon never offers one (its dropdown is built FROM the catalogue), so
        // arriving here means a programmatic action got the id wrong: refuse
        // loudly rather than store it silently.
        throw new Error('this document has no paragraph style "' + value + '"');
      }
      // A document with NO styles part gets the standard catalogue written in
      // now, so the Heading a person just picked has somewhere to point —
      // this is how a legacy blank document reaches a heading at all. A file
      // WITH a styles part is never touched here.
      if (typeof this.doc.ensureParagraphStyles === 'function' && this.doc.ensureParagraphStyles()) this.stylesWritten = true;
      // A built-in style the file has a styles part for but has not used yet
      // (Heading 1 in a file with only Normal) is written in now, as Word
      // writes a latent style in the first time it is applied: one style
      // element added, the rest of the file's own catalogue left as it was.
      if (!(value in (this.doc.paragraphStyles() || {})) && typeof this.doc.modifyStyle === 'function') {
        this.doc.willEditPart?.('word/styles.xml');
        this.doc.modifyStyle(value, {});
        this.stylesWritten = true;
      }
    }
    return this._replaceOwnPPr(p, (own) => withParagraphProp(own, prop, value));
  }

  /**
   * The named styles a person can PICK — every paragraph style the document's
   * `word/styles.xml` resolves, as `{ id, name }` in the file's own order. The
   * ribbon's Style dropdown is built from this, which is what keeps it honest:
   * a document with no styles part yields an empty list and the dropdown is
   * simply absent (the no-dead-controls rule), never a menu of styles the file
   * could not resolve. `*default*` is docstyles' synthetic entry for a
   * paragraph with no pStyle — an implementation detail, not a pickable style,
   * so it is filtered here rather than taught to the view.
   */
  paragraphStyleCatalogue() {
    const resolved = this.doc.paragraphStyles();
    const own = Object.keys(resolved)
      .filter((id) => id !== '*default*')
      .map((id) => ({ id, name: resolved[id].name ?? id }));
    // A file with no styles part offers the STANDARD set instead of nothing:
    // picking one writes the catalogue into the file (see setParagraphProp),
    // so these are honest controls, not dead ones — the pick both creates the
    // style and applies it.
    if (!own.length) return STANDARD_PARAGRAPH_STYLES.map((s) => ({ ...s }));
    // Word's built-in styles the file has not defined yet (a styles part with
    // only Normal, say) are offered after its own, as Word offers its latent
    // styles: picking one writes it in (setParagraphProp). One the file
    // already has under another id, by its name, is not offered twice.
    const ids = new Set(own.map((s) => s.id));
    const names = new Set(own.map((s) => String(s.name).toLowerCase()));
    const latent = STANDARD_PARAGRAPH_STYLES
      .filter((s) => !ids.has(s.id) && !names.has(String(s.name).toLowerCase()))
      .map((s) => ({ ...s, latent: true }));
    return [...own, ...latent];
  }

  /**
   * Make a paragraph a bulleted or numbered list, or take it out of a list.
   *
   * The paragraph sibling of `setParagraphProp`, for the one paragraph property
   * that needs the rest of the document: a list item points at a numbering
   * definition, so `'bullet'`/`'number'` first asks `@rutba/ooxml` to ensure the
   * matching definition exists (reusing one if the file already has it), then
   * splices `<w:numPr>` into `<w:pPr>` at level 0. `null` drops the `<w:numPr>`
   * again. Every other pPr child and all the runs ride through untouched, exactly
   * as alignment and indentation do.
   */
  setParagraphList(index, listType) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    let numId = null;
    if (listType && typeof listType === 'object') {
      // A list of one's own, defined already (Define New Multilevel List);
      // a paragraph whose style is linked to it is numbered by its style, at its level.
      numId = String(listType.numId);
      if (this.doc.styleNumbering?.()[p.style ?? '']?.numId === numId) return this._replaceOwnPPr(p, (own) => withNumPr(own, null));
    } else if (listType == null) {
      // A heading numbered by its style comes out of the list as Word takes it out: numId 0.
      const styled = this.doc.styleNumbering?.()[p.style ?? ''];
      if (styled) return this._replaceOwnPPr(p, (own) => withNumPr(own, 0));
    } else {
      if (['bullet', 'number', 'outline'].includes(listType)) {
        const ids = this.doc.ensureListNumbering();
        numId = listType === 'bullet' ? ids.bullet : listType === 'outline' ? ids.outline : ids.number;
      } else {
        // Home → Multilevel List's library: "1) a) i)", "I. A. 1.", "Article I.".
        numId = this.doc.ensureListDefinition(listType);
      }
    }
    return this._replaceOwnPPr(p, (own) => withNumPr(own, numId));
  }

  /** Define New Multilevel List: the definition written, its numId back — see `Document.defineList`. */
  defineList(spec) {
    return this.doc.defineList(spec);
  }

  /**
   * A list paragraph's level — its `<w:ilvl>`, 0 to 8 — deeper or
   * shallower, the list itself unchanged. A paragraph in no list is left
   * alone; the view moves its indent instead.
   */
  setParagraphListLevel(index, level) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (!p.numbering) return this;
    const lvl = Math.max(0, Math.min(8, Math.round(Number(level) || 0)));
    return this._replaceOwnPPr(p, (own) => withNumPr(own, p.numbering.numId, lvl));
  }

  /**
   * Splice a rebuilt `<w:pPr>` back into a paragraph, preserving its opening tag
   * and its runs. A self-closing `<w:p/>` has no place to hang a pPr, so it is
   * opened up first; the normal path keeps everything after the old pPr — the
   * runs — exactly as it was.
   */
  /** `edit` applied to the paragraph's own properties, a tracked change of them kept as it was, last. */
  _replaceOwnPPr(p, edit) {
    const { own, change } = splitParagraphChange(p.pPr ?? null);
    return this._replacePPr(p, joinParagraphChange(edit(own), change));
  }

  /**
   * Review → Track Changes: whether paragraph `index`'s mark was put in or
   * taken out while tracking — `{ ins, del }`, each `{ id, author, date }`
   * or null — read off the self-closing `w:ins`/`w:del` Word writes first in
   * the mark's own `w:rPr`.
   */
  paragraphMark(index) {
    const p = this.doc.editParagraph(index);
    const own = splitParagraphChange(p?.pPr ?? null).own || '';
    const rPr = MARK_RPR_RE.exec(own)?.[0] ?? '';
    const read = (tag) => {
      const m = new RegExp('<w:' + tag + '\\b([^>]*)\\/>').exec(rPr);
      if (!m) return null;
      const a = parseAttrs(m[1]);
      return { id: a['w:id'] ?? '0', author: a['w:author'] ? unesc(a['w:author']) : '', date: a['w:date'] ?? null };
    };
    return { ins: read('ins'), del: read('del') };
  }

  /** Paragraph `index`'s mark recorded as put in or taken out (`kind` 'ins' or 'del') under `meta` — or, with no meta, that record taken off. */
  setParagraphMark(index, kind, meta) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    if (kind !== 'ins' && kind !== 'del') throw new Error('a paragraph mark is put in (ins) or taken out (del)');
    return this._replaceOwnPPr(p, (own) => withMarkRecord(own, kind, meta));
  }

  /** A paragraph's properties as the file has them — what Track Changes records a change from. */
  paragraphPPr(index) { return this.doc.editParagraph(index)?.pPr ?? null; }

  /** A paragraph given another's properties outright (its tracked change kept) — Sort moves them with the words. */
  setParagraphPPr(index, pPr) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    return this._replaceOwnPPr(p, () => splitParagraphChange(pPr).own);
  }

  /**
   * Review → Track Changes: paragraph `index` formatted since it had
   * `before` — recorded as Word records it, a `w:pPrChange` holding what it had.
   */
  recordParagraphChange(index, before, meta) {
    const p = this.doc.editParagraph(index);
    if (!p) throw new Error('no paragraph at index ' + index);
    return this._replacePPr(p, withParagraphChange(before, p.pPr ?? null, meta));
  }

  _replacePPr(p, nextPPr) {
    if (nextPPr === (p.pPr ?? null)) return this;   // nothing actually changed
    const selfClosing = /^<w:p\b[^>]*\/>$/.test(p.xml);
    const openTag = selfClosing ? p.open.replace(/\/>$/, '>') : p.open;
    const tail = selfClosing ? '</w:p>' : p.xml.slice(p.open.length + (p.pPr ? p.pPr.length : 0));
    this.doc._spliceBody(p.start, p.end, openTag + (nextPPr ?? '') + tail);
    return this;
  }

  setContentControlText(tag, value) { this.doc.setContentControlText(tag, value); return this; }
  contentControls() { return this.doc.contentControls(); }

  /** The body in document order, so a table appears where the author put it. */
  blocks() { return this.doc.blocks(); }
  /** Page size and margins, so the editor can draw a page rather than a ribbon. */
  section() { return this.doc.section(); }
  /** The page colour, set or cleared, as Word keeps it. */
  setPageColour(colour) { return this.doc.setPageColour(colour); }
  /** The page borders, set or cleared, in the section as Word keeps them. */
  setPageBorders(borders) { return this.doc.setPageBorders(borders); }
  /** Line numbering, set or cleared, in the section as Word keeps it. */
  setLineNumbers(spec) { return this.doc.setLineNumbers(spec); }
  /** Headers and footers, by reference type — pagination gives them a home. */
  headerFooters() { return this.doc.headerFooters(); }
  /** The document's comments, anchored to edit-space paragraphs. */
  comments() { return this.doc.comments(); }
  registerCommentUndo() { this.doc.registerCommentUndo(); return this; }
  addComment(index, spec) { this.doc.addComment(index, spec); return this; }
  deleteComments(ids) { return this.doc.deleteComments(ids); }
  /** Bookmark spans — Word's older, position-based, name-per-span anchor. */
  bookmarks() { return this.doc.bookmarks(); }
  addBookmark(name, from, to) { return this.doc.addBookmark(name, from, to, { edit: true }); }
  removeBookmark(name) { return this.doc.removeBookmark(name); }
  /** Simple fields — REF, PAGE, DATE and the rest of `<w:fldSimple>`. */
  fields() { return this.doc.fields(); }
  /** References → Update Fields: every REF refreshed, every SEQ renumbered. */
  refreshRefFields() { return this.doc.refreshRefFields(); }
  /** Insert → Captions → Insert Caption: a labelled, numbered paragraph. */
  addCaption(spec) { return this.doc.addCaption({ ...spec, edit: true }); }
  /** References → Table of Contents: a real field built from the headings. */
  insertTableOfContents(spec) { return this.doc.insertTableOfContents({ ...spec, edit: true }); }
  headingLevel(styleId) { return this.doc.headingLevel(styleId); }
  /** References → Update Table: the entries rebuilt, the field kept. */
  updateTableOfContents(spec) { return this.doc.updateTableOfContents(spec); }
  /** References → Remove Table of Contents. */
  removeTableOfContents() { return this.doc.removeTableOfContents(); }
  /** Mailings: the merge settings.xml keeps, read and written as Word keeps them. */
  mailMerge() { return this.doc.mailMerge(); }
  setMailMerge(spec) { this.doc.setMailMerge(spec); return this; }
  /** Edit Recipient List's ticks and sort, kept in a part of the suite's own — see document.js. */
  mergeRecipients() { return this.doc.mergeRecipients(); }
  setMergeRecipientsPart(spec) { this.doc.setMergeRecipientsPart(spec); return this; }
  /** Finish & Merge: a merged document, or a message per record. */
  mergeToDocument(source, order, opts) { return mergeToDocument(this.doc, source, order, opts); }
  mergeMessages(source, order, opts) { return mergeMessages(this.doc, source, order, opts); }
  /** Sections, in order — see `Document#sections` — each with its page as `section` gives one. */
  sections() { return this.doc.sections().map((s) => ({ ...s, geometry: parseSection(s.sectPrXml || '') })); }
  /** Envelopes and labels — see Document. */
  envelope() { return this.doc.envelope(); }
  addEnvelope(spec) { this.doc.addEnvelope(spec); return this; }
  setEnvelopeDocument(spec) { this.doc.setEnvelopeDocument(spec); return this; }
  setLabelSheet(spec) { this.doc.setLabelSheet(spec); return this; }
  updateLabels() { return this.doc.updateLabels(); }
  /** How many sections, cheaply: one per `w:sectPr`. */
  sectionCount() { return Math.max(1, (this.doc.xml.match(/<w:sectPr\b/g) || []).length); }
  /** The table of contents read back — entries, bookmarks, cached pages. */
  tableOfContents() { return this.doc.tableOfContents(); }
  hasTableOfContents() { return this.doc.hasTableOfContents(); }
  /** Review → Track Changes: recording on or off, `<w:trackRevisions/>` in settings.xml. */
  trackRevisions() { return this.doc.trackRevisions(); }
  setTrackRevisions(on) { return this.doc.setTrackRevisions(on); }
  /** Review → Restrict Editing: w:documentProtection and the regions anyone may edit. */
  documentProtection() { return this.doc.documentProtection(); }
  setDocumentProtection(spec) { return this.doc.setDocumentProtection(spec); }
  checkProtectionPassword(password) { return this.doc.checkProtectionPassword(password); }
  permissions() { return this.doc.permissions(); }
  addPermission(from, to, spec) { return this.doc.addPermission(from, to, spec); }
  removePermissions(from, to) { return this.doc.removePermissions(from, to); }
  nextTrackChangeId() { return this.doc.nextTrackChangeId(); }
  acceptParagraphChanges(index) { return this.doc.acceptParagraphChanges(index); }
  rejectParagraphChanges(index) { return this.doc.rejectParagraphChanges(index); }
  acceptAllChanges() { return this.doc.acceptAllChanges(); }
  /** Every tracked change in reading order, and one of them accepted or rejected by its id. */
  trackedChanges() { return this.doc.trackedChanges(); }
  resolveChange(id, keep) { return this.doc.resolveChange(id, keep); }
  // The headers, footers and notes Accept All and Reject All change, named before the edit for its undo.
  trackedStoryParts() { return this.doc.trackedStoryParts(); }
  willEditPart(name) { this.doc.willEditPart(name); return this; }
  rejectAllChanges() { return this.doc.rejectAllChanges(); }
  /** The default bands as an editing panel sees them, and their edit path. */
  bandInfo() { return this.doc.bandInfo(); }
  registerBandUndo(which) { this.doc.registerBandUndo(which); return this; }
  setBandText(which, lines) { this.doc.setBandText(which, lines); return this; }
  /** The watermark — words, colour, rotation — set, replaced or cleared, in the header as Word keeps it. */
  setWatermark(text, options) { this.doc.setWatermark(text, options); return this; }
  setPictureWatermark(data, options) { this.doc.setPictureWatermark(data, options); return this; }
  /** A part's bytes: a picture a header keeps, for the printout to draw. */
  partBytes(part) { return this.doc.pkg.has(part) ? this.doc.pkg.read(part) : null; }
  /** Paragraph styles resolved from styles.xml — flattened, CSS pixels. */
  paragraphStyles() { return this.doc.paragraphStyles(); }
  /**
   * Before Modify Style: the styles part made real (a file with none gets
   * the standard catalogue) and named for the edit's undo.
   */
  prepareStyleEdit() {
    this.doc.ensureParagraphStyles();
    this.doc.willEditPart('word/styles.xml');
    return this;
  }
  /** One paragraph style's font, size, bold, italic, colour and spacing changed in styles.xml. */
  modifyStyle(styleId, spec) { this.doc.modifyStyle(styleId, spec); return this; }
  /**
   * What a paragraph's own formatting says, as Modify Style's fields: the
   * run's face, size, colour, bold and italic, and the paragraph's spacing.
   * Only what is set on the words themselves is named; what they take from
   * their style is left out, so the style keeps it.
   */
  ownLook(index, rPr) {
    const look = {};
    const own = splitFormatChange(rPr || '').own || '';
    const r = this.readRunProps(own);
    if (r.fontName) look.fontName = r.fontName;
    if (r.fontSize) look.sizePt = r.fontSize;
    if (r.fontColour) look.colour = String(r.fontColour).replace(/^#/, '');
    for (const [tag, key] of [['b', 'bold'], ['i', 'italic']]) {
      const m = new RegExp('<w:' + tag + '(\\s[^>]*)?/>').exec(own);
      if (m) look[key] = !/\bw:val="(?:0|false|off)"/.test(m[1] || '');
    }
    const pp = this.getParagraphProps(index);
    if (pp?.spaceBeforePts != null) look.spaceBeforePt = pp.spaceBeforePts;
    if (pp?.spaceAfterPts != null) look.spaceAfterPt = pp.spaceAfterPts;
    return look;
  }
  /** Character styles by id — what a run's `w:rStyle` gives it. */
  characterStyles() { return this.doc.characterStyles(); }
  /** Footnotes and endnotes by id, displayed paragraphs each — see `Document.notes`. */
  notes() { return this.doc.notes(); }
  registerNoteUndo(kind) { return this.doc.registerNoteUndo(kind); }
  /** The note's words into the part; returns the id the reference must carry. */
  addNote(kind, text) { return this.doc.addNote(kind, text); }
  setNoteText(kind, id, text) { return this.doc.setNoteText(kind, id, text); }
  /** Numbering definitions: numId -> levels. Labels are the view's to count. */
  numberingDefs() { return this.doc.numberingDefs(); }

  /** One undo step: the main part as it stands. */
  snapshot() { return this.doc.snapshot(); }
  restore(state) { this.doc.restore(state); return this; }

  save() { return this.doc.save(); }
  modifiedParts() { return this.doc.modifiedParts(); }
}

export { Document };

// ---- value run properties: font family, size, colour -----------------------
//
// b/i/u are toggles, handled by `@rutba/ooxml`'s `withToggle`. Family, size and
// colour carry a VALUE, so their `<w:rPr>` editing lives here — in the one file
// allowed to know what a `.docx` run property looks like. Each is a
// self-contained element (`<w:rFonts/>`, `<w:sz/>`, `<w:color/>`) spliced into
// the run's `<w:rPr>` or lifted back out, with everything around it preserved
// verbatim, exactly as `withToggle` preserves everything around a toggle.

/** Points -> half-points, the unit a docx stores font size in. 12pt -> "24". */
const ptToHalfPoints = (pt) => String(Math.round(Number(pt) * 2));

/** docx colour: six hex digits, uppercase, no alpha, no leading '#'. */
function normaliseColour(hex) {
  const h = String(hex).replace(/^#/, '').trim().toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(h)) {
    throw new Error('colour must be #RRGGBB (six hex digits): ' + hex);
  }
  return h;
}

/**
 * The highlighter's palette is NAMED, not hex — `<w:highlight w:val="yellow"/>`
 * — and the names are the spec's ST_HighlightColor list, closed. Writing a name
 * Word cannot read would be a corrupt file dressed up as formatting, so an
 * unknown one refuses loudly. (`none` is the spec's clear; ours is `null`,
 * which strips the element rather than storing a no-op.)
 */
const HIGHLIGHT_NAMES = new Set([
  'black', 'blue', 'cyan', 'darkBlue', 'darkCyan', 'darkGray', 'darkGreen',
  'darkMagenta', 'darkRed', 'darkYellow', 'green', 'lightGray', 'magenta',
  'red', 'white', 'yellow',
]);
function normaliseHighlight(name) {
  const n = String(name).trim();
  if (!HIGHLIGHT_NAMES.has(n)) throw new Error('unknown highlight colour: ' + name);
  return n;
}

/**
 * Splice one self-contained element (matched by its tag) into an rPr, replace an
 * existing one, or remove it — preserving the rest. Mirrors `withToggle`'s
 * contract: an rPr left empty collapses back to `null`.
 */
function withElement(rPr, tag, element) {
  const one = new RegExp('<w:' + tag + '\\b[^>]*/?>');
  if (element === null) {
    if (!rPr) return null;
    const stripped = rPr.replace(new RegExp('<w:' + tag + '\\b[^>]*/?>', 'g'), '');
    return /<w:rPr\b[^>]*>\s*<\/w:rPr>/.test(stripped) ? null : stripped;
  }
  if (!rPr) return '<w:rPr>' + element + '</w:rPr>';
  if (/<w:rPr\b[^>]*\/>/.test(rPr)) return '<w:rPr>' + element + '</w:rPr>';
  if (one.test(rPr)) return rPr.replace(one, () => element);
  // A value element rides near the end of rPr; Word reads it there just as it
  // reads the toggles `withToggle` writes at the front.
  return rPr.replace('</w:rPr>', () => element + '</w:rPr>');
}

// ---- outline, shadow, glow: the text effects the "A" button turns on ------
//
// Outline and shadow are legacy toggle elements, bare (`<w:outline/>`), but
// unlike b/i/u/strike they sit at a fixed slot in the schema rather than at
// the front of rPr — Word puts them after the strike toggles and before the
// state and colour that follow, and a document that carries them out of
// order is still read, but is not what Word itself writes. Glow is newer
// (Word 2010's DrawingML-flavoured `w14:glow`) and rides at the very END of
// rPr regardless, because it is an extension element the older toggles know
// nothing about.

/** A slice of the `<w:rPr>` schema order — just enough to seat `outline` and
 * `shadow` correctly among the properties this file ever writes. */
const RPR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
  'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof',
  'vanish', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs',
  'highlight', 'u', 'effect', 'vertAlign', 'lang',
];
const rankOfRPr = (tag) => { const i = RPR_ORDER.indexOf(tag); return i === -1 ? RPR_ORDER.length : i; };

/** Insert `element` into an rPr's inner content at its schema slot — the rPr sibling of `insertOrdered`. */
function insertOrderedRPr(inner, tag, element) {
  const rank = rankOfRPr(tag);
  for (const child of pPrChildren(inner)) {
    if (rankOfRPr(child.tag) > rank) return inner.slice(0, child.start) + element + inner.slice(child.start);
  }
  return inner + element;
}

/**
 * Set or clear a bare toggle element (`outline`, `shadow`) at its schema slot
 * rather than at the front the way `withToggle` places b/i/u/strike. Any
 * `w14:glow` already on the run is held aside first and put back at the end,
 * so an outline or shadow added after a glow never lands past it.
 */
function withOrderedElement(rPr, tag, on, element) {
  if (!rPr) return on ? '<w:rPr>' + element + '</w:rPr>' : null;
  if (/<w:rPr\b[^>]*\/>/.test(rPr)) return on ? '<w:rPr>' + element + '</w:rPr>' : null;
  const open = /^<w:rPr\b[^>]*>/.exec(rPr)[0];
  let inner = rPr.slice(open.length, rPr.length - '</w:rPr>'.length);
  const glowMatch = /<w14:glow\b[^>]*(?:\/>|>[\s\S]*?<\/w14:glow>)/.exec(inner);
  const glowXml = glowMatch ? glowMatch[0] : '';
  if (glowMatch) inner = inner.slice(0, glowMatch.index) + inner.slice(glowMatch.index + glowMatch[0].length);
  inner = inner.replace(new RegExp('<w:' + tag + '\\b[^>]*/?>', 'g'), '');
  if (on) inner = insertOrderedRPr(inner, tag, element);
  const rebuilt = inner + glowXml;
  return rebuilt === '' ? null : open + rebuilt + '</w:rPr>';
}

/** `<w14:glow>` off an rPr: `{ colour: 'RRGGBB', radiusPt } | null`. A
 * `w14:schemeClr` glow (a theme colour, not RGB) reads with colour null and
 * the radius kept — we do not resolve theme colours here. */
function readGlow(rPr) {
  if (!rPr) return null;
  const el = /<w14:glow\b[^>]*(?:\/>|>[\s\S]*?<\/w14:glow>)/.exec(rPr);
  if (!el) return null;
  const rad = /\bw14:rad="(\d+)"/.exec(el[0]);
  if (!rad) return null;
  const srgb = /<w14:srgbClr\b[^>]*\bw14:val="([0-9A-Fa-f]{6})"/.exec(el[0]);
  return { colour: srgb ? srgb[1].toUpperCase() : null, radiusPt: Math.round((Number(rad[1]) / 12700) * 100) / 100 };
}

/** Write `<w14:glow>` — points to EMU (× 12700), the namespace declared
 * inline unless the document root already carries it. */
function glowElement(glow, declaresW14) {
  const nsAttr = declaresW14 ? '' : ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const rad = Math.round(Number(glow.radiusPt) * 12700);
  const colourEl = glow.colour ? '<w14:srgbClr w14:val="' + normaliseColour(glow.colour) + '"/>' : '';
  return '<w14:glow' + nsAttr + ' w14:rad="' + rad + '">' + colourEl + '</w14:glow>';
}

/** Set or clear the glow effect, always at the very end of rPr — the one
 * element in this file that is never given a schema-ordered slot, because
 * as a DrawingML extension it stands outside the WordprocessingML sequence
 * `RPR_ORDER` places everything else in. */
function withGlow(rPr, glow, declaresW14) {
  const existingRe = /<w14:glow\b[^>]*(?:\/>|>[\s\S]*?<\/w14:glow>)/g;
  if (!rPr || /<w:rPr\b[^>]*\/>/.test(rPr)) {
    return glow ? '<w:rPr>' + glowElement(glow, declaresW14) + '</w:rPr>' : (rPr ?? null);
  }
  const stripped = rPr.replace(existingRe, '');
  if (!glow) return /<w:rPr\b[^>]*>\s*<\/w:rPr>/.test(stripped) ? null : stripped;
  return stripped.replace('</w:rPr>', () => glowElement(glow, declaresW14) + '</w:rPr>');
}

/**
 * Set (or clear) the font family, keeping any other `<w:rFonts>` attributes —
 * an eastAsia face, a hint — that the run already carried. Word stores the Latin
 * family in three attributes (ascii/hAnsi/cs); all three follow the choice.
 */
function withFontName(rPr, name) {
  const FAMILY = ['w:ascii', 'w:hAnsi', 'w:cs'];
  const existing = /<w:rFonts\b([^>]*)\/>/.exec(rPr || '');

  if (name === null) {
    if (!existing) return rPr ?? null;
    let attrs = existing[1];
    for (const k of FAMILY) attrs = attrs.replace(new RegExp('\\s+' + k + '="[^"]*"'), '');
    const rebuilt = /\S/.test(attrs) ? '<w:rFonts' + attrs + '/>' : '';
    const stripped = rPr.replace(/<w:rFonts\b[^>]*\/>/, () => rebuilt);
    return /<w:rPr\b[^>]*>\s*<\/w:rPr>/.test(stripped) ? null : stripped;
  }

  const value = esc(String(name));
  if (existing) {
    let attrs = existing[1];
    for (const k of FAMILY) {
      const attrRe = new RegExp('\\s+' + k + '="[^"]*"');
      attrs = attrRe.test(attrs)
        ? attrs.replace(attrRe, () => ' ' + k + '="' + value + '"')
        : attrs + ' ' + k + '="' + value + '"';
    }
    return rPr.replace(/<w:rFonts\b[^>]*\/>/, () => '<w:rFonts' + attrs + '/>');
  }

  const element = '<w:rFonts w:ascii="' + value + '" w:hAnsi="' + value + '" w:cs="' + value + '"/>';
  if (!rPr) return '<w:rPr>' + element + '</w:rPr>';
  if (/<w:rPr\b[^>]*\/>/.test(rPr)) return '<w:rPr>' + element + '</w:rPr>';
  // rFonts belongs at the FRONT of rPr by the schema's ordering.
  return rPr.replace(/^(<w:rPr\b[^>]*>)/, (m, p1) => (p1 ?? '') + element);
}

// ---- the proofing language: Review → Language -----------------------------
//
// `<w:lang>`, its three script slots filled by `langElement` (ooxml/runs.js).

/** Set (or, with null, clear) the language a run is proofed in, as a BCP 47 tag ("fr-FR"). */
function withLang(rPr, tag) {
  const existing = /<w:lang\b([^>]*)\/>/.exec(rPr || '');
  const element = langElement(existing ? existing[1] : null, tag);
  return withOrderedElement(rPr, 'lang', element !== null, element ?? '');
}

/** Set or clear one value run property. `null` clears; anything else sets. */
function withRunProp(rPr, prop, value, declaresW14 = false) {
  if (prop === 'lang') return withLang(rPr, value == null ? null : value);
  // Review → Language's "Do not check spelling or grammar".
  if (prop === 'noProof') return withOrderedElement(rPr, 'noProof', Boolean(value), '<w:noProof/>');
  if (prop === 'outline') return withOrderedElement(rPr, 'outline', Boolean(value), '<w:outline/>');
  if (prop === 'shadow') return withOrderedElement(rPr, 'shadow', Boolean(value), '<w:shadow/>');
  if (prop === 'glow') return withGlow(rPr, value, declaresW14);
  if (prop === 'fontName') return withFontName(rPr, value == null ? null : value);
  if (prop === 'fontSize') {
    return withElement(rPr, 'sz', value == null ? null : '<w:sz w:val="' + ptToHalfPoints(value) + '"/>');
  }
  if (prop === 'fontColour') {
    return withElement(rPr, 'color', value == null ? null : '<w:color w:val="' + normaliseColour(value) + '"/>');
  }
  if (prop === 'highlight') {
    return withElement(rPr, 'highlight', value == null ? null : '<w:highlight w:val="' + normaliseHighlight(value) + '"/>');
  }
  if (prop === 'vertAlign') {
    if (value != null && value !== 'superscript' && value !== 'subscript') throw new Error('vertAlign is superscript, subscript or null');
    return withElement(rPr, 'vertAlign', value == null ? null : '<w:vertAlign w:val="' + value + '"/>');
  }
  throw new Error('unknown run property: ' + prop);
}

/** Family/size/colour/highlight off an rPr — the inverse of `withRunProp`. */
function readRunProps(rPr, themeFonts = null) {
  const out = {
    fontName: null, fontSize: null, fontColour: null, highlight: null,
    outline: false, shadow: false, glow: null, lang: null, noProof: false,
  };
  if (!rPr) return out;
  const font = /<w:rFonts\b[^>]*\bw:ascii="([^"]*)"/.exec(rPr);
  if (font) out.fontName = unesc(font[1]);
  else if (themeFonts) {
    // Named through the theme instead — the heading or the body face.
    const slot = /<w:rFonts\b[^>]*\bw:asciiTheme="([^"]*)"/.exec(rPr);
    if (slot) out.fontName = slot[1].startsWith('major') ? themeFonts.major : themeFonts.minor;
  }
  // Superscript and subscript — a footnote reference, a squared metre.
  const vert = /<w:vertAlign\b[^>]*\bw:val="([^"]*)"/.exec(rPr);
  if (vert && vert[1] !== 'baseline') out.vertAlign = vert[1];
  if (/<w:caps\b(?![^>]*w:val="(?:0|false)")/.test(rPr)) out.caps = true;
  if (/<w:smallCaps\b(?![^>]*w:val="(?:0|false)")/.test(rPr)) out.smallCaps = true;
  const sz = /<w:sz\b[^>]*\bw:val="([^"]*)"/.exec(rPr);
  if (sz && /^\d+$/.test(sz[1])) out.fontSize = Number(sz[1]) / 2;
  // A theme slot, as Word draws it, over the hex written beside it — so the
  // run follows Design → Colours; the hex is the fallback without a theme.
  const colourEl = /<w:color\b[^>]*\/?>/.exec(rPr)?.[0];
  const themed = colourEl && themeFonts?.colours ? /\bw:themeColor="([^"]+)"/.exec(colourEl) : null;
  const fromTheme = themed ? themeColourHex(themeFonts.colours, themed[1], /\bw:themeTint="([^"]+)"/.exec(colourEl)?.[1] ?? null, /\bw:themeShade="([^"]+)"/.exec(colourEl)?.[1] ?? null) : null;
  const colour = /<w:color\b[^>]*\bw:val="([^"]*)"/.exec(rPr);
  if (fromTheme) out.fontColour = fromTheme;
  else if (colour && /^[0-9A-Fa-f]{6}$/.test(colour[1])) out.fontColour = colour[1].toUpperCase();
  // "auto" is the default colour, stated: a run that says so on a heading
  // whose style says blue is black in Word, and it has to beat the style.
  else if (colour && colour[1] === 'auto') out.fontColour = '000000';

  const highlight = /<w:highlight\b[^>]*\bw:val="([^"]*)"/.exec(rPr);
  if (highlight && highlight[1] !== 'none') out.highlight = highlight[1];
  out.outline = hasToggle(rPr, 'outline');
  out.shadow = hasToggle(rPr, 'shadow');
  out.glow = readGlow(rPr);
  // The language the run's Latin text is proofed in, and whether it is proofed at all.
  const lang = /<w:lang\b[^>]*\bw:val="([^"]+)"/.exec(rPr);
  if (lang) out.lang = unesc(lang[1]);
  out.noProof = hasToggle(rPr, 'noProof');
  return out;
}

// ---- the paragraph mark, put in or taken out while tracking ----------------
//
// Word records it as a self-closing `<w:ins>`/`<w:del>` first in the mark's
// own `<w:rPr>` — the `<w:rPr>` a `<w:pPr>` carries — insertion before
// deletion, ahead of the mark's formatting.

const MARK_RPR_RE = /<w:rPr\b[^>]*>(?:<w:rPrChange\b[\s\S]*?<\/w:rPrChange>|(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>|<w:rPr\b[^>]*\/>/;

/** `pPr` with its mark's `kind` record set from `meta`, or taken off when there is none. */
function withMarkRecord(pPr, kind, meta) {
  const record = (tag, m) => '<w:' + tag + ' w:id="' + esc(String(m.id ?? '0')) + '" w:author="' + esc(String(m.author ?? '')) + '"' + (m.date ? ' w:date="' + esc(String(m.date)) + '"' : '') + '/>';
  const body = pPr && !/^<w:pPr\b[^>]*\/>$/.test(pPr) ? pPr.replace(/^<w:pPr\b[^>]*>/, '').replace(/<\/w:pPr>$/, '') : '';
  const rPrMatch = MARK_RPR_RE.exec(body);
  const rPrInner = rPrMatch && !/\/>$/.test(rPrMatch[0]) ? rPrMatch[0].replace(/^<w:rPr\b[^>]*>/, '').replace(/<\/w:rPr>$/, '') : '';
  const kept = { ins: /<w:ins\b[^>]*\/>/.exec(rPrInner)?.[0] ?? null, del: /<w:del\b[^>]*\/>/.exec(rPrInner)?.[0] ?? null };
  kept[kind] = meta ? record(kind, meta) : null;
  const rest = rPrInner.replace(/<w:(?:ins|del)\b[^>]*\/>/g, '');
  const inner = (kept.ins ?? '') + (kept.del ?? '') + rest;
  const rPr = inner ? '<w:rPr>' + inner + '</w:rPr>' : '';
  let next;
  if (rPrMatch) next = body.slice(0, rPrMatch.index) + rPr + body.slice(rPrMatch.index + rPrMatch[0].length);
  else {
    // The mark's rPr goes after every other property, before a section break.
    const sect = body.search(/<w:sectPr\b/);
    next = sect >= 0 ? body.slice(0, sect) + rPr + body.slice(sect) : body + rPr;
  }
  return next ? '<w:pPr>' + next + '</w:pPr>' : null;
}

// ---- paragraph properties: alignment and indentation -----------------------
//
// The RUN helpers above splice `<w:sz>`/`<w:color>` into a `<w:rPr>`. These are
// their PARAGRAPH-level siblings: alignment (`<w:jc>`) and left indentation
// (`<w:ind>`) live in `<w:pPr>`, the first child of a `<w:p>`. This is the one
// file that knows that shape, so everything about it stays here — the view only
// ever asks for `{ align, indentTwips }` in neutral terms.
//
// Two invariants carry the fidelity guarantee: only jc and ind are ever
// touched, so numbering, styles and spacing ride through untouched; and a pPr we
// empty collapses back to nothing, so a paragraph that had no explicit
// properties returns to having none.

/**
 * Editor alignment -> the docx `w:jc` value. Justify is stored as "both";
 * Word's Arabic justifications, which stretch the letters with kashida
 * (Justify Low, Medium and High), keep their own names.
 */
const TO_DOCX_ALIGN = {
  left: 'left', center: 'center', right: 'right', justify: 'both', both: 'both',
  lowKashida: 'lowKashida', mediumKashida: 'mediumKashida', highKashida: 'highKashida',
};
/** The docx `w:jc` value -> the editor's neutral vocabulary. */
const FROM_DOCX_ALIGN = { left: 'left', center: 'center', right: 'right', both: 'justify', start: 'left', end: 'right' };

/** Alignment, left indent and style id off a `<w:pPr>` — the inverse of the writers below. */
function readParagraphProps(pPr) {
  const out = {
    align: null, indentTwips: null, style: null,
    lineSpacing: null, spaceBeforePts: null, spaceAfterPts: null,
    firstLineTwips: null, hangingTwips: null, rightTwips: null, tabs: null,
    dropCap: null, suppressAutoHyphens: false, rtl: null,
  };
  if (!pPr) return out;
  out.suppressAutoHyphens = /<w:suppressAutoHyphens\b(?![^>]*w:val="(?:0|false)")/.test(pPr);
  // Right to left: true, false (a right-to-left style turned back) or null.
  out.rtl = readBidi(pPr);
  const framePr = /<w:framePr\b([^>]*)\/?>/.exec(pPr);
  if (framePr) {
    const kind = /\bw:dropCap="([^"]*)"/.exec(framePr[1])?.[1];
    if (kind === 'drop' || kind === 'margin') {
      const lines = /\bw:lines="(\d+)"/.exec(framePr[1]);
      out.dropCap = { kind, lines: lines ? Number(lines[1]) : 3 };
    }
  }
  const pStyle = /<w:pStyle\b[^>]*\bw:val="([^"]*)"/.exec(pPr);
  if (pStyle) out.style = unesc(pStyle[1]);
  const jc = /<w:jc\b[^>]*\bw:val="([^"]*)"/.exec(pPr);
  if (jc) out.align = FROM_DOCX_ALIGN[jc[1]] ?? jc[1];
  const ind = /<w:ind\b([^>]*?)\/?>/.exec(pPr);
  if (ind) {
    // `w:left` is the classic attribute; `w:start` is its bidi-aware successor.
    const left = /\bw:left="(-?\d+)"/.exec(ind[1]) || /\bw:start="(-?\d+)"/.exec(ind[1]);
    if (left) out.indentTwips = Number(left[1]);
    // The other three indents the ruler moves.
    const firstLine = /\bw:firstLine="(-?\d+)"/.exec(ind[1]);
    if (firstLine) out.firstLineTwips = Number(firstLine[1]);
    const hanging = /\bw:hanging="(-?\d+)"/.exec(ind[1]);
    if (hanging) out.hangingTwips = Number(hanging[1]);
    const right = /\bw:right="(-?\d+)"/.exec(ind[1]) || /\bw:end="(-?\d+)"/.exec(ind[1]);
    if (right) out.rightTwips = Number(right[1]);
  }
  // The paragraph's own tab stops, in twips — null when it sets none, an
  // empty list when it only clears its style's.
  const tabs = /<w:tabs\b[^>]*>([\s\S]*?)<\/w:tabs>/.exec(pPr);
  if (tabs) {
    out.tabs = [...tabs[1].matchAll(/<w:tab\b([^>]*)\/>/g)].map((m) => {
      const val = /\bw:val="([^"]*)"/.exec(m[1])?.[1] ?? 'left';
      const pos = /\bw:pos="(-?\d+)"/.exec(m[1]);
      const leader = /\bw:leader="([^"]*)"/.exec(m[1])?.[1] ?? null;
      if (!pos || val === 'clear') return null;
      return { align: val, posTwips: Number(pos[1]), ...(leader && leader !== 'none' ? { leader } : {}) };
    }).filter(Boolean);
  }
  const spacing = /<w:spacing\b([^>]*?)\/?>/.exec(pPr);
  if (spacing) {
    const before = /\bw:before="(\d+)"/.exec(spacing[1]);
    if (before) out.spaceBeforePts = Number(before[1]) / 20;
    const after = /\bw:after="(\d+)"/.exec(spacing[1]);
    if (after) out.spaceAfterPts = Number(after[1]) / 20;
    const line = /\bw:line="(\d+)"/.exec(spacing[1]);
    const rule = /\bw:lineRule="([^"]*)"/.exec(spacing[1]);
    // Only the multiplier form reads back as "line spacing" — an exact height
    // is a different thing, and reporting 1.15 for it would invite the ribbon
    // to overwrite a deliberate layout with a factor.
    if (line && (!rule || rule[1] === 'auto')) out.lineSpacing = Number(line[1]) / 240;
  }
  return out;
}

/**
 * The top-level children of a `<w:pPr>`'s inner content, with their tag names
 * and spans. A depth-aware scan, because a child such as `<w:numPr>` or
 * `<w:rPr>` wraps its own elements and a flat regex would mistake those for
 * siblings.
 */
function pPrChildren(inner) {
  const out = [];
  const re = /<w:([A-Za-z]+)\b[^>]*?(\/?)>|<\/w:([A-Za-z]+)\s*>/g;
  let depth = 0;
  let start = -1;
  let tag = null;
  let m;
  while ((m = re.exec(inner))) {
    if (m[1]) {
      const selfClose = m[2] === '/';
      if (depth === 0) {
        if (selfClose) out.push({ tag: m[1], start: m.index, end: m.index + m[0].length });
        else { start = m.index; tag = m[1]; depth = 1; }
      } else if (!selfClose) {
        depth += 1;
      }
    } else if (m[3] && depth > 0) {
      depth -= 1;
      if (depth === 0) { out.push({ tag, start, end: m.index + m[0].length }); start = -1; tag = null; }
    }
  }
  return out;
}

// The schema order of the `<w:pPr>` children we might sit among. A new element
// goes in front of the first existing child that outranks it, which is what
// keeps `<w:ind>` before `<w:jc>` and both before a paragraph-mark `<w:rPr>`.
const PPR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
  'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
  'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct',
  'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid',
  'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap',
  'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl',
  'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange',
];
const rankOf = (tag) => { const i = PPR_ORDER.indexOf(tag); return i === -1 ? PPR_ORDER.length : i; };

/** Insert `element` (a `<w:TAG.../>`) into pPr inner content at its schema slot. */
function insertOrdered(inner, tag, element) {
  const rank = rankOf(tag);
  for (const child of pPrChildren(inner)) {
    if (rankOf(child.tag) > rank) return inner.slice(0, child.start) + element + inner.slice(child.start);
  }
  return inner + element;
}

/** Split a `<w:pPr>` into its opening tag, inner content and close. */
function splitPPr(pPr) {
  if (!pPr) return { open: '<w:pPr>', inner: '', close: '</w:pPr>' };
  if (/^<w:pPr\b[^>]*\/>$/.test(pPr)) return { open: pPr.replace(/\/>$/, '>'), inner: '', close: '</w:pPr>' };
  const open = /^<w:pPr\b[^>]*>/.exec(pPr)[0];
  return { open, inner: pPr.slice(open.length, pPr.length - '</w:pPr>'.length), close: '</w:pPr>' };
}

/** Reassemble a pPr, collapsing an emptied one back to nothing. */
const joinPPr = (open, inner, close) => (inner === '' ? null : open + inner + close);

/**
 * Set or clear `<w:numPr>` in a pPr, preserving every other child. A numId sets
 * the paragraph's list membership at level 0; `null` removes it. numPr sits at
 * its own schema slot (after pStyle, before jc/ind), which `insertOrdered`
 * places for us, so numbering, alignment and indentation coexist correctly.
 */
function withNumPr(pPr, numId, level = 0) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'numPr');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (numId == null) return joinPPr(open, without, close);
  const element = '<w:numPr><w:ilvl w:val="' + level + '"/><w:numId w:val="' + numId + '"/></w:numPr>';
  return joinPPr(open, insertOrdered(without, 'numPr', element), close);
}

/**
 * Set or clear `<w:pStyle>` in a pPr, preserving every other child. A style id
 * writes the reference; `null` removes it, dropping the paragraph back to the
 * document default. pStyle is the FIRST child of `<w:pPr>` by the schema —
 * `insertOrdered` ranks it ahead of numPr, ind and jc — and every direct
 * property already there rides through untouched, because that is exactly what
 * pStyle plus direct formatting means in a docx: the style is the base and the
 * paragraph's own jc/ind/numPr override it.
 */
function withPStyle(pPr, styleId) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'pStyle');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (styleId == null) return joinPPr(open, without, close);
  const element = '<w:pStyle w:val="' + esc(String(styleId)) + '"/>';
  return joinPPr(open, insertOrdered(without, 'pStyle', element), close);
}

/** Set, replace or remove `<w:jc>` in a pPr, preserving every other child. */
function withJc(pPr, docxValue) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'jc');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  const next = docxValue === null ? without : insertOrdered(without, 'jc', '<w:jc w:val="' + docxValue + '"/>');
  return joinPPr(open, next, close);
}

/**
 * Set or clear the left indent in `<w:ind>`, keeping any other indent attributes
 * (a first-line indent, a right indent) the paragraph already carried. Clearing
 * the only attribute removes the now-empty `<w:ind>`.
 */
function withInd(pPr, twips) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'ind');
  const set = twips != null && twips > 0;

  if (!set) {
    if (!existing) return joinPPr(open, inner, close);
    const stripped = stripAttr(inner.slice(existing.start, existing.end), 'w:left');
    return joinPPr(open, inner.slice(0, existing.start) + stripped + inner.slice(existing.end), close);
  }
  const element = setIndLeft(existing ? inner.slice(existing.start, existing.end) : null, twips);
  if (existing) return joinPPr(open, inner.slice(0, existing.start) + element + inner.slice(existing.end), close);
  return joinPPr(open, insertOrdered(inner, 'ind', element), close);
}

/**
 * Set or clear attributes on `<w:ind>` — the first-line, hanging and right
 * indents the ruler moves, and an explicit left — dropping the element when
 * none remain. The sibling of `withSpacing`.
 */
function withIndAttrs(pPr, changes) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'ind');
  let el = existing ? inner.slice(existing.start, existing.end) : '<w:ind/>';
  for (const [attr, value] of Object.entries(changes)) {
    el = value === null ? (stripAttr(el, attr) || '<w:ind/>') : setAttr(el, attr, value);
  }
  if (!/\bw:[a-zA-Z]+="/.test(el)) el = '';
  if (existing) return joinPPr(open, inner.slice(0, existing.start) + el + inner.slice(existing.end), close);
  if (el === '') return joinPPr(open, inner, close);
  return joinPPr(open, insertOrdered(inner, 'ind', el), close);
}

/**
 * Replace the paragraph's own tab stops with `[{ align, posTwips, leader }]`,
 * sorted by position as Word writes them; a `clear` entry cancels one of
 * the style's. An empty list or null removes the element.
 */
function withTabs(pPr, stops) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'tabs');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  const list = (stops || []).filter((s) => s && Number.isFinite(Number(s.posTwips)));
  if (!list.length) return joinPPr(open, without, close);
  const ALIGN = { left: 'left', start: 'start', center: 'center', centre: 'center', right: 'right', end: 'end', decimal: 'decimal', bar: 'bar', num: 'num', clear: 'clear' };
  const LEADER = { dot: 'dot', hyphen: 'hyphen', underscore: 'underscore', heavy: 'heavy', middleDot: 'middleDot' };
  const el = '<w:tabs>' + list
    .slice()
    .sort((a, b) => Number(a.posTwips) - Number(b.posTwips))
    .map((s) => '<w:tab w:val="' + (ALIGN[s.align] || 'left') + '"' + (LEADER[s.leader] ? ' w:leader="' + LEADER[s.leader] + '"' : '') + ' w:pos="' + Math.round(Number(s.posTwips)) + '"/>')
    .join('') + '</w:tabs>';
  return joinPPr(open, insertOrdered(without, 'tabs', el), close);
}

/** Add or replace `w:left` on a `<w:ind>` element, leaving its other attrs be. */
function setIndLeft(indXml, twips) {
  if (!indXml) return '<w:ind w:left="' + twips + '"/>';
  const attrs = /^<w:ind\b([^>]*?)\s*\/?>$/.exec(indXml)[1];
  const next = /\bw:left="[^"]*"/.test(attrs)
    ? attrs.replace(/\bw:left="[^"]*"/, () => 'w:left="' + twips + '"')
    : attrs + ' w:left="' + twips + '"';
  return '<w:ind' + next + '/>';
}

/** Drop one attribute from a self-closing element; return '' if none remain. */
function stripAttr(elXml, attr) {
  const m = /^(<w:\w+)\b([^>]*?)\s*\/?>$/.exec(elXml);
  const attrs = m[2].replace(new RegExp('\\s*' + attr + '="[^"]*"'), '');
  return /\S/.test(attrs) ? m[1] + attrs + '/>' : '';
}

/** Add or replace one attribute on a self-closing element. */
function setAttr(elXml, attr, value) {
  const m = /^(<w:\w+)\b([^>]*?)\s*\/?>$/.exec(elXml);
  const attrRe = new RegExp('\\b' + attr + '="[^"]*"');
  const attrs = attrRe.test(m[2])
    ? m[2].replace(attrRe, () => attr + '="' + value + '"')
    : m[2] + ' ' + attr + '="' + value + '"';
  return m[1] + attrs + '/>';
}

/**
 * Set or clear attributes of `<w:spacing>` in a pPr, keeping any it already
 * carried — a file's `w:beforeAutospacing`, say, rides through a line-spacing
 * change untouched. `changes` maps attribute name to a value or null; an
 * element left with no attributes is removed, so a paragraph that had no
 * direct spacing returns to having none.
 */
function withSpacing(pPr, changes) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'spacing');
  let el = existing ? inner.slice(existing.start, existing.end) : '<w:spacing/>';
  for (const [attr, value] of Object.entries(changes)) {
    el = value === null ? (stripAttr(el, attr) || '<w:spacing/>') : setAttr(el, attr, value);
  }
  if (!/\bw:[a-zA-Z]+="/.test(el)) el = '';
  if (existing) return joinPPr(open, inner.slice(0, existing.start) + el + inner.slice(existing.end), close);
  if (el === '') return joinPPr(open, inner, close);
  return joinPPr(open, insertOrdered(inner, 'spacing', el), close);
}

/**
 * Set or clear `<w:pageBreakBefore/>` in a pPr. A boolean paragraph property,
 * so clearing removes the element rather than writing `w:val="0"` — a
 * paragraph that never asked for a break should not carry the vocabulary of
 * one.
 */
/** `<w:suppressAutoHyphens/>` on or off: the paragraph Word's automatic hyphenation leaves alone. */
function withSuppressAutoHyphens(pPr, on) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'suppressAutoHyphens');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (!on) return joinPPr(open, without, close);
  return joinPPr(open, insertOrdered(without, 'suppressAutoHyphens', '<w:suppressAutoHyphens/>'), close);
}

/**
 * `<w:bidi/>`: the paragraph runs right to left. True sets it, false writes
 * w:val="0" — a right-to-left style turned back — and null takes it off.
 */
function withBidi(pPr, value) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'bidi');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (value == null) return joinPPr(open, without, close);
  return joinPPr(open, insertOrdered(without, 'bidi', value ? '<w:bidi/>' : '<w:bidi w:val="0"/>'), close);
}

function withPageBreakBefore(pPr, on) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'pageBreakBefore');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (!on) return joinPPr(open, without, close);
  return joinPPr(open, insertOrdered(without, 'pageBreakBefore', '<w:pageBreakBefore/>'), close);
}

/**
 * Set or clear a drop cap: `<w:framePr w:dropCap="drop|margin" w:lines="N"
 * w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>`. This is the only
 * shape of `framePr` the editor writes — a pull-quote frame is Word's own
 * business and never lands here — so a set always writes the whole element
 * rather than patching one attribute at a time. `null` removes it.
 */
function withFramePr(pPr, spec) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'framePr');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (!spec) return joinPPr(open, without, close);
  const kind = spec.kind === 'margin' ? 'margin' : 'drop';
  const lines = Math.max(1, Math.round(Number(spec.lines) || 3));
  const element = '<w:framePr w:dropCap="' + kind + '" w:lines="' + lines + '" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>';
  return joinPPr(open, insertOrdered(without, 'framePr', element), close);
}

/** Paragraph shading: `<w:shd w:val="clear" w:color="auto" w:fill="RRGGBB"/>`; null takes it off. */
function withShd(pPr, colour) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'shd');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  if (colour == null) return joinPPr(open, without, close);
  const hex = String(colour).replace('#', '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(hex)) throw new Error('shading wants a six-digit colour: ' + colour);
  return joinPPr(open, insertOrdered(without, 'shd', '<w:shd w:val="clear" w:color="auto" w:fill="' + hex + '"/>'), close);
}

/**
 * Paragraph borders: `<w:pBdr>` with the sides given — { top, left, bottom,
 * right, between } each { style, widthPx, colour, spacePt } as the reader
 * gives them back. null, or no sides, takes the element off. Word's sz is
 * eighths of a point, so a pixel is six of them.
 */
function withPBdr(pPr, borders) {
  const { open, inner, close } = splitPPr(pPr);
  const existing = pPrChildren(inner).find((c) => c.tag === 'pBdr');
  const without = existing ? inner.slice(0, existing.start) + inner.slice(existing.end) : inner;
  const sides = ['top', 'left', 'bottom', 'right', 'between'].filter((s) => borders && borders[s]);
  if (!sides.length) return joinPPr(open, without, close);
  const xml = '<w:pBdr>' + sides.map((s) => {
    const b = borders[s];
    const sz = Math.max(2, Math.round((Number(b.widthPx) || 1) * 6));
    const colour = b.colour ? String(b.colour).replace('#', '').toUpperCase() : 'auto';
    return '<w:' + s + ' w:val="' + (b.style || 'single') + '" w:sz="' + sz + '" w:space="' + (Number(b.spacePt) || 1) + '" w:color="' + colour + '"/>';
  }).join('') + '</w:pBdr>';
  return joinPPr(open, insertOrdered(without, 'pBdr', xml), close);
}

/** Set or clear one paragraph property. Neutral in, docx out. */
function withParagraphProp(pPr, prop, value) {
  if (prop === 'shading') return withShd(pPr, value);
  if (prop === 'borders') return withPBdr(pPr, value);
  if (prop === 'align') {
    if (value == null) return withJc(pPr, null);
    const docx = TO_DOCX_ALIGN[value];
    if (!docx) throw new Error('unknown alignment: ' + value);
    return withJc(pPr, docx);
  }
  if (prop === 'indentTwips') {
    return withInd(pPr, value == null ? null : Math.max(0, Math.round(Number(value))));
  }
  if (prop === 'style') {
    return withPStyle(pPr, value == null ? null : value);
  }
  if (prop === 'lineSpacing') {
    // A multiplier: 240 twentieths of a line is single spacing. Setting one
    // pins the rule to `auto`; clearing removes both attributes together, so
    // no orphaned lineRule survives to change the meaning of a later line.
    if (value == null) return withSpacing(pPr, { 'w:line': null, 'w:lineRule': null });
    const factor = Number(value);
    if (!Number.isFinite(factor) || factor <= 0) throw new Error('line spacing must be a positive multiplier: ' + value);
    return withSpacing(pPr, { 'w:line': String(Math.round(factor * 240)), 'w:lineRule': 'auto' });
  }
  if (prop === 'spaceBeforePts') {
    if (value == null) return withSpacing(pPr, { 'w:before': null });
    return withSpacing(pPr, { 'w:before': String(Math.max(0, Math.round(Number(value) * 20))) });
  }
  if (prop === 'spaceAfterPts') {
    if (value == null) return withSpacing(pPr, { 'w:after': null });
    return withSpacing(pPr, { 'w:after': String(Math.max(0, Math.round(Number(value) * 20))) });
  }
  if (prop === 'pageBreakBefore') {
    return withPageBreakBefore(pPr, Boolean(value));
  }
  if (prop === 'suppressAutoHyphens') {
    return withSuppressAutoHyphens(pPr, Boolean(value));
  }
  if (prop === 'rtl') {
    return withBidi(pPr, value == null ? null : Boolean(value));
  }
  if (prop === 'dropCap') {
    return withFramePr(pPr, value ? { kind: value.kind, lines: value.lines } : null);
  }
  // The ruler's four indents and its tab stops, absolute rather than stepped.
  if (prop === 'leftTwips') {
    // Explicit, zero included: "at the margin" against a style that indents.
    return withIndAttrs(pPr, { 'w:left': value == null ? null : String(Math.max(0, Math.round(Number(value)))) });
  }
  if (prop === 'firstLineTwips') {
    // A first-line indent and a hanging one are one setting with two names;
    // setting either clears the other, as Word does.
    if (value == null) return withIndAttrs(pPr, { 'w:firstLine': null });
    return withIndAttrs(pPr, { 'w:hanging': null, 'w:firstLine': String(Math.max(0, Math.round(Number(value)))) });
  }
  if (prop === 'hangingTwips') {
    if (value == null) return withIndAttrs(pPr, { 'w:hanging': null });
    return withIndAttrs(pPr, { 'w:firstLine': null, 'w:hanging': String(Math.max(0, Math.round(Number(value)))) });
  }
  if (prop === 'rightTwips') {
    return withIndAttrs(pPr, { 'w:right': value == null ? null : String(Math.max(0, Math.round(Number(value)))) });
  }
  if (prop === 'tabs') {
    return withTabs(pPr, value);
  }
  throw new Error('unknown paragraph property: ' + prop);
}

// ---- charts and shapes: raw xml in, paintable images out --------------------
//
// The format layer hands over a chart part's xml or a `wps:wsp` verbatim; the
// drawing COMMONS — the same package the sheet grid and Studio draw with —
// turns them into an SVG data URI that rides the ordinary images pipeline.
// One rendering stack for the whole estate, and the painter never learns a
// new node type. A drawing we cannot interpret paints nothing and survives
// the round trip untouched, exactly as before.

/** Where a chart or a shape floats and its place in the order — carried onto the image it is painted as. */
function placeOf(d) {
  const keys = ['id', 'kind', 'anchored', 'wrap', 'wrapSide', 'hAlign', 'hOffsetPx', 'hRel', 'vAlign', 'vOffsetPx', 'vRel', 'dist', 'behind', 'relativeHeight', 'rot', 'flipH', 'flipV', 'hidden'];
  const out = {};
  for (const k of keys) if (d[k] !== undefined) out[k] = d[k];
  return out;
}

function drawingToImage(d) {
  const image = drawingToImagePainted(d);
  return image ? { ...placeOf(d), ...image } : null;
}

function drawingToImagePainted(d) {
  try {
    if (d.kind === 'chart') {
      const width = d.widthPx || 480;
      const height = d.heightPx || 300;
      const spec = parseChartXml(d.chartXml, { width, height });
      if (!spec) return null;
      return { name: d.name ?? spec.title ?? 'Chart', widthPx: width, heightPx: height, href: svgDataUri(buildChart({ ...spec, asWritten: true })) };
    }
    if (d.kind === 'shape') {
      const width = d.widthPx || 120;
      const height = d.heightPx || 80;
      const descriptor = parseShapeXml(d.shapeXml);
      if (!descriptor) return null;
      const built = buildShape(descriptor, { x: 0, y: 0, width, height });
      return {
        name: d.name ?? descriptor.geometry,
        widthPx: width,
        heightPx: height,
        href: svgDataUri(scene({ width, height, background: 'none', children: [built] })),
      };
    }
  } catch { /* a drawing that will not paint is an empty margin, not a crash */ }
  return null;
}

/** A line painted `bleed` px in from every side of its picture, so its stroke shows whole. */
function lineImage(shapeXml, widthPx, heightPx, bleed) {
  try {
    const descriptor = parseShapeXml(shapeXml);
    if (!descriptor) return null;
    const width = Math.max(0, widthPx) + 2 * bleed;
    const height = Math.max(0, heightPx) + 2 * bleed;
    const built = buildShape(descriptor, { x: bleed, y: bleed, width: Math.max(0, widthPx), height: Math.max(0, heightPx) });
    return svgDataUri(scene({ width, height, background: 'none', children: [built] }));
  } catch { return null; }
}

function withDrawingsPainted(p) {
  if (p?.groups?.length) {
    // A group's shapes are painted the same way, each at its own size.
    p = {
      ...p,
      groups: p.groups.map((g) => ({
        ...g,
        members: g.members.map((m) => {
          if (!m.shapeXml || (m.kind !== 'shape' && m.kind !== 'textbox')) return m;
          // A line has no width or no height of its own: it is painted in a
          // box a stroke wider all round, so the stroke is not cut away.
          const bleed = /<a:prstGeom\b[^>]*\bprst="(?:line|straightConnector\d*)"/.test(m.shapeXml) ? 3 : 0;
          const w = Math.max(1, Math.round(m.widthPx));
          const h = Math.max(1, Math.round(m.heightPx));
          const href = bleed ? lineImage(m.shapeXml, m.widthPx, m.heightPx, bleed) : drawingToImagePainted({ kind: 'shape', widthPx: w, heightPx: h, shapeXml: m.shapeXml })?.href ?? null;
          const out = { ...m, href, shapeXml: undefined };
          return bleed ? { ...out, xPx: m.xPx - bleed, yPx: m.yPx - bleed, widthPx: m.widthPx + 2 * bleed, heightPx: m.heightPx + 2 * bleed } : out;
        }),
      })),
    };
  }
  if (!p?.drawings?.length) return p;
  const painted = p.drawings.map(drawingToImage).filter(Boolean);
  if (!painted.length) return p;
  return { ...p, images: [...(p.images ?? []), ...painted] };
}

/**
 * An equation's readings, by its XML: MathML to draw, the linear form to
 * edit and to print plainly, and a display equation's justification. A
 * bounded cache — a long session sees many versions of an equation it is
 * editing, and none of the old ones is wanted again.
 */
const MATH_VIEWS = new Map();
function mathViewOf(math) {
  if (!math?.xml) return null;
  const hit = MATH_VIEWS.get(math.xml);
  if (hit) return hit;
  const info = ommlInfo(math.xml);
  const view = {
    display: Boolean(math.display),
    jc: info.jc,
    mathml: ommlToMathml(math.xml),
    linear: ommlToLinear(math.xml),
  };
  // What a printout with no MathML layout to hand draws instead: the linear
  // form, spelt in characters a base-14 PDF font has.
  view.ascii = asciiLinear(view.linear);
  MATH_VIEWS.set(math.xml, view);
  if (MATH_VIEWS.size > 400) MATH_VIEWS.delete(MATH_VIEWS.keys().next().value);
  return view;
}

/** Open a .docx for editing. The Workspace entry point. */
export const openDocx = (buf) => new DocView(OoxmlBackend.open(buf));
