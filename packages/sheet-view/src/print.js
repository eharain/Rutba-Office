/**
 * A worksheet on paper.
 *
 * A spreadsheet is one endless plane and a page is a fixed rectangle, so
 * printing a sheet is not "draw what is on screen, larger": it is deciding
 * where the plane is cut. Excel's rules, which people know without being able
 * to state them, are the ones followed here:
 *
 *   - Only the used range is printed, or the print area if one is set.
 *   - Columns fill a page left to right until the next one will not fit, then
 *     the whole block of remaining columns goes to a later set of pages —
 *     never a column split down its middle.
 *   - Rows fill a page top to bottom the same way, and the run of pages goes
 *     DOWN first and then across, because a person reading a wide report wants
 *     page 2 to be the rest of the same rows.
 *   - "Fit to width" scales everything by one factor so the widest block fits,
 *     rather than shrinking columns unevenly.
 *   - Rows repeated at the top (print titles) are drawn on every page.
 *
 * The output is HTML, because the thing that turns a page into paper or into a
 * PDF is Chromium, which already knows how to break pages, embed fonts, and
 * talk to a printer. What this file owns is the layout decision; what the
 * browser owns is the ink. Both halves are testable: this one in node, against
 * the strings it produces, and the other by looking at the paper.
 */

import { ref } from './selection.js';

/** Paper sizes in millimetres, portrait. */
export const PAPER = {
  A3: { width: 297, height: 420, css: 'A3' },
  A4: { width: 210, height: 297, css: 'A4' },
  A5: { width: 148, height: 210, css: 'A5' },
  Letter: { width: 215.9, height: 279.4, css: 'Letter' },
  Legal: { width: 215.9, height: 355.6, css: 'Legal' },
  Tabloid: { width: 279.4, height: 431.8, css: 'Tabloid' },
};

/** CSS pixels per millimetre at the 96 dpi every browser lays out in. */
export const PX_PER_MM = 96 / 25.4;

/**
 * What a page setup says. Margins are millimetres, as every print dialog in
 * the world states them; everything else is a name.
 */
export const DEFAULT_PAGE_SETUP = {
  paper: 'A4',
  orientation: 'portrait',
  margins: { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 },
  /** 'none' keeps the sheet's own size; 'width' fits all columns across; 'height' all rows down; 'page' fits everything on one. */
  fit: 'none',
  scale: 1,
  gridlines: false,
  headings: false,
  /** Rows repeated at the top of every page, as a count from row 1. */
  repeatRows: 0,
  /** Manual page breaks: the 0-based rows that start a page, and the columns. */
  rowBreaks: [],
  colBreaks: [],
  /** An A1:D40 range to print instead of the used range. */
  area: null,
  /** Centre the block on the page, as Excel's "center on page" does. */
  centre: { horizontal: false, vertical: false },
  header: null,
  footer: '&P of &N',
  /** Down first, then across — Excel's default order. */
  order: 'down',
};

export function pageSetup(options = {}) {
  return {
    ...DEFAULT_PAGE_SETUP,
    ...options,
    margins: { ...DEFAULT_PAGE_SETUP.margins, ...(options.margins || {}) },
    centre: { ...DEFAULT_PAGE_SETUP.centre, ...(options.centre || {}) },
  };
}

/** The printable rectangle in CSS pixels, orientation applied. */
export function printableArea(setup) {
  const paper = PAPER[setup.paper] || PAPER.A4;
  const landscape = setup.orientation === 'landscape';
  const width = (landscape ? paper.height : paper.width) - setup.margins.left - setup.margins.right;
  const height = (landscape ? paper.width : paper.height) - setup.margins.top - setup.margins.bottom;
  return { width: Math.max(1, width * PX_PER_MM), height: Math.max(1, height * PX_PER_MM), paper, landscape };
}

/** A1:D40 -> { top, left, bottom, right }, or null. */
export function parseArea(area) {
  if (!area) return null;
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(String(area).trim());
  if (!m) return null;
  const col = (letters) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  const top = Number(m[2]) - 1;
  const left = col(m[1]);
  return {
    top,
    left,
    bottom: m[4] ? Number(m[4]) - 1 : top,
    right: m[3] ? col(m[3]) : left,
  };
}

/**
 * Where the cuts fall.
 *
 * Answers the blocks of columns and rows each page holds, and the one scale
 * everything is drawn at. Nothing here reads a cell: it is arithmetic over the
 * geometry, which is what makes it cheap on a sheet of a million rows and
 * testable without a workbook.
 */
/**
 * The room a running header and footer take out of the page.
 *
 * Counted in the plan and reserved in the CSS, because the two must agree: a
 * page that is planned as full and then drawn with a footer under it overflows
 * by exactly one line, and the browser starts a new page for it. Three pages
 * were planned and five came out of the printer.
 */
export function runningHeight(setup) {
  const lines = (setup.header ? 1 : 0) + (setup.footer ? 1 : 0);
  return lines * 22; // 9pt of type with its padding, in CSS pixels
}

export function paginate({ geo, range, setup, maxPages = 2000 }) {
  const { colBands, rowBands, titleRows, scale, area, total } = planBands({ geo, range, setup });
  const pages = [];
  const down = setup.order !== 'across';
  const outer = down ? colBands : rowBands;
  const inner = down ? rowBands : colBands;
  for (let o = 0; o < outer.length; o++) {
    for (let i = 0; i < inner.length; i++) {
      if (pages.length >= maxPages) return { pages, scale, area, truncated: true, total };
      pages.push({
        cols: down ? colBands[o] : colBands[i],
        rows: down ? rowBands[i] : rowBands[o],
        titleRows,
      });
    }
  }
  return { pages, scale, area, truncated: false, total };
}

/**
 * The cuts alone: the bands of columns across and of rows down, the print
 * titles, the one scale and the room on a page. `paginate` crosses them
 * into pages; View → Page Layout lays the same bands out as paper, so the
 * screen and the printer cut the sheet in the same places.
 */
export function planBands({ geo, range, setup }) {
  const full = printableArea(setup);
  const area = { ...full, height: Math.max(1, full.height - runningHeight(setup)) };
  const cols = [];
  for (let c = range.left; c <= range.right; c++) cols.push({ index: c, size: geo.colWidth(c) });

  // Print titles: the first rows of the range, drawn again at the top of every
  // page and left out of the flow, so page one does not carry its heading
  // twice and page four carries it at all. Capped, because a title band taller
  // than the page leaves no room for the report.
  const titleRows = [];
  const repeat = Math.max(0, Math.min(Number(setup.repeatRows) || 0, 20));
  for (let r = range.top; r < range.top + repeat && r <= range.bottom; r++) {
    titleRows.push({ index: r, size: geo.rowHeight(r) });
  }
  const rows = [];
  for (let r = range.top + titleRows.length; r <= range.bottom; r++) rows.push({ index: r, size: geo.rowHeight(r) });
  const titleHeight = titleRows.reduce((n, r) => n + r.size, 0);

  const total = {
    width: cols.reduce((n, c) => n + c.size, 0),
    height: rows.reduce((n, r) => n + r.size, 0) + titleHeight,
  };

  // One scale for the whole sheet, as Excel does it: shrinking columns
  // unevenly to fit would change the shape of the report.
  let scale = Number(setup.scale) || 1;
  if (setup.fit === 'width' && total.width > 0) scale = Math.min(scale, area.width / total.width);
  else if (setup.fit === 'height' && total.height > 0) scale = Math.min(scale, area.height / total.height);
  else if (setup.fit === 'page' && total.width > 0 && total.height > 0) {
    scale = Math.min(scale, area.width / total.width, area.height / total.height);
  }
  scale = Math.max(0.1, Math.min(1, scale));

  const fit = (items, room, breaks = new Set()) => {
    const bands = [];
    let band = [];
    let used = 0;
    // Half a pixel of slack. Fitting to width makes the scaled total exactly
    // the page width, and floating-point arithmetic then puts the last column
    // a fraction over it — which spilled one column onto a second page and
    // made "fit to one page" two.
    const limit = room + 0.5;
    for (const item of items) {
      const size = item.size * scale;
      // A single item taller or wider than the page still gets its own page:
      // an empty page helps nobody.
      // A manual break starts a page above this row or left of this column.
      if (band.length && (used + size > limit || breaks.has(item.index))) {
        bands.push(band);
        band = [];
        used = 0;
      }
      band.push(item);
      used += size;
    }
    if (band.length) bands.push(band);
    return bands.length ? bands : [[]];
  };

  const colBands = fit(cols, area.width, new Set((setup.colBreaks || []).map(Number)));
  const rowBands = fit(rows, Math.max(1, area.height - titleHeight * scale), new Set((setup.rowBreaks || []).map(Number)));
  return { colBands, rowBands, titleRows, scale, area, total };
}

const esc = (s) =>
  String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

/** The way back from `esc`, for text read out of the file. */
const unescapeXml = (s) => String(s ?? '')
  .replace(/&lt;/g, '<')
  .replace(/&gt;/g, '>')
  .replace(/&quot;/g, '"')
  .replace(/&apos;/g, "'")
  .replace(/&amp;/g, '&');

/** A cell's appearance as inline CSS — the same properties the grid paints. */
function cellCss(cell, setup) {
  const css = [];
  const font = cell.style?.font;
  if (font?.bold) css.push('font-weight:700');
  if (font?.italic) css.push('font-style:italic');
  if (font?.underline) css.push('text-decoration:underline');
  if (font?.strike) css.push('text-decoration:line-through');
  if (font?.name) css.push(`font-family:${JSON.stringify(font.name)},Calibri,Arial,sans-serif`);
  if (font?.size) css.push(`font-size:${(Number(font.size) * 4) / 3}px`);
  const colour = cell.colour || font?.colour;
  if (colour) css.push(`color:${colour}`);
  if (cell.style?.fill?.colour) css.push(`background:${cell.style.fill.colour}`);
  if (cell.align) css.push(`text-align:${cell.align}`);
  if (cell.valign) css.push(`vertical-align:${cell.valign === 'center' ? 'middle' : cell.valign}`);
  if (cell.wrap) css.push('white-space:pre-wrap');
  if (cell.indent) css.push(`padding-left:${3 + cell.indent * 9}px`);
  for (const [side, key] of [['top', 'top'], ['right', 'right'], ['bottom', 'bottom'], ['left', 'left']]) {
    const b = cell.style?.border?.[key];
    if (b?.style && b.style !== 'none') css.push(`border-${side}:${b.width || 1}px ${b.style === 'double' ? 'double' : b.style === 'dashed' ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'} ${b.colour || '#000'}`);
  }
  if (!cell.style?.border && setup.gridlines) css.push('border:1px solid #d7d7d7');
  return css.join(';');
}

/**
 * Excel's textRotation as CSS on the words alone — the same turn the grid
 * draws: 1..90 anticlockwise, 91..180 clockwise by the value less 90, 255
 * stacked upright.
 */
function rotationCss(r) {
  if (r === 255) return 'writing-mode:vertical-lr;text-orientation:upright;line-height:1.1';
  return `display:inline-block;transform:rotate(${r > 90 ? r - 90 : -r}deg);transform-origin:center;white-space:nowrap`;
}

/** &P, &N, &A, &D, &F — the header and footer codes people already know. */
function fields(text, { page, pages, sheet, file, date }) {
  return esc(String(text ?? ''))
    .replace(/&amp;P/g, () => String(page))
    .replace(/&amp;N/g, () => String(pages))
    .replace(/&amp;A/g, () => esc(sheet))
    .replace(/&amp;F/g, () => esc(file || ''))
    .replace(/&amp;D/g, () => esc(date.toLocaleDateString()))
    .replace(/&amp;T/g, () => esc(date.toLocaleTimeString()));
}

/**
 * A header or footer line. Excel's &L, &C and &R start its left, centre and
 * right parts; a line without them is one centred piece.
 */
function running(text, context) {
  const s = String(text ?? '');
  if (!/&[LCR]/.test(s)) return fields(s, context);
  const parts = { L: '', C: '', R: '' };
  let which = 'C';
  for (const piece of s.split(/(&[LCR])/)) {
    if (piece === '&L' || piece === '&C' || piece === '&R') which = piece[1];
    else parts[which] += piece;
  }
  return ['L', 'C', 'R'].map((k) => `<span class="part ${k.toLowerCase()}">${fields(parts[k], context)}</span>`).join('');
}

/** Height of the row of column letters, when headings are printed. */
const HEADING_ROW = 20;
/** Width of the column of row numbers, when headings are printed. */
const HEADING_COL = 34;

/**
 * A slicer on paper: its caption and its buttons, the chosen ones shaded,
 * as the window draws the panel (B86).
 */
function slicerHtml(slicer, { width, height }) {
  const columns = Math.max(1, Number(slicer.columns) || 1);
  const rowHeight = Math.max(18, Number(slicer.rowHeightPx) || 26);
  const caption = slicer.showCaption === false ? '' : `<div class="caption">${esc(slicer.caption ?? slicer.name)}</div>`;
  const items = (slicer.items ?? []).map((item) => {
    const look = item.selected ? 'on' : 'off';
    return `<div class="item ${look}${item.hasData === false ? ' empty' : ''}" style="height:${rowHeight - 4}px">${esc(item.label)}</div>`;
  }).join('');
  return `<div class="slicer" style="width:${width}px;height:${height}px">${caption}<div class="items" style="grid-template-columns:repeat(${columns},1fr)">${items}</div></div>`;
}

/** One drawing at its place on the sheet, less where the page starts. */
function drawingHtml(d, left, top) {
  const at = `left:${d.x - left}px;top:${d.y - top}px;width:${d.width}px;height:${d.height}px`;
  if (d.slicer) return `<div class="drawing" style="${at}">${slicerHtml(d.slicer, d)}</div>`;
  if (d.members) {
    const turn = [d.rot ? `rotate(${d.rot}deg)` : '', d.flipH ? 'scaleX(-1)' : '', d.flipV ? 'scaleY(-1)' : ''].filter(Boolean).join(' ');
    const members = d.members
      .filter((m) => m.svg)
      .map((m) => `<div class="drawing" style="left:${m.x}px;top:${m.y}px;width:${m.width}px;height:${m.height}px">${m.svg}</div>`)
      .join('');
    return `<div class="drawing" style="${at}${turn ? `;transform:${turn}` : ''}">${members}</div>`;
  }
  return d.svg ? `<div class="drawing" style="${at}">${d.svg}</div>` : '';
}

/**
 * The drawings that fall on a page, over its cells and cut at its edges, as
 * Excel prints a chart that crosses a page break in two parts (B86). Placed
 * on the sheet's own pixels and shrunk with the page's scale, so a chart
 * keeps its place over the cells it was drawn on.
 */
function drawingsOnPage(drawings, { geo, page, scale, headings }) {
  if (!drawings.length || !page.cols.length || !page.rows.length) return '';
  const left = geo.colOffset(page.cols[0].index);
  const top = geo.rowOffset(page.rows[0].index);
  const width = page.cols.reduce((n, c) => n + c.size, 0);
  const height = page.rows.reduce((n, r) => n + r.size, 0);
  const on = drawings.filter((d) => d.x < left + width && d.x + d.width > left && d.y < top + height && d.y + d.height > top);
  if (!on.length) return '';
  const titles = page.titleRows.reduce((n, r) => n + Math.round(r.size * scale), 0);
  const box = `left:${headings ? HEADING_COL : 0}px;top:${(headings ? HEADING_ROW : 0) + titles}px;width:${Math.round(width * scale)}px;height:${Math.round(height * scale)}px`;
  return `<div class="drawings" style="${box}"><div class="scaled" style="transform:scale(${scale})">${on.map((d) => drawingHtml(d, left, top)).join('')}</div></div>`;
}

const COLUMN_NAME = (index) => {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
};

/**
 * The sheet, laid out on pages, as a page of HTML.
 *
 * `sheets` chooses what is printed: the active sheet by default, or every
 * sheet, or a named list — a workbook printed whole is one document with the
 * pages in tab order.
 */
/** The cells in use, and as far as the sheet's drawings reach (B86). */
const printedBounds = (view, name) => (typeof view.printedBounds === 'function' ? view.printedBounds(name) : view.calc.usedBounds(name));

/** The sheets a print is of: every one, the ones named, or the one shown. */
const sheetsWanted = (view, options) => (options.sheets === 'all' ? view.sheetNames() : Array.isArray(options.sheets) && options.sheets.length ? options.sheets : [view.activeSheet]);

/**
 * Which way the paper is turned. What a person chose stands, and a setup that
 * names no way is upright, as a page setup always was. Asked to choose
 * ('auto'), the sheet's own shape decides: where it is shrunk to fit, the way
 * that shrinks it less; otherwise the way that takes fewer sheets of paper;
 * level, the way that cuts the columns into fewer pages across; and still
 * level, portrait.
 */
export function chooseOrientation(view, options = {}) {
  if (options.orientation !== 'auto') return options.orientation === 'landscape' ? 'landscape' : 'portrait';
  const names = sheetsWanted(view, options);
  const tally = (orientation) => {
    const setup = pageSetup({ ...options, orientation });
    const area = parseArea(setup.area);
    let pages = 0;
    let across = 0;
    let scale = 1;
    for (const name of names) {
      const bounds = printedBounds(view, name);
      const range = area || { top: 0, left: 0, bottom: bounds.maxRow, right: bounds.maxCol };
      const plan = planBands({ geo: view.geometry.get(name), range, setup });
      pages += plan.colBands.length * plan.rowBands.length;
      across += plan.colBands.length;
      scale = Math.min(scale, plan.scale);
    }
    return { pages, across, scale };
  };
  const tall = tally('portrait');
  const wide = tally('landscape');
  if (Math.abs(wide.scale - tall.scale) > 0.005) return wide.scale > tall.scale ? 'landscape' : 'portrait';
  if (wide.pages !== tall.pages) return wide.pages < tall.pages ? 'landscape' : 'portrait';
  return wide.across < tall.across ? 'landscape' : 'portrait';
}

export function printHtml(view, given = {}) {
  const options = { ...given, orientation: chooseOrientation(view, given) };
  const setup = pageSetup(options);
  const date = options.now ? new Date(options.now) : new Date();
  const file = options.file || '';
  const wanted = options.sheets === 'all' ? view.sheetNames() : Array.isArray(options.sheets) && options.sheets.length ? options.sheets : [view.activeSheet];
  const was = view.activeSheet;

  const sections = [];
  let pageNumber = 0;
  const plans = [];
  for (const name of wanted) {
    view.activeSheet = name;
    const bounds = printedBounds(view, name);
    const area = parseArea(setup.area);
    const range = area || { top: 0, left: 0, bottom: bounds.maxRow, right: bounds.maxCol };
    // Charts, shapes, pictures and slicers go on the paper too (B86).
    const drawings = typeof view.drawingsToPrint === 'function' ? view.drawingsToPrint(name) : [];
    plans.push({ name, plan: paginate({ geo: view.geometry.get(name), range, setup }), range, drawings });
  }
  const totalPages = plans.reduce((n, p) => n + p.plan.pages.length, 0);

  for (const { name, plan, drawings } of plans) {
    view.activeSheet = name;
    for (const page of plan.pages) {
      pageNumber += 1;
      const rows = [...page.titleRows, ...page.rows];
      const widths = page.cols.map((c) => `<col style="width:${Math.round(c.size * plan.scale)}px">`).join('');
      const body = rows
        .map((row) => {
          const cells = page.cols
            .map((col) => {
              const merge = view.mergeAt(row.index, col.index);
              if (merge && (merge.top !== row.index || merge.left !== col.index)) return '';
              const display = view.displayValue(row.index, col.index);
              const style = view.styleFor(row.index, col.index);
              const cell = {
                text: display.text,
                align: style?.align?.horizontal ?? display.align,
                valign: style?.align?.vertical ?? null,
                wrap: Boolean(style?.align?.wrap),
                indent: style?.align?.indent ?? 0,
                rotation: style?.align?.rotation ?? 0,
                colour: display.colour,
                style: style ? { font: style.font, fill: style.fill, border: style.border } : null,
              };
              const span = merge
                ? ` colspan="${Math.min(merge.right, page.cols[page.cols.length - 1].index) - merge.left + 1}" rowspan="${Math.min(merge.bottom, rows[rows.length - 1].index) - merge.top + 1}"`
                : '';
              const words = cell.rotation ? `<span style="${rotationCss(cell.rotation)}">${esc(cell.text)}</span>` : esc(cell.text);
              return `<td${span} style="${cellCss(cell, setup)}">${words}</td>`;
            })
            .join('');
          const heading = setup.headings ? `<th class="rh">${row.index + 1}</th>` : '';
          return `<tr style="height:${Math.round(row.size * plan.scale)}px">${heading}${cells}</tr>`;
        })
        .join('');
      const headings = setup.headings
        ? `<tr class="ch" style="height:${HEADING_ROW}px"><th class="rh"></th>${page.cols.map((c) => `<th>${COLUMN_NAME(c.index)}</th>`).join('')}</tr>`
        : '';
      const context = { page: pageNumber, pages: totalPages, sheet: name, file, date };
      sections.push(
        `<section class="page${setup.centre.horizontal ? ' centre-h' : ''}${setup.centre.vertical ? ' centre-v' : ''}">` +
          (setup.header ? `<div class="running head">${running(setup.header, context)}</div>` : '') +
          `<div class="grid"><table><colgroup>${setup.headings ? `<col style="width:${HEADING_COL}px">` : ''}${widths}</colgroup>${headings}${body}</table>` +
            drawingsOnPage(drawings, { geo: view.geometry.get(name), page, scale: plan.scale, headings: setup.headings }) +
            '</div>' +
          (setup.footer ? `<div class="running foot">${running(setup.footer, context)}</div>` : '') +
          '</section>'
      );
    }
  }
  view.activeSheet = was;

  const paper = PAPER[setup.paper] || PAPER.A4;
  return `<!doctype html>
<meta charset="utf-8">
<title>${esc(options.title || file || wanted.join(', '))}</title>
<style>
  @page { size: ${paper.css} ${setup.orientation}; margin: ${setup.margins.top}mm ${setup.margins.right}mm ${setup.margins.bottom}mm ${setup.margins.left}mm; }
  html, body { margin: 0; padding: 0; }
  body { font: 11pt/1.25 Calibri, Arial, sans-serif; color: #000; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  /* An exact page, not a minimum: a section that grows by one line starts a
     second sheet of paper, and the plan above said there would be one. */
  .page { break-after: page; display: flex; flex-direction: column; height: ${(printableArea(setup).height / PX_PER_MM).toFixed(2)}mm; overflow: hidden; }
  .page:last-child { break-after: auto; }
  .page.centre-h .grid { align-self: center; }
  .page.centre-v { justify-content: center; }
  .grid { overflow: hidden; position: relative; }
  .drawings { position: absolute; overflow: hidden; }
  .drawings .scaled { position: absolute; left: 0; top: 0; transform-origin: 0 0; }
  .drawing { position: absolute; }
  .drawing > svg { display: block; width: 100%; height: 100%; }
  .slicer { box-sizing: border-box; display: flex; flex-direction: column; gap: 4px; padding: 6px; background: #fff; border: 1px solid #bfbfbf; font: 9pt Calibri, Arial, sans-serif; overflow: hidden; }
  .slicer .caption { font-weight: 700; color: #333; }
  .slicer .items { display: grid; gap: 4px; }
  .slicer .item { box-sizing: border-box; display: flex; align-items: center; padding: 0 6px; border: 1px solid #bfbfbf; white-space: nowrap; overflow: hidden; }
  .slicer .item.on { background: #dde8f5; border-color: #8eb4e3; }
  .slicer .item.off { background: #fff; color: #555; }
  .slicer .item.empty { color: #a6a6a6; }
  table { border-collapse: collapse; table-layout: fixed; }
  td, th { padding: 0 3px; overflow: hidden; text-overflow: clip; vertical-align: bottom; font-weight: inherit; }
  .ch th, th.rh { background: #f2f2f2; border: 1px solid #b7b7b7; font: 9pt Calibri, Arial, sans-serif; text-align: center; color: #333; }
  .running { font: 9pt Calibri, Arial, sans-serif; color: #444; padding: 2px 0; }
  .running.head { border-bottom: 0; text-align: center; }
  .running.foot { margin-top: auto; text-align: center; }
  .running:has(.part) { display: flex; }
  .running .part { flex: 1; text-align: left; }
  .running .part.c { text-align: center; }
  .running .part.r { text-align: right; }
</style>
${sections.join('\n')}
`;
}

/* ── the page setup the file itself carries ─────────────────────────────── */

/** OOXML paper codes, for the sizes this printer offers. */
export const PAPER_CODES = { 1: 'Letter', 3: 'Tabloid', 5: 'Legal', 8: 'A3', 9: 'A4', 11: 'A5' };
const CODE_FOR_PAPER = Object.fromEntries(Object.entries(PAPER_CODES).map(([code, name]) => [name, Number(code)]));

const INCH_TO_MM = 25.4;
const attrsOf = (xml) => {
  const out = {};
  for (const m of String(xml || '').matchAll(/([\w:]+)="([^"]*)"/g)) out[m[1]] = m[2];
  return out;
};

/**
 * What the workbook says about printing this sheet.
 *
 * Excel keeps it in three places and this reads all three: `pageSetup` and
 * `pageMargins` in the sheet's own tail, `printOptions` beside them for
 * gridlines and headings, and two defined names — `_xlnm.Print_Area` and
 * `_xlnm.Print_Titles` — scoped to the sheet. A workbook that has been set up
 * for printing by somebody else opens with their setup rather than ours.
 */
export function readPageSetup(view, sheetName = view.activeSheet) {
  const setup = { ...DEFAULT_PAGE_SETUP, margins: { ...DEFAULT_PAGE_SETUP.margins }, centre: { ...DEFAULT_PAGE_SETUP.centre } };
  let part;
  try {
    part = view.workbook._sheetPart(sheetName).part;
  } catch {
    return setup;
  }

  const page = attrsOf(part.tailElement('pageSetup'));
  if (page.orientation === 'landscape' || page.orientation === 'portrait') setup.orientation = page.orientation;
  // Whether the file says which way: one that does not is printed the way its shape asks (chooseOrientation).
  setup.orientationStated = page.orientation === 'landscape' || page.orientation === 'portrait';
  if (PAPER_CODES[Number(page.paperSize)]) setup.paper = PAPER_CODES[Number(page.paperSize)];
  // Whether the file names a paper: one that does not is printed on the paper its reader prints on
  // (the print dialog: the one last chosen there, else the region's).
  setup.paperStated = Boolean(PAPER_CODES[Number(page.paperSize)]);
  if (page.scale) setup.scale = Math.max(0.1, Math.min(1, Number(page.scale) / 100)) || 1;
  const fitWidth = Number(page.fitToWidth ?? 0);
  const fitHeight = Number(page.fitToHeight ?? 0);
  if (/fitToPage="1"/.test(part.prefix || '')) {
    if (fitWidth === 1 && fitHeight === 1) setup.fit = 'page';
    else if (fitWidth === 1) setup.fit = 'width';
    else if (fitHeight === 1) setup.fit = 'height';
  }

  const margins = attrsOf(part.tailElement('pageMargins'));
  for (const side of ['top', 'right', 'bottom', 'left']) {
    if (margins[side] !== undefined) setup.margins[side] = Math.round(Number(margins[side]) * INCH_TO_MM * 10) / 10;
  }

  const options = attrsOf(part.tailElement('printOptions'));
  setup.gridlines = options.gridLines === '1' || options.gridLines === 'true';
  setup.headings = options.headings === '1' || options.headings === 'true';
  setup.centre = { horizontal: options.horizontalCentered === '1', vertical: options.verticalCentered === '1' };

  // Manual page breaks: a brk id is the 0-based row (or column) the new
  // page starts at — Excel's "breaks occur above the row, left of the column".
  const breaksIn = (tag) => {
    const el = part.tailElement(tag);
    if (!el) return [];
    return [...el.matchAll(/<brk\b[^>]*\/?>/g)]
      .map((m) => Number(attrsOf(m[0]).id))
      .filter((n) => Number.isFinite(n) && n > 0)
      .sort((a, b) => a - b);
  };
  setup.rowBreaks = breaksIn('rowBreaks');
  setup.colBreaks = breaksIn('colBreaks');

  // The running header and footer as Excel keeps them: oddHeader and
  // oddFooter inside headerFooter, &L, &C and &R for the three parts. A file
  // with the element says what it prints, foot included; one without keeps
  // the defaults — no header, "&P of &N" at the foot.
  const hf = part.tailElement('headerFooter');
  if (hf) {
    const textOf = (tag) => {
      const m = new RegExp('<' + tag + '[^>]*>([^<]*)</' + tag + '>').exec(hf);
      return m ? unescapeXml(m[1]) : null;
    };
    setup.header = textOf('oddHeader');
    setup.footer = textOf('oddFooter');
  }

  // The two names, scoped to this sheet by its index in the tab order.
  const index = view.workbook.sheetNames().indexOf(sheetName);
  for (const name of view.workbook.definedNames()) {
    if (attrsOf(name.attrsStr).localSheetId !== String(index)) continue;
    const target = String(name.ref || '').replace(/^'?[^!]*'?!/, '');
    if (name.name === '_xlnm.Print_Area') setup.area = target.replace(/\$/g, '');
    if (name.name === '_xlnm.Print_Titles') {
      // Print titles are rows as `$1:$2`; a column title is not read yet.
      const rows = /^\$?(\d+):\$?(\d+)$/.exec(target);
      if (rows) setup.repeatRows = Number(rows[2]) - Number(rows[1]) + 1;
    }
  }
  return setup;
}

/**
 * Write the setup back into the workbook, the way Excel keeps it.
 *
 * The print dialog is where a person chooses these, and a choice that is
 * forgotten when the window closes is a choice they have to make again every
 * time — and one that never reaches whoever opens the file next.
 */
export function writePageSetup(view, sheetName, options = {}) {
  const setup = pageSetup(options);
  const { part } = view.workbook._sheetPart(sheetName);
  const inch = (mm) => (Math.round((mm / INCH_TO_MM) * 1000) / 1000).toString();

  part.setTailElement(
    'printOptions',
    setup.gridlines || setup.headings || setup.centre.horizontal || setup.centre.vertical
      ? `<printOptions${setup.gridlines ? ' gridLines="1"' : ''}${setup.headings ? ' headings="1"' : ''}` +
          `${setup.centre.horizontal ? ' horizontalCentered="1"' : ''}${setup.centre.vertical ? ' verticalCentered="1"' : ''}/>`
      : null
  );
  part.setTailElement(
    'pageMargins',
    `<pageMargins left="${inch(setup.margins.left)}" right="${inch(setup.margins.right)}" top="${inch(setup.margins.top)}" bottom="${inch(setup.margins.bottom)}" header="0.3" footer="0.3"/>`
  );
  const fit = setup.fit === 'page' ? ' fitToWidth="1" fitToHeight="1"'
    : setup.fit === 'width' ? ' fitToWidth="1" fitToHeight="0"'
    : setup.fit === 'height' ? ' fitToWidth="0" fitToHeight="1"' : '';
  part.setTailElement(
    'pageSetup',
    // A way nobody chose is not written, so the file goes on saying nothing and the next print chooses
    // again: 'auto', and a setup read from a file that named no way and sent back as it was read
    // (upright and `orientationStated: false`, as a print area or a page break set from the ribbon sends it).
    // The same for the paper: a setup sent back as it was read from a file that named none (`paperStated:
    // false`) writes none, so a print area set from the ribbon does not make the file say A4.
    `<pageSetup${options.paperStated === false ? '' : ` paperSize="${CODE_FOR_PAPER[setup.paper] || 9}"`}${setup.orientation === 'landscape' || (setup.orientation === 'portrait' && options.orientationStated !== false) ? ` orientation="${setup.orientation}"` : ''}` +
      `${setup.fit === 'none' && setup.scale !== 1 ? ` scale="${Math.round(setup.scale * 100)}"` : ''}${fit}/>`
  );

  // Manual page breaks, as Excel keeps them: one brk per row (or column)
  // that starts a page, man="1" saying a person put it there, max the far
  // edge of the sheet. None takes the element away.
  const breaksXml = (tag, ids, max) => {
    const list = [...new Set((ids || []).map(Number).filter((n) => Number.isFinite(n) && n > 0))].sort((a, b) => a - b);
    return list.length
      ? `<${tag} count="${list.length}" manualBreakCount="${list.length}">${list.map((id) => `<brk id="${id}" max="${max}" man="1"/>`).join('')}</${tag}>`
      : null;
  };
  part.setTailElement('rowBreaks', breaksXml('rowBreaks', setup.rowBreaks, 16383));
  part.setTailElement('colBreaks', breaksXml('colBreaks', setup.colBreaks, 1048575));

  // The header and footer as Excel keeps them, so Excel prints what this prints.
  part.setTailElement('headerFooter', setup.header || setup.footer
    ? `<headerFooter>${setup.header ? `<oddHeader>${esc(setup.header)}</oddHeader>` : ''}${setup.footer ? `<oddFooter>${esc(setup.footer)}</oddFooter>` : ''}</headerFooter>`
    : null);

  // fitToPage lives on the sheet's properties, before the data, and Excel
  // ignores fitToWidth without it.
  if (setup.fit !== 'none') {
    if (/<sheetPr\b/.test(part.prefix)) {
      if (!/pageSetUpPr/.test(part.prefix)) {
        part.prefix = /<sheetPr\b[^>]*\/>/.test(part.prefix)
          ? part.prefix.replace(/<sheetPr\b([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>')
          : part.prefix.replace(/<sheetPr\b([^>]*)>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/>');
      } else if (!/fitToPage="1"/.test(part.prefix)) {
        part.prefix = part.prefix.replace(/<pageSetUpPr\b([^>]*)\/>/, '<pageSetUpPr$1 fitToPage="1"/>');
      }
    } else {
      part.prefix = part.prefix.replace(/(<worksheet\b[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
    }
    part.dirty = true;
  }

  const index = view.workbook.sheetNames().indexOf(sheetName);
  const quoted = /[^A-Za-z0-9_]/.test(sheetName) ? `'${sheetName.replace(/'/g, "''")}'` : sheetName;
  const dollars = (ref) => ref.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  view.workbook.setDefinedName('_xlnm.Print_Area', setup.area ? `${quoted}!${dollars(setup.area.toUpperCase())}` : null, { localSheetId: index });
  view.workbook.setDefinedName('_xlnm.Print_Titles', setup.repeatRows > 0 ? `${quoted}!$1:$${setup.repeatRows}` : null, { localSheetId: index });
  view._structuralDirty = true;
  return setup;
}

/** What the print dialog needs to say before anything is drawn. */
export function printSummary(view, given = {}) {
  const options = { ...given, orientation: chooseOrientation(view, given) };
  const setup = pageSetup(options);
  const names = sheetsWanted(view, options);
  let pages = 0;
  const per = [];
  for (const name of names) {
    const bounds = printedBounds(view, name);
    const area = parseArea(setup.area);
    const range = area || { top: 0, left: 0, bottom: bounds.maxRow, right: bounds.maxCol };
    const plan = paginate({ geo: view.geometry.get(name), range, setup });
    pages += plan.pages.length;
    per.push({ sheet: name, pages: plan.pages.length, scale: plan.scale, ref: `${ref(range.top, range.left)}:${ref(range.bottom, range.right)}` });
  }
  return { pages, sheets: per, setup };
}
