// Blocks as the readers give them (odt.js has the shapes) written as
// WordprocessingML: paragraphs, runs, links, pictures, lists and tables.
//
// odt-docx.js writes a whole new document with this, html-paste.js the part of
// one that is put into a document already open.

export const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
  + 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
export const PICTURE_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' };

export const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const clean = (s) => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '');
/** Pixels (96 to the inch) as twentieths of a point. */
export const twips = (px) => Math.round((Number(px) || 0) * 15);
const EMU = 9525;

/** ODF's number formats as Word's. */
const NUMFMT = { 1: 'decimal', a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman', '': 'none' };

/** A run's properties, in the schema's order. */
function rPrXml(r) {
  const bits = [];
  if (r.font) bits.push(`<w:rFonts w:ascii="${esc(r.font)}" w:hAnsi="${esc(r.font)}" w:cs="${esc(r.font)}"/>`);
  if (r.bold) bits.push('<w:b/>');
  if (r.italic) bits.push('<w:i/>');
  if (r.strike) bits.push('<w:strike/>');
  if (r.color) bits.push(`<w:color w:val="${r.color.replace('#', '')}"/>`);
  if (r.size) bits.push(`<w:sz w:val="${Math.round(r.size * 2)}"/><w:szCs w:val="${Math.round(r.size * 2)}"/>`);
  if (r.underline) bits.push('<w:u w:val="single"/>');
  if (r.highlight) bits.push(`<w:shd w:val="clear" w:color="auto" w:fill="${r.highlight.replace('#', '')}"/>`);
  if (r.vertical) bits.push(`<w:vertAlign w:val="${r.vertical}"/>`);
  return bits.length ? `<w:rPr>${bits.join('')}</w:rPr>` : '';
}

/**
 * The writer. What it needs of the package it writes into comes from the caller:
 *
 *   imageRel(href)     the relationship id of a picture, or null for one that is not there
 *   linkRel(url)       the attributes of a hyperlink to an address
 *   listNum(list)      the numbering instance of a list
 *   nextDrawingId()    a drawing's id, not used before
 *   headingStyle(n)    the id of the style of a heading of level n
 *   mark               "<w:ins …" without its end, when what is written is recorded as put in
 *   describe           a picture's name is its description, as a page gives it
 *   tallest            the most a picture may stand, in pixels
 *   loose              the drawing namespaces are not on the root: each picture says its own
 *
 * `blockXml(block, room)` keeps tables and pictures within `room` twips when it is given.
 */
export function blockWriter({ imageRel, linkRel, listNum, nextDrawingId, headingStyle = (n) => `Heading${n}`, mark = '', describe = false, tallest = Infinity, loose = false }) {
  const ns = Object.fromEntries(['wp', 'a', 'pic', 'r'].map((p) => [p, loose ? ` ${W.match(new RegExp(`xmlns:${p}="[^"]*"`))[0]}` : '']));

  const runXml = (r, room) => {
    if (r.image) {
      const rId = imageRel(r.image.href);
      if (!rId) return '';
      const wide = r.image.width || 96;
      const high = r.image.height || 96;
      // A picture is no wider than the text has room for, and no taller than the page.
      const fit = room ? Math.min(1, room / 15 / wide, tallest / high) : 1;
      const cx = Math.max(1, Math.round(wide * fit * EMU));
      const cy = Math.max(1, Math.round(high * fit * EMU));
      const id = nextDrawingId();
      const alt = describe && r.image.name ? ` descr="${esc(clean(r.image.name))}"` : '';
      const name = esc(describe ? `Picture ${id}` : r.image.name || `Picture ${id}`);
      return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"${ns.wp}><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"${alt}/>`
        + `<a:graphic${ns.a}><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic${ns.pic}>`
        + `<pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"${alt}/><pic:cNvPicPr/></pic:nvPicPr>`
        + `<pic:blipFill><a:blip r:embed="${rId}"${ns.r}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
        + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
        + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    }
    const rPr = rPrXml(r);
    if (r.tab) return `<w:r>${rPr}<w:tab/></w:r>`;
    if (r.br) return `<w:r>${rPr}<w:br/></w:r>`;
    return `<w:r>${rPr}<w:t xml:space="preserve">${esc(clean(r.text ?? ''))}</w:t></w:r>`;
  };

  const paragraphXml = (p, room) => {
    const pPr = [];
    if (p.heading) pPr.push(`<w:pStyle w:val="${esc(headingStyle(Math.min(9, p.heading)))}"/>`);
    if (p.pageBreakBefore) pPr.push('<w:pageBreakBefore/>');
    if (p.list) pPr.push(`<w:numPr><w:ilvl w:val="${p.list.level}"/><w:numId w:val="${listNum(p.list)}"/></w:numPr>`);
    if (p.rtl) pPr.push('<w:bidi/>');
    if (p.spaceBefore != null || p.spaceAfter != null) pPr.push(`<w:spacing${p.spaceBefore != null ? ` w:before="${twips(p.spaceBefore)}"` : ''}${p.spaceAfter != null ? ` w:after="${twips(p.spaceAfter)}"` : ''}/>`);
    // A list item's indents are its list level's; the paragraph's own beside them only when it states them.
    if (!p.list && (p.indentLeft || p.indentRight || p.indentFirst)) {
      const first = p.indentFirst || 0;
      pPr.push(`<w:ind w:left="${twips(p.indentLeft || 0)}" w:right="${twips(p.indentRight || 0)}"${first < 0 ? ` w:hanging="${twips(-first)}"` : first > 0 ? ` w:firstLine="${twips(first)}"` : ''}/>`);
    }
    if (p.align && p.align !== 'left') pPr.push(`<w:jc w:val="${p.align}"/>`);
    if (mark) pPr.push(`<w:rPr>${mark}/></w:rPr>`);
    // Consecutive runs that share a link go inside one hyperlink.
    const out = [];
    let open = null;
    for (const r of p.runs || []) {
      const url = r.link || null;
      if (url !== open) {
        if (open) out.push('</w:hyperlink>');
        if (url) out.push(`<w:hyperlink${linkRel(url)}>`);
        open = url;
      }
      const run = runXml(url ? { underline: true, color: '#0563C1', ...r } : r, room);
      out.push(mark && run ? `${mark}>${run}</w:ins>` : run);
    }
    if (open) out.push('</w:hyperlink>');
    return `<w:p>${pPr.length ? `<w:pPr>${pPr.join('')}</w:pPr>` : ''}${out.join('')}</w:p>`;
  };

  const tableXml = (t, room) => {
    const cols = t.columns.length;
    const known = t.columns.filter(Boolean);
    const fallback = known.length ? known.reduce((a, b) => a + b, 0) / known.length : (room ? room / 15 : 624) / Math.max(1, cols);
    let widths = t.columns.map((w) => twips(w || fallback));
    // Wider than the text has room for: every column gives way alike.
    const total = widths.reduce((a, b) => a + b, 0);
    if (room && total > room) widths = widths.map((w) => Math.max(1, Math.floor(w * room / total)));
    const borders = t.rows.some((r) => r.some((c) => c?.border));
    // Where each cell reaches: a span down leaves continuing cells in the rows below.
    const below = new Map();
    const rows = t.rows.map((row, ri) => {
      // Every place in the grid has its element in ODF: a cell, or a covered cell where a span reaches.
      const cells = [];
      const width = (col, span) => widths.slice(col, col + span).reduce((x, y) => x + y, 0);
      const shade = (fill) => (fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill.replace('#', '')}"/>` : '');
      for (let col = 0; col < cols;) {
        const cell = row[col];
        const down = below.get(`${ri}:${col}`);
        if (down && (!cell || cell.covered)) {
          cells.push(`<w:tc><w:tcPr><w:tcW w:w="${width(col, down.span)}" w:type="dxa"/>${down.span > 1 ? `<w:gridSpan w:val="${down.span}"/>` : ''}<w:vMerge/>${shade(down.fill)}</w:tcPr><w:p/></w:tc>`);
          col += down.span;
          continue;
        }
        if (!cell || cell.covered) {
          if (!cell) cells.push(`<w:tc><w:tcPr><w:tcW w:w="${widths[col]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`);
          col++;
          continue;
        }
        const span = Math.max(1, Math.min(cols - col, cell.colspan || 1));
        for (let k = 1; k < (cell.rowspan || 1); k++) below.set(`${ri + k}:${col}`, { span, fill: cell.fill });
        const inner = (cell.blocks || []).map((b) => blockXml(b, room && Math.max(240, width(col, span) - 216))).join('');
        const body = !inner ? '<w:p/>' : /<\/w:tbl>$/.test(inner) ? inner + '<w:p/>' : inner;
        cells.push(`<w:tc><w:tcPr><w:tcW w:w="${width(col, span)}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${(cell.rowspan || 1) > 1 ? '<w:vMerge w:val="restart"/>' : ''}${shade(cell.fill)}</w:tcPr>${body}</w:tc>`);
        col += span;
      }
      return `<w:tr>${mark ? `<w:trPr>${mark}/></w:trPr>` : ''}${cells.join('')}</w:tr>`;
    });
    const edge = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
    return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/>`
      + (borders ? `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge).join('')}</w:tblBorders>` : '')
      + `<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`;
  };

  function blockXml(b, room) {
    return b.type === 'table' ? tableXml(b, room) : paragraphXml(b, room);
  }

  return { blockXml, paragraphXml };
}


/** A heading style past the third, which the built styles have not got: each a step smaller. */
export const headingStyleXml = (n) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${Math.max(20, 28 - (n - 3) * 2)}"/></w:rPr></w:style>`;

function levelXml(lv, i) {
  if (!lv) return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  const left = twips(lv.indent || 48 * (i + 1));
  const hanging = twips(lv.hanging || 24);
  if (lv.kind === 'bullet') {
    return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${esc(lv.char)}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr></w:lvl>`;
  }
  // ODF shows `display` levels' numbers, this one last: %1.%2 and so on.
  const shown = Array.from({ length: Math.max(1, Math.min(lv.display || 1, i + 1)) }, (_, k) => `%${i + 2 - Math.max(1, Math.min(lv.display || 1, i + 1)) + k}`).join('.');
  return `<w:lvl w:ilvl="${i}"><w:start w:val="${lv.start || 1}"/><w:numFmt w:val="${NUMFMT[lv.format] ?? 'decimal'}"/><w:lvlText w:val="${esc(lv.prefix + shown + lv.suffix)}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr></w:lvl>`;
}

/** A list's nine levels as an abstract list. */
export const abstractXml = (id, levels) => `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${Array.from({ length: 9 }, (_, i) => levelXml(levels[i], i)).join('')}</w:abstractNum>`;
/** One list that counts by an abstract list, each level from its own start. */
export const numXml = (id, abstract, levels) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${abstract}"/>${Array.from({ length: 9 }, (_, i) => `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="${levels[i]?.start || 1}"/></w:lvlOverride>`).join('')}</w:num>`;
