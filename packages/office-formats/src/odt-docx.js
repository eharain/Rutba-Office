// An OpenDocument text document, as the .docx the Word engine edits.
//
// odt.js reads the document whole; this writes it as WordprocessingML: each
// paragraph with its heading style, alignment, indents, spacing and page
// break, each run with its look, links as links, tabs and line breaks;
// lists as numbering — an abstract list per list style, an instance per
// list so each starts again as it did, bullets with their characters and
// numbers in their formats; tables with their grid, spans (gridSpan, and
// vMerge where a cell reaches down), cell backgrounds and borders; pictures
// inline at their size, each a part of its own; the page's size and margins.

import { buildDocx } from '@rutba/ooxml/build';
import { OoxmlPackage } from '@rutba/ooxml/package';
import { blockWriter, abstractXml, numXml, headingStyleXml, twips, W, PICTURE_TYPES } from './blocks-docx.js';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';

/** Register a file extension's content type, once. */
function ensureDefaultType(pkg, ext, type) {
  const name = '[Content_Types].xml';
  const xml = pkg.text(name);
  if (new RegExp(`Extension="${ext}"`, 'i').test(xml)) return;
  pkg.write_(name, xml.replace('<Override', () => `<Default Extension="${ext}" ContentType="${type}"/><Override`));
}

/**
 * Write an .odt read by readOdt as a .docx: returns the file's bytes.
 * @param {{ blocks: object[], lists: Map, page: object|null, images: Map<string, Uint8Array> }} doc
 */
export function odtToDocx(doc) {
  const pkg = OoxmlPackage.read(buildDocx({ styles: true, paragraphs: [] }));
  const part = 'word/document.xml';
  const images = doc.images || new Map();
  const media = new Map();
  let mediaN = 0;
  let drawingId = 0;
  const links = new Map();

  /** A picture's part and relationship, once per file in the archive. */
  const imageRel = (href) => {
    const key = String(href || '').replace(/^\.\//, '');
    if (media.has(key)) return media.get(key);
    const bytes = images.get(key);
    const ext = key.split('.').pop().toLowerCase();
    if (!bytes || !PICTURE_TYPES[ext]) return null;
    const name = `media/image${++mediaN}.${ext === 'jpeg' ? 'jpg' : ext}`;
    pkg.addPart(`word/${name}`, Buffer.from(bytes), null);
    ensureDefaultType(pkg, ext === 'jpeg' ? 'jpg' : ext, PICTURE_TYPES[ext]);
    const rId = pkg.addRelationshipTo(part, REL + 'image', name);
    media.set(key, rId);
    return rId;
  };
  const linkRel = (url) => {
    if (!links.has(url)) links.set(url, pkg.addRelationshipTo(part, REL + 'hyperlink', url, { external: true }));
    return ` r:id="${links.get(url)}"`;
  };

  // Lists: an abstract list per list style, an instance per list (each starting again).
  const abstractOf = new Map();
  const abstracts = [];
  const nums = [];
  const numOf = new Map();
  const listNum = (list) => {
    const key = `${list.style}|${list.id}`;
    if (numOf.has(key)) return numOf.get(key);
    if (!abstractOf.has(list.style)) {
      abstractOf.set(list.style, abstracts.length);
      abstracts.push(doc.lists?.get(list.style) || []);
    }
    const id = nums.length + 1;
    nums.push({ id, abstract: abstractOf.get(list.style) });
    numOf.set(key, id);
    return id;
  };

  const { blockXml } = blockWriter({ imageRel, linkRel, listNum, nextDrawingId: () => ++drawingId });

  // A table cannot end the body: Word wants a paragraph after it.
  let body = (doc.blocks || []).map((b) => blockXml(b)).join('');
  if (!body || /<\/w:tbl>$/.test(body)) body += '<w:p/>';
  const page = doc.page;
  const sectPr = page && page.width && page.height
    ? `<w:sectPr><w:pgSz w:w="${twips(page.width)}" w:h="${twips(page.height)}"${page.landscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${twips(page.top ?? 96)}" w:right="${twips(page.right ?? 96)}" w:bottom="${twips(page.bottom ?? 96)}" w:left="${twips(page.left ?? 96)}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`
    : '';
  pkg.write_(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${body}${sectPr}</w:body></w:document>`);

  // Headings past the third, which the built styles have not got: each a step smaller.
  const used = new Set([...(doc.blocks || [])].flatMap(function headings(b) { return b.type === 'table' ? b.rows.flat().flatMap((c) => (c?.blocks || []).flatMap(headings)) : b.heading ? [b.heading] : []; }));
  const extra = [...used].filter((n) => n > 3).map(headingStyleXml);
  if (extra.length) pkg.write_('word/styles.xml', pkg.text('word/styles.xml').replace('</w:styles>', () => extra.join('') + '</w:styles>'));

  if (nums.length) {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${W}>`
      + abstracts.map((levels, a) => abstractXml(a, levels)).join('')
      + nums.map((n) => numXml(n.id, n.abstract, abstracts[n.abstract])).join('')
      + '</w:numbering>';
    pkg.addPart('word/numbering.xml', xml, CT + 'numbering+xml');
    pkg.addRelationshipTo(part, REL + 'numbering', 'numbering.xml');
  }
  return pkg.write();
}
