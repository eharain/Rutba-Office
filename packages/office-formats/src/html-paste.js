// What another program put on the clipboard as a page (a browser, Word, Google
// Docs, a mail program), put into an open document with its formatting: bold,
// links, headings, lists, tables and the pictures the clipboard itself holds.
//
// The page is read as text and never run, and nothing it names is fetched
// (html-read.js, `paste`). What it says is written afresh as this document's
// own paragraphs, so nothing of its markup reaches the file.

import { readHtmlDocument } from './html-read.js';
import { blockWriter, abstractXml, numXml, headingStyleXml, esc, PICTURE_TYPES } from './blocks-docx.js';

/** The longest page a paste reads. Past this its words alone are pasted. */
const LONGEST_PAGE = 96 * 1024 * 1024;

/**
 * The page itself. Windows keeps one on the clipboard behind a few lines that
 * say where it begins and ends; a browser hands it over without them.
 */
function pageOf(html) {
  const page = String(html ?? '').replace(/\0/g, '');
  const head = /^\uFEFF?Version:\d[^<]{0,4000}/i.exec(page);
  return head ? page.slice(head[0].length) : page;
}

const isPicture = (run) => Boolean(run.image);
const isPlain = (b) => b.type === 'paragraph' && !b.heading && !b.list && !b.runs.some(isPicture);
/** Has a plain paragraph nothing to say about its place on the page? */
const isBare = (b) => !b.align && !b.indentLeft && !b.indentFirst && !b.rtl && !b.pageBreakBefore;

/** Every paragraph of some blocks, those in tables among them. */
function* paragraphsOf(blocks) {
  for (const b of blocks) {
    if (b.type !== 'table') yield b;
    else for (const row of b.rows) for (const cell of row) yield* paragraphsOf(cell?.blocks || []);
  }
}

/** A table as lines of words, for a place that takes no table: a row a line, its cells apart by tabs. */
function rowsAsLines(table) {
  return table.rows.map((row) => {
    const runs = [];
    row.forEach((cell, i) => {
      if (i) runs.push({ tab: true });
      [...paragraphsOf(cell?.blocks || [])].forEach((p, k) => {
        if (k && p.runs.length) runs.push({ text: ' ' });
        runs.push(...p.runs);
      });
    });
    return { type: 'paragraph', runs };
  });
}

/**
 * Paste a page into the document `view` shows, at its caret, as one undo
 * step. `text` is the same thing as the clipboard's plain words: they are
 * what is pasted when the page has nothing in it, cannot be read, or the
 * document is one that takes no paragraphs. Returns 'page' or 'words'.
 */
export function pasteHtml(view, { html, text = '' } = {}) {
  const words = () => { if (text) view.pasteText(text); return 'words'; };
  const page = pageOf(html);
  if (!page.trim() || page.length > LONGEST_PAGE || !view.takesBlocks) return words();
  let read;
  try {
    read = readHtmlDocument(page, { paste: true });
  } catch {
    return words();
  }
  // A page of nothing but blank lines says less than the words beside it.
  if (!read.blocks.some((b) => b.type === 'table' || b.runs.some((r) => r.image || (r.text && r.text.trim())))) return words();

  const headings = new Set([...paragraphsOf(read.blocks)].map((p) => p.heading).filter(Boolean).map((n) => Math.min(9, n)));
  view.pasteBlocks(({ doc, room, inCell, meta }) => {
    const blocks = inCell ? read.blocks.flatMap((b) => (b.type === 'table' ? rowsAsLines(b) : [b])) : read.blocks;
    const paragraphs = [...paragraphsOf(blocks)];

    const styles = new Map([...headings].map((n) => [n, doc.headingStyleId(n, headingStyleXml(n))]));
    const links = doc.addLinks(paragraphs.flatMap((p) => p.runs.filter((r) => r.link).map((r) => r.link)));

    // An abstract list for each look, a number of its own for each list.
    const nums = new Map();
    const lists = paragraphs.filter((p) => p.list).map((p) => p.list);
    if (lists.length) {
      doc.addNumbering((free) => {
        const looks = [...new Set(lists.map((l) => l.style))];
        const out = [];
        for (const l of lists) {
          const key = `${l.style}|${l.id}`;
          if (nums.has(key)) continue;
          nums.set(key, free.num + nums.size);
          out.push(numXml(nums.get(key), free.abstract + looks.indexOf(l.style), read.lists.get(l.style) || []));
        }
        return { abstracts: looks.map((s, i) => abstractXml(free.abstract + i, read.lists.get(s) || [])).join(''), nums: out.join('') };
      });
    }

    const pictures = new Map();
    let drawing = doc.nextDrawingId();
    const { blockXml } = blockWriter({
      imageRel: (href) => {
        if (!pictures.has(href)) {
          const bytes = read.images.get(href);
          pictures.set(href, bytes ? doc.addPicture(Buffer.from(bytes), PICTURE_TYPES[href.split('.').pop()]) : null);
        }
        return pictures.get(href);
      },
      linkRel: (url) => links.get(url),
      listNum: (l) => nums.get(`${l.style}|${l.id}`),
      nextDrawingId: () => drawing++,
      headingStyle: (n) => styles.get(n),
      mark: meta ? `<w:ins w:id="${esc(meta.id)}" w:author="${esc(meta.author)}" w:date="${esc(meta.date)}"` : '',
      describe: true,
      tallest: room.height / 15,
      loose: true,
    });
    return blocks.flatMap((b, i) => {
      const one = { xml: blockXml(b, room.width), plain: isPlain(b), bare: isPlain(b) && isBare(b) };
      // Two tables with nothing between them would be read as one.
      return b.type === 'table' && blocks[i + 1]?.type === 'table' ? [one, { xml: '<w:p/>', plain: false, bare: false }] : [one];
    });
  }, { styles: headings.size > 0 });
  return 'page';
}
