// A text file that is opened as a document and saved as the text file it was
// (B215): the same encoding, the same line endings, the same empty lines, and
// a last line that ends, or does not, as it did. A log, a settings file or a
// script is read by a program, so what nobody touched must come back as it was.

import { readText, encodeText } from '@rutba/office-formats/text';

/** The words of a text file with their lines ended by \n, and how it was written. */
export function plainFile(bytes) {
  const { text, encoding, bom } = readText(bytes);
  const count = (re) => (text.match(re) || []).length;
  const windows = count(/\r\n/g);
  const unix = count(/\n/g) - windows;
  const old = count(/\r/g) - windows;
  const eol = windows >= unix && windows >= old && windows ? '\r\n' : old > unix ? '\r' : '\n';
  const plain = { text: text.replace(/\r\n?/g, '\n'), eol, encoding, bom };
  // False for a file whose bytes this would not write back: line endings of two kinds, bytes that are no text.
  plain.lossless = Buffer.from(plainBytes(plain, plain.text)).equals(Buffer.from(bytes));
  return plain;
}

/** The text as the file's bytes. */
export function plainBytes({ eol, encoding, bom }, text) {
  return encodeText(eol === '\n' ? text : text.replace(/\n/g, () => eol), { encoding, bom });
}

const GAP = /\n{2,}/g;

/**
 * The document's words as the file's text. A paragraph is what stands between
 * empty lines, and a document does not say how many there were: beside the
 * paragraphs that are still there the file's own are kept, and one empty line
 * is written beside a new one. The last line ends as the file's did.
 */
export function plainWords({ text: was }, words) {
  const parts = (text) => ({ chunks: text.split(GAP), gaps: text.match(GAP) || [] });
  const before = parts(was.replace(/\n$/, ''));
  const now = parts(words);
  const n = now.chunks.length;
  const shift = before.chunks.length - n;
  const shorter = Math.min(n, before.chunks.length);
  let head = 0;
  while (head < shorter && now.chunks[head] === before.chunks[head]) head++;
  let tail = 0;
  while (tail < shorter - head && now.chunks[n - 1 - tail] === before.chunks[n - 1 - tail + shift]) tail++;
  let out = now.chunks[0];
  for (let i = 0; i < n - 1; i++) {
    let gap = now.gaps[i];
    if (!shift || i + 1 < head) gap = before.gaps[i];
    else if (i >= n - tail) gap = before.gaps[i + shift];
    out += gap + now.chunks[i + 1];
  }
  return was === '' ? (out ? `${out}\n` : '') : `${out}${was.endsWith('\n') ? '\n' : ''}`;
}
