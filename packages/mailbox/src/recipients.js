// A recipient line as a person or a tool writes it: To, Cc or Bcc.
//
// One reading for every path that takes one (Compose, the tools for
// assistants, Save draft and Send), so a line means the same wherever it is
// typed. The reading is parseAddresses (mime.js), which keeps a comma inside
// an unquoted name with that name (B87). What goes on to the wire is the same
// line written back with each name in quotes, so no later reader can split
// it again.

import { parseAddresses } from './mime.js';

/** A whole address: something before the @, a domain after it, no spaces. */
export function wholeAddress(address) {
  const a = String(address || '').trim();
  const at = a.lastIndexOf('@');
  if (at < 1 || at === a.length - 1) return false;
  const domain = a.slice(at + 1);
  if (/\s/.test(a) || /^[.-]|[.-]$|\.\./.test(domain)) return false;
  return /^(\[[^\]]+\]|[^\s@<>()[\]",;]+)$/.test(domain);
}

/** The recipients of a line, each { name, address, display, ok }. */
export function readRecipients(line) {
  if (!line) return [];
  if (typeof line !== 'string') return [];
  return parseAddresses(line).map((r) => ({ ...r, ok: wholeAddress(r.address) }));
}

/**
 * A name as a header can carry it: in quotes when it holds anything but plain
 * words. A quote mark or a backslash in it is left out, as addressLine in the
 * main process leaves them out, rather than escaped and read back doubled.
 */
function quotedName(name) {
  const n = String(name || '').replace(/[\r\n]+/g, ' ').replace(/["\\]/g, '').trim();
  if (!n) return '';
  if (/^[A-Za-z0-9!#$%&'*+/=?^_`{|}~ .-]+$/.test(n) && !/^\.|\.$/.test(n)) return n;
  return `"${n}"`;
}

/** One mailbox as it is written, the name quoted when anything in it could be read as more than a name. */
export const writeMailbox = (name, address) => (name ? `${quotedName(name)} <${address}>` : address);

/**
 * The line written back, one recipient after another, each name quoted where
 * it needs to be: "Last, First" <a@b.c>, d@e.f. Anything that is not a string
 * (an address object, a list) is handed back as it was.
 */
export function recipientLine(line) {
  if (typeof line !== 'string') return line;
  return readRecipients(line)
    .filter((r) => r.address)
    .map((r) => writeMailbox(r.name, r.address))
    .join(', ');
}

/** The addresses alone, for the envelope and for lookups. */
export function recipientAddresses(...lines) {
  return lines.flatMap((l) => readRecipients(l)).map((r) => r.address).filter(Boolean);
}

/** The recipients that are not whole addresses, as they were written: a bare word, a name with no @, an address with no domain. */
export function badRecipients(...lines) {
  return lines.flatMap((l) => readRecipients(l)).filter((r) => !r.ok).map((r) => r.display || r.address || r.name);
}
