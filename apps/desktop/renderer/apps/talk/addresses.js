// Addresses as the Invite by email dialog takes them: typed, pasted, or
// picked from Contacts. Plain code, with no words of its own, so the tests
// reach it without a window.

import { readAddresses } from '@rutba/office-shell/addresses';

export const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
/** What the introducer keeps of a note, and so what Rutba's email carries. */
export const NOTE_CAP = 300;
/** People in one go: what the introducer takes from one person in a day. */
export const INVITE_BATCH = 20;

/**
 * Addresses typed or pasted, split at commas, semicolons, spaces and new
 * lines; "Name <address>" keeps the name. Each address once.
 */
export function parseAddresses(text) {
  const out = [];
  const seen = new Set();
  const add = (email, name = '') => {
    const e = String(email || '').trim().replace(/^mailto:/i, '');
    if (!EMAIL.test(e) || seen.has(e.toLowerCase())) return;
    seen.add(e.toLowerCase());
    out.push({ email: e, name: String(name || '').trim().replace(/^"|"$/g, '') });
  };
  // Read by the rule Mail reads a To line with, so that an address inside a quoted name is
  // words and not a second person. A list pasted into a one-line field has
  // spaces where its lines were: a comma is put after each <address>.
  const line = String(text || '')
    .replace(/[\r\n]+/g, ', ')
    .replace(/("(?:\\.|[^"\\])*")|>(?!\s*[,;])/g, (m, quoted) => quoted || '>,');
  for (const { name, address } of readAddresses(line)) {
    if (EMAIL.test(address)) add(address, name);
    else for (const piece of address.split(/\s+/)) add(piece);
  }
  return out;
}
