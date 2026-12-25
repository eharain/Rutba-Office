// The pages of other sites that may send a person here: the way back leads to
// one of them or nowhere, and from a browser only they may ask for a blank
// document or a PDF. The server's settings name them. A request never does.

import { isLoopback } from './oidc.js';

/** An address longer than this is no way back: it has to fit, encoded, in the address the sign-in comes back to. */
const LONGEST = 1000;

/** The list as the settings give it, or an error that says which one is no good. */
export function callersFrom(list = []) {
  if (!Array.isArray(list)) throw new Error('callers must be a list of sites, such as ["https://app.example.org"].');
  for (const one of list) {
    let url = null;
    try { url = new URL(one); } catch { /* said below */ }
    if (!url || typeof one !== 'string' || url.origin !== one || one.includes('*') || !/^https?:$/.test(url.protocol)) throw new Error(`callers: ${JSON.stringify(one)} must be a scheme and a host with nothing after, such as "https://app.example.org".`);
    if (url.protocol !== 'https:' && !isLoopback(url.hostname)) throw new Error(`callers: ${JSON.stringify(one)} must start with https:// (http:// is for this computer only).`);
  }
  return Object.freeze([...new Set(list)]);
}

/** The address to go back to, or null: one that is not of a listed site is dropped, and never followed. */
export function wayBack(asked, callers) {
  if (typeof asked !== 'string' || !asked || asked.length > LONGEST) return null;
  let url = null;
  try { url = new URL(asked); } catch { return null; }
  // Compared as the browser will read it, not as it was written. A blob: address has the origin of the site in it.
  if (!/^https?:$/.test(url.protocol) || !callers.includes(url.origin) || url.username || url.password || url.href.length > LONGEST) return null;
  return url.href;
}
