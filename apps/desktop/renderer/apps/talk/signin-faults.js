// Talk's sign-in sentences, in the window's language (B25's second extra).
//
// Rutba sign-in runs in the main process (main/talk-signin.js), which says
// what went wrong in English, and Talk shows it as its state's error. The
// main process reads no packs, so the sign-in screen shows them through
// this, which knows each sentence the sign-in says and gives it again from
// the catalogue, its numbers and codes in their places. A sentence it does
// not know (Rutba sign-in's own words about a refused code) is shown as it
// came.

import { t } from '@rutba/office-ui/messages';

// Electron puts its own words before a message that crossed from the main process.
const BRIDGE = /^Error invoking remote method '[^']*': (?:[A-Za-z]*Error: )?/;

const FAULTS = [
  [/^Rutba sign-in could not be reached\. Check this computer is online, then press Sign in with Rutba again\.$/,
    () => t('talk.signin-faults.rutba-sign-could-not')],
  [/^Rutba sign-in could not be reached \((\d+)\)\. Check the connection and try again\.$/,
    (m) => t('talk.signin-faults.rutba-sign-could', { status: m[1] })],
  [/^Rutba sign-in answered as somebody else, so Talk did not go on\.$/, () => t('talk.signin-faults.rutba-sign-answered')],
  [/^Rutba sign-in answered (\d+)\.$/, (m) => t('talk.signin-faults.rutba-sign-answered-status', { status: m[1] })],
  [/^Sign-in was cancelled\.$/, () => t('talk.signin-faults.sign-cancelled')],
  [/^Sign-in did not finish \((.+)\)\.$/, (m) => t('talk.signin-faults.sign-did-not', { why: m[1] })],
  [/^The sign-in answer did not come from Rutba sign-in, so Talk did not use it\.$/, () => t('talk.signin-faults.sign-answer-did')],
  [/^No sign-in came back within five minutes\. Press Sign in with Rutba to try again\.$/, () => t('talk.signin-faults.no-sign-came')],
  [/^This copy of Rutba Office cannot open a browser\.$/, () => t('talk.signin-faults.copy-rutba-office')],
  [/^Sign in with Rutba to use Talk\.$/, () => t('talk.signin-faults.sign-rutba-use')],
];

/** What went wrong with signing in, in the window's language when it is one of the sign-in's own sentences. */
export function signInFault(err) {
  const said = String(err?.message ?? err ?? '').replace(BRIDGE, '').trim();
  for (const [pattern, words] of FAULTS) {
    const m = pattern.exec(said);
    if (m) return words(m);
  }
  return said;
}
