// The print service's own sentences, in the window's language (B13).
//
// The print service runs in the main process and says what went wrong in
// English: its sentences cross to the window as an error's message, with
// nothing else of the error kept. The print dialog shows them through this,
// which knows each sentence the service says and gives it again from the
// catalogue, its names and numbers in their places. A sentence it does not
// know (one from Windows or Chromium) is shown as it came.

import { t, tn } from '@rutba/office-ui/messages';

// Electron puts its own words before a message that crossed from the main process.
const BRIDGE = /^Error invoking remote method '[^']*': (?:[A-Za-z]*Error: )?/;

const FAULTS = [
  [/^There is nothing to print\.$/, () => t('print-faults.nothing-print')],
  [/^There is no picture to print\.$/, () => t('print-faults.no-picture-print')],
  [/^This build holds no pictures for the printer\.$/, () => t('print-faults.build-holds-no')],
  [/^The pages to print are given as page numbers\.$/, () => t('print-faults.pages-print-given')],
  [/^There is no page (.+): this print has (?:one page|([\d,]+) pages)\.$/, (m) => {
    const count = m[2] ? Number(m[2].replace(/,/g, '')) : 1;
    return tn(count, 'print-faults.no-page-page', { page: m[1] });
  }],
  [/^(.+) could not be laid out for printing\. \(([\s\S]*)\)$/, (m) => t('print-faults.name-could-not', { name: m[1], why: m[2] })],
  // Save as PDF of pages from a file that opens only with its password: they came to the dialog without it.
  [/^This PDF is protected$/, () => t('pdf.pdf-protected')],
];

/** More of the service's sentences, from a part kept apart (print-locked-faults.js), known before the general ones. */
export function addPrintFaults(rows) {
  for (const row of rows) if (!FAULTS.some(([pattern]) => String(pattern) === String(row[0]))) FAULTS.unshift(row);
}

// The sentences about a job from the Locker, only in a build that has it: one made without it carries no trace of them.
if (process.env.RUTBA_LOCKER === '1') import('./print-locked-faults.js');

/** What went wrong, in the window's language when it is one of the print service's own sentences. */
export function printFault(err) {
  const said = String(err?.message ?? err ?? '').replace(BRIDGE, '').trim();
  for (const [pattern, words] of FAULTS) {
    const m = pattern.exec(said);
    if (m) return words(m);
  }
  return said;
}
