// The print service's sentences about a job from the Locker, in the window's
// language (B13). They are kept apart from print-faults.js, with their words
// taken from the Locker's own (locker-words.js), so a build made without the
// Locker carries no trace of them: print-faults.js loads this only in a build
// that has it.

import { t } from './apps/locker-words.js';
import { addPrintFaults } from './print-faults.js';

addPrintFaults([
  [/^(.+) is in the Locker, and could not be printed without writing it out\.$/, (m) => t('print-faults.name-locker-could', { name: m[1] })],
  [/^(.+) is in the Locker, so a PDF of it is not written outside it\. To have a copy somewhere else, use Unlock or Send in the Locker\.$/,
    (m) => t('print-faults.name-locker-pdf', { name: m[1] })],
]);
