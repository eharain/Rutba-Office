// The AI tools with everything they need to make and read documents: one
// construction for the two ways an AI app reaches them, started by it on
// this computer (node.js) or over the network from another (remote.js).

import fs from 'node:fs';
import path from 'node:path';
import { renderPdf } from '@rutba/doc-view/export/pdf';
import { openDocx } from '@rutba/doc-view/backends/ooxml';
import { isPng } from '@rutba/ocr/png';
import { createTools } from './tools.js';

export const INSTRUCTIONS = 'Rutba Office makes and reads documents (.docx), workbooks (.xlsx), presentations (.pptx) and PDFs on this computer, in the folders its user has given it, can save a changed copy of a document, workbook or presentation, and never overwrites or deletes a file. Where the user allows each one, it also reads their mail, calendars, contacts and Data Files databases, and makes drafts, events, contacts and records; anything that leaves the computer or tells another person (a message sent, an invitation or its answer) is shown to the user in Rutba Office first and happens only when they press it. list_allowed says what is allowed. The tools are off unless the user has turned them on in Rutba Office (app menu, AI Tools); a refusal says so, and names where a setting is.';

/**
 * The tools, reading the person's settings afresh for every call (`settings()`)
 * and keeping each call where `log(entry)` says (the profile's log file when
 * it is not given);
 * `reach` answers those for mail, calendars, address books and databases, and
 * `locked()` refuses everything while a protected profile is not open (tools.js).
 * `ocr()` answers text recognition's service when it is installed: Text
 * recognition is a pack of its own, so its code is reached through what the
 * core hands over, never imported here. `pictures()` and `image()` answer
 * Pictures' and Image's services in the same way, for the picture tools,
 * and `video()` Video's, for the video tools.
 * `unicodeFont()` is the system font a
 * PDF is written in, the core's too.
 */
export function makeTools({ settings, dataDir, isAlive, reach = null, locked = null, log, ocr = async () => null, pictures = async () => null, image = async () => null, video = async () => null, unicodeFont = () => null }) {
  return createTools({
    settings,
    dataDir,
    log,
    isAlive,
    reach,
    locked,
    renderPdf,
    openDocx,
    unicodeFont,
    pictures,
    image,
    video,
    ocr: {
      available: async () => Boolean(await ocr()),
      recognize: async (args) => {
        const service = await ocr();
        if (!service) throw new Error('Text recognition is not installed on this computer. Add it in Rutba Office with Add or remove apps.');
        return service.recognize(args);
      },
    },
    pictureToPng: async (file) => {
      const bytes = new Uint8Array(fs.readFileSync(file));
      if (!isPng(bytes)) throw new Error(`${path.basename(file)} is not a PNG picture. The AI tools read the words in PNG pictures; save it as a PNG first.`);
      return bytes;
    },
  });
}
