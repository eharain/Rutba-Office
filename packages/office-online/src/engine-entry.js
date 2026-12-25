// The document engine as a process of its own: one for each person at work.
//
// It is started with Node's permission model on (engine.js), so it reads the
// program and one person's folder, writes that folder, and starts nothing.
// The service inside is the desktop's own, on the same messages as its
// thread; this file adds only what being shut in asks for.

import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';

// Whether a file is there: "no" for one this process may not look at. A letter
// saved on somebody's computer names its address list by that computer's path,
// and the engine asks as it opens the letter.
const there = fs.existsSync;
fs.existsSync = (file) => {
  try {
    return there(file);
  } catch (err) {
    if (err?.code === 'ERR_ACCESS_DENIED') return false;
    throw err;
  }
};

// Node turns fsync off for a process shut in like this one. A recovery copy is
// written and renamed all the same: what is lost is only the promise that it
// is on the disk already if the power fails in the next seconds.
const flush = fs.fsyncSync;
fs.fsyncSync = (fd) => {
  try {
    flush(fd);
  } catch (err) {
    if (err?.code !== 'ERR_ACCESS_DENIED') throw err;
  }
};
syncBuiltinESMExports();

// A PDF read back or cut to the pages asked for. It is done here and not in
// the server, because the bytes came from somebody's file.
process.on('message', async (m) => {
  if (m?.t !== 'cut') return;
  try {
    const { pagesWanted, pdfPages, pdfOfPages } = await import('../../../apps/desktop/main/print.js');
    const count = pdfPages(m.bytes);
    const wanted = pagesWanted(m.pages, count);
    process.send({ t: 'reply', seq: m.seq, ok: true, value: { pdf: wanted ? new Uint8Array(pdfOfPages(m.bytes, wanted)) : m.bytes, pages: wanted ? wanted.length : count } });
  } catch (err) {
    process.send({ t: 'reply', seq: m.seq, ok: false, error: { message: err?.message || String(err), name: err?.name, code: err?.code } });
  }
});
// The PDF app's files, read here for the same reason (engine-pdf.js). Loaded by the first call: most people have none open.
let pdf = null;
process.on('message', async (m) => {
  if (m?.t !== 'pdf') return;
  pdf ||= Promise.all([import('../../../apps/desktop/main/pdf.js'), import('./engine-pdf.js')])
    .then(([{ createPdfService }, { pdfCalls }]) => pdfCalls(createPdfService({ memoryFiles: () => null, online: true }), { most: m.most }));
  try {
    process.send({ t: 'reply', seq: m.seq, ok: true, value: await (await pdf)(m.name, m.args, m.win) });
  } catch (err) {
    process.send({ t: 'reply', seq: m.seq, ok: false, error: { message: err?.message || String(err), name: err?.name, code: err?.code } });
  }
});
// Whoever started this has gone: nobody is left to answer.
process.on('disconnect', () => process.exit(0));

await import('../../../apps/desktop/main/doc-worker.js');
process.send({ t: 'started' });
