// The thread a picture's pixels are worked in (host.js starts it): one job at
// a time, asked by name, answered by message.

import { parentPort } from 'node:worker_threads';
import { JOBS, refusalOf } from './jobs.js';
import { PictureError } from '../codecs/bytes.js';

parentPort.on('message', ({ id, job, args }) => {
  try {
    const run = JOBS[job];
    if (!run) throw new Error(`no job called ${job}`);
    // A new file is being written: the host lets that finish even when it has stopped waiting.
    const value = run(args, () => parentPort.postMessage({ id, writing: true }));
    const data = value?.data;
    parentPort.postMessage({ id, ok: true, value }, data?.buffer instanceof ArrayBuffer ? [data.buffer] : []);
  } catch (err) {
    const picture = err instanceof PictureError || !!err?.picture;
    parentPort.postMessage({ id, ok: false, error: { message: refusalOf(err), picture, code: err?.code || null, fault: picture || err?.code ? null : String(err?.stack || err).slice(0, 2000) } });
  }
});
