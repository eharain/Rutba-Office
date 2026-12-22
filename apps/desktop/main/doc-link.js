// How the document service hears its calls.
//
// On the desktop it is a thread of the main process, handed a port. Served to
// a browser it is a process of its own, one for each person, and the same
// messages come over the channel the process was started with. doc-worker.js
// does not know which: it asks here.

import { workerData } from 'node:worker_threads';

/**
 * What a thread was given, or the same made from this process's own channel. Where the pictures it
 * holds are to be asked for, and the word their ids start with, are in the environment it was started with.
 */
export function docLink(data = workerData, proc = process) {
  if (data?.port) return data;
  if (typeof proc.send !== 'function') throw new Error('The document service runs on a thread or in a process started with a channel.');
  return {
    port: {
      // A process copies what it sends, so there is nothing to hand over.
      postMessage: (message) => proc.send(message),
      on: (event, handler) => proc.on(event, handler),
    },
    // Only a check's blocked call waits on this, and none is made from another process.
    signal: new SharedArrayBuffer(8),
    generation: proc.env.RUTBA_BLOB_GENERATION || '1',
    blobPrefix: proc.env.RUTBA_BLOB_PREFIX || '',
    syncPort: null,
    syncSignal: null,
  };
}
