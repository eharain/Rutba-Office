// Pictures worked away from the thread that asks: a few worker threads
// (worker.js) that read, change and write picture files, so a window and the
// program an AI app talks to stay free while a large photo or a whole set is
// done. After text recognition's host (packages/ocr/src/host.js).
//
// A thread is started when there is work and stopped when it has had none
// for a while. Nothing is worked on the calling thread, not even when a
// thread cannot be started: the job is refused.

import os from 'node:os';
import { Worker } from 'node:worker_threads';

const WORKER = new URL('./worker.js', import.meta.url);
const IDLE_MS = 30000;

/** Threads for this computer: half its cores, four at most, one at least. */
export function defaultThreads(cores = os.availableParallelism?.() || os.cpus().length || 1) {
  return Math.max(1, Math.min(4, Math.floor(cores / 2), cores - 1));
}

/** A refusal as it was thrown in the thread. */
function rebuilt({ message, picture, code, fault }) {
  const err = new Error(message);
  if (picture) Object.assign(err, { name: 'PictureError', picture: true });
  if (code) err.code = code;
  if (fault) err.fault = fault;
  return err;
}

/**
 * @param {object} [opts]
 * @param {number} [opts.threads] how many threads at most
 * @param {number} [opts.idleMs] how long a thread waits for work before it stops
 * @returns {{ run, close, threads: number, stats: object }}
 */
export function createPictureHost({ threads = defaultThreads(), idleMs = IDLE_MS } = {}) {
  const pool = [];
  const queue = [];
  const stats = { started: 0, stopped: 0, done: 0, failed: 0 };
  let nextId = 1;
  let closed = false;

  function settle(job, ok, value) {
    if (job.settled) return;
    job.settled = true;
    job.signal?.removeEventListener('abort', job.onAbort);
    if (ok) {
      stats.done++;
      job.resolve(value);
    } else {
      stats.failed++;
      job.reject(value);
    }
  }

  function drop(entry) {
    const at = pool.indexOf(entry);
    if (at >= 0) pool.splice(at, 1);
    clearTimeout(entry.timer);
    stats.stopped++;
  }

  function idleLater(entry) {
    clearTimeout(entry.timer);
    entry.timer = setTimeout(() => {
      if (entry.job) return;
      drop(entry);
      entry.thread.terminate();
    }, idleMs);
    entry.timer.unref?.();
  }

  function startThread() {
    const entry = { thread: new Worker(WORKER, { execArgv: globalThis.__rutbaPackWorkerArgv }), job: null, timer: null };
    entry.thread.unref?.();
    stats.started++;
    entry.thread.on('message', (m) => {
      const job = entry.job;
      if (!job || m.id !== job.id) return;
      if (m.writing) {
        job.writing = true;
        return;
      }
      entry.job = null;
      settle(job, m.ok, m.ok ? m.value : rebuilt(m.error));
      idleLater(entry);
      pump();
    });
    const lost = (why) => {
      if (!pool.includes(entry)) return;
      drop(entry);
      const job = entry.job;
      entry.job = null;
      if (job) settle(job, false, Object.assign(new Error('The picture could not be worked on: the work stopped unexpectedly.'), { code: 'WORK_LOST', fault: String(why || '') }));
      pump();
    };
    entry.thread.on('error', lost);
    entry.thread.on('exit', () => lost('exit'));
    pool.push(entry);
    return entry;
  }

  function pump() {
    while (queue.length) {
      let entry = pool.find((e) => !e.job);
      if (!entry && pool.length < threads) {
        try {
          entry = startThread();
        } catch (err) {
          if (!pool.length) for (const job of queue.splice(0)) settle(job, false, Object.assign(new Error('The picture could not be worked on: this computer would not start the work.'), { code: 'WORK_LOST', fault: String(err) }));
          return;
        }
      }
      if (!entry) return;
      const job = queue.shift();
      clearTimeout(entry.timer);
      entry.job = job;
      entry.thread.postMessage({ id: job.id, job: job.name, args: job.args });
    }
  }

  /** Stop waiting for a job: one not begun is taken out; one being worked has its thread stopped, unless it is writing its file, which is let finish. */
  function abort(job) {
    const waiting = queue.indexOf(job);
    if (waiting >= 0) queue.splice(waiting, 1);
    const entry = pool.find((e) => e.job === job);
    if (entry) {
      if (job.writing) return;
      drop(entry);
      entry.job = null;
      entry.thread.terminate();
    }
    settle(job, false, Object.assign(new Error('The work on this picture was stopped: it took too long.'), { code: 'WORK_STOPPED' }));
    pump();
  }

  return {
    threads,
    stats,
    /**
     * One job (jobs.js: describe, describeMany, make, thumb), answered when it is done.
     * `signal` stops the wait for it; a job writing its new file is let finish.
     */
    run(name, args, { signal } = {}) {
      return new Promise((resolve, reject) => {
        if (closed) {
          reject(Object.assign(new Error('The picture could not be worked on: the work has been closed.'), { code: 'WORK_LOST' }));
          return;
        }
        const job = { id: nextId++, name, args, resolve, reject, signal, writing: false, settled: false, onAbort: null };
        if (signal) {
          job.onAbort = () => abort(job);
          if (signal.aborted) {
            settle(job, false, Object.assign(new Error('The work on this picture was stopped: it took too long.'), { code: 'WORK_STOPPED' }));
            return;
          }
          signal.addEventListener('abort', job.onAbort, { once: true });
        }
        queue.push(job);
        pump();
      });
    },
    /** Stop every thread; jobs not done are refused. */
    async close() {
      closed = true;
      for (const job of queue.splice(0)) settle(job, false, Object.assign(new Error('The picture could not be worked on: the work has been closed.'), { code: 'WORK_LOST' }));
      await Promise.all(pool.slice().map((entry) => {
        const job = entry.job;
        drop(entry);
        entry.job = null;
        if (job) settle(job, false, Object.assign(new Error('The picture could not be worked on: the work has been closed.'), { code: 'WORK_LOST' }));
        return entry.thread.terminate();
      }));
    },
  };
}

let shared = null;
/** The one host of this process: Pictures and Image share its threads. */
export function pictureHost() {
  return (shared ||= createPictureHost());
}

export { WORK_LIMITS, WRITES, formatForName, refusalOf } from './jobs.js';
