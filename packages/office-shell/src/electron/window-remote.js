// One of Office's windows, driven by the AI tools: the window says it listens
// (capture.remoteListen), a request goes to it as a capture:command, and its
// answer comes back by capture.remoteReply. The Recorder (recorder-remote.js)
// and Live Broadcast (live-remote.js) each have one. What a request does is the
// window's own, as when a person presses its buttons.
//
// The window manager is handed in when the shell's services are built (ipc.js).

import { CHANNEL_PREFIX } from '../contract.js';

const refusal = (message) => Object.assign(new Error(message), { refusal: true });

/**
 * @param {object} o
 * @param {string} o.app  the window's app key
 * @param {string} o.title  its name, in the sentences
 * @param {Record<string, number>} o.wait  `ready` and `state`, and longer ones per op
 * @param {(op: string) => boolean} [o.opens]  whether a request may open a window when none is open
 * @param {(op: string) => any} o.closed  what a request answers with none open and none to open: a value, or a refusal thrown
 * @param {(n: number) => number|string} [o.replyId]  names a request, so two remotes never share one
 */
export function createWindowRemote({ app, title, wait, opens = () => false, closed, replyId = (n) => n }) {
  let windows = null;
  let next = 1;
  const pending = new Map();
  // Windows that have said they listen, by window id.
  const ready = new Set();
  const readyWaiters = [];

  const found = () => {
    const w = windows?.findByApp(app);
    return w && !w.isDestroyed() ? w : null;
  };

  /** The window, opened when there is none and `open`, once it listens. */
  async function windowFor({ open }) {
    let w = found();
    if (!w) {
      if (!open) return null;
      if (!windows) throw new Error(`${title} cannot be opened yet: Rutba Office is still starting.`);
      windows.open({ app });
      w = found();
      if (!w) throw new Error(`${title} did not open.`);
    }
    if (ready.has(w.id)) return w;
    await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`${title} opened but did not answer.`)), wait.ready);
      readyWaiters.push({ id: w.id, done: () => { clearTimeout(timer); resolve(); } });
    });
    return w;
  }

  return {
    attach(manager) { windows = manager; },

    /** The window said it listens (or, gone, no longer does). */
    listening(win, on) {
      if (!win) return;
      if (!on) { ready.delete(win.id); return; }
      ready.add(win.id);
      win.once('closed', () => ready.delete(win.id));
      for (let i = readyWaiters.length - 1; i >= 0; i--) {
        if (readyWaiters[i].id === win.id) { readyWaiters[i].done(); readyWaiters.splice(i, 1); }
      }
    },

    /** The window's answer to request `reply`: false when the request is not this remote's. */
    answer({ reply, result = null, error = null }) {
      const p = pending.get(reply);
      if (!p) return false;
      pending.delete(reply);
      clearTimeout(p.timer);
      if (error) p.reject(refusal(String(error)));
      else p.resolve(result);
      return true;
    },

    /** `op` asked of the window, opening one only when `opens(op)`. */
    async ask(op, args = {}) {
      const w = await windowFor({ open: opens(op) });
      if (!w) return closed(op);
      const reply = replyId(next++);
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => { pending.delete(reply); reject(new Error(`${title} did not answer ${op} in time.`)); }, wait[op] || wait.state);
        pending.set(reply, { resolve, reject, timer });
        w.webContents.send(`${CHANNEL_PREFIX}/event/capture:command`, { command: 'remote', op, args, reply });
      });
    },
  };
}
