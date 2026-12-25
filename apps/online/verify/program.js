// The program as a person starts it, for the browser checks: started, stopped as
// Ctrl+C stops it, or ended without warning, and everything it left cleared away.

import { spawn } from 'node:child_process';
import net from 'node:net';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { removeTreeAsync } from '@rutba/office-shell/electron/remove-tree';

const command = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'index.js');
const running = new Set();

/** Starts it, and answers when it says where it is. */
export async function startProgram(...args) {
  const child = spawn(process.execPath, [command, ...args], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe', 'ipc'] });
  let said = '';
  const gone = new Promise((resolve) => { child.once('exit', resolve); });
  child.stderr.on('data', (b) => { said += b; });
  const program = {
    said: () => said,
    /** Whole: the engines have ended when this answers. */
    async stop() {
      if (child.connected) child.send('stop', () => {});
      const late = setTimeout(() => child.kill(), 30_000);
      const code = await gone;
      clearTimeout(late);
      running.delete(program);
      if (code !== 0) throw new Error(`the server did not stop well (${code}): ${said}`);
    },
    /** As when the power goes. */
    async kill() {
      child.kill();
      await gone;
      running.delete(program);
    },
  };
  running.add(program);
  program.at = await new Promise((resolve, reject) => {
    child.stdout.on('data', (b) => {
      said += b;
      const m = /is at (http:\/\/[\w.]+:\d+)/.exec(said);
      if (m) resolve(m[1]);
    });
    gone.then(() => { running.delete(program); reject(new Error(`the server stopped: ${said}`)); });
  });
  program.port = Number(new URL(program.at).port);
  return program;
}

/** One of its commands, to the end. */
export function ask(...args) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [command, ...args], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let said = '';
    for (const from of [child.stdout, child.stderr]) from.on('data', (b) => { said += b; });
    child.once('close', (code) => (code ? reject(new Error(`${args.join(' ')} ended with ${code}: ${said}`)) : resolve(said)));
  });
}

/**
 * What else was started is closed, a browser say, every server still there is stopped, and then their folder goes. One that
 * fails holds up none of the others: a server left behind would keep the whole run waiting for ever. The first failure is
 * still said. An engine whose server was killed ends a moment after it.
 */
export async function clearUp(folder, ...others) {
  const ended = await Promise.allSettled(others.map(async (o) => o?.close()));
  ended.push(...await Promise.allSettled([...running].map((p) => p.stop())));
  ended.push(...await Promise.allSettled([removeTreeAsync(folder, { retries: 20, delayMs: 100 })]));
  const bad = ended.find((e) => e.status === 'rejected');
  if (bad) throw bad.reason;
}

export const freePort = () => new Promise((resolve) => {
  const server = net.createServer().listen(0, '127.0.0.1', () => {
    const { port } = server.address();
    server.close(() => resolve(port));
  });
});
