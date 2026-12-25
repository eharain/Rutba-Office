// The online version of Rutba Office, served from this computer.
//
//   npm run online                          http://127.0.0.1:8790
//   npm run online -- --files D:/Papers     where the drive is kept
//   npm run online -- --port 9000
//   npm run online -- --config office.json  a server with sign-in, for others (docs/ONLINE-SERVER.md)
//   npm run online -- --parts ./my-parts.js --host 0.0.0.0 --origin https://office.example.org
//
// With no parts of its own it is for development: one person, no sign-in, a
// drive in a folder, and only this computer can reach it. A parts module exports
// `identity`, `access`, `storage` and `leases`, and may export `settings` and `callers`
// (docs/ONLINE.md).

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createOnlineOffice } from '@rutba/office-online';
import { developmentParts } from '@rutba/office-online/parts';
import { readConfig } from './config.js';
import { command, startServer } from './server.js';

const here = path.dirname(fileURLToPath(import.meta.url));

const COMMANDS = {
  copy: { type: 'boolean' }, check: { type: 'boolean' }, people: { type: 'boolean' },
  invite: { type: 'string' }, days: { type: 'string' }, remove: { type: 'string' }, 'let-in': { type: 'string' },
};

/** Ends the server once, whole: the engines first, then what they wrote to. */
function stopWith(close) {
  let going = false;
  const stop = async () => {
    if (going) return;
    going = true;
    let code = 0;
    await close().catch((err) => {
      console.error(err.message);
      code = 1;
    });
    process.exit(code);
  };
  process.on('SIGINT', stop);
  process.on('SIGTERM', stop);
  // Windows has no SIGTERM: whoever started this as a child says it by message.
  process.on('message', (m) => { if (m === 'stop') stop(); });
}

async function main() {
  const { values: given } = parseArgs({ options: {
    config: { type: 'string' }, ...COMMANDS,
    files: { type: 'string' }, data: { type: 'string' }, port: { type: 'string' }, host: { type: 'string' },
    origin: { type: 'string' }, parts: { type: 'string' }, source: { type: 'string' },
  } });
  const asked = Object.keys(given).filter((name) => name !== 'config' && name !== 'days');
  let config = null;
  if (given.config !== undefined) {
    const other = asked.find((name) => !COMMANDS[name]);
    if (other) throw new Error(`--${other} does not go with --config: set it in the file.`);
    if (asked.length > 1) throw new Error(`One at a time: ${asked.map((name) => `--${name}`).join(', ')}`);
    config = readConfig(given.config);
    if (asked.length) {
      process.exitCode = await command(config, given);
      return;
    }
  } else if (asked.some((name) => COMMANDS[name])) throw new Error(`--${asked.find((name) => COMMANDS[name])} needs the configuration of the server: --config <file>`);

  const files = path.resolve(given.files || path.join(os.homedir(), 'Rutba Office Online'));
  const data = path.resolve(given.data || path.join(os.homedir(), '.rutba-office-online'));
  const program = path.resolve(here, '..', 'desktop', 'build', 'out');
  if (!fs.existsSync(path.join(program, 'app.js'))) throw new Error('The program is not built yet. Run: npm run online (it builds both parts first)');
  const browser = path.join(here, 'build', 'out');
  if (!fs.existsSync(path.join(browser, 'bridge.js'))) throw new Error('The browser part is not built yet. Run: npm run online (it builds both parts first)');

  if (config) {
    const running = await startServer(config, { program, browser });
    const { address, port } = running.server.address();
    console.log(`Rutba Office is at ${config.origin}, listening on ${address.includes(':') ? `[${address}]` : address}:${port}, with its drive in ${config.files}`);
    stopWith(running.close);
    return;
  }

  let parts;
  if (given.parts) {
    const own = await import(pathToFileURL(path.resolve(given.parts)).href);
    parts = { identity: own.identity, access: own.access, storage: own.storage, leases: own.leases, settings: own.settings, callers: own.callers };
  } else {
    fs.mkdirSync(files, { recursive: true });
    parts = developmentParts({ folder: files });
  }
  const office = await createOnlineOffice({ data, program, browser, origin: given.origin || null, ...(given.source ? { source: given.source } : {}), ...parts, log: (...said) => console.error(...said) });
  const server = await office.listen({ port: Number(given.port ?? 8790), host: given.host ?? '127.0.0.1' });
  const { address, port } = server.address();
  console.log(`Rutba Office is at ${given.origin || `http://${address.includes(':') ? `[${address}]` : address}:${port}`}${given.parts ? '' : `, with its drive in ${files}`}`);

  stopWith(async () => {
    await office.close();
    if (!given.parts) parts.storage.close();
  });
}

main().catch((err) => {
  console.error(err.message);
  process.exitCode = 1;
});
