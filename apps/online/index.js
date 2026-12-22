// The online version of Rutba Office, served from this computer.
//
//   npm run online                          http://127.0.0.1:8790
//   npm run online -- --files D:/Papers     where the drive is kept
//   npm run online -- --port 9000
//   npm run online -- --parts ./my-parts.js --host 0.0.0.0 --origin https://office.example.org
//
// With no parts of its own it is for development: one person, no sign-in, a
// drive in a folder, and only this computer can reach it. A parts module exports
// `identity`, `access`, `storage` and `leases`, and may export `settings`
// (docs/ONLINE.md).

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createOnlineOffice } from '@rutba/office-online';
import { developmentParts } from '@rutba/office-online/parts';

const here = path.dirname(fileURLToPath(import.meta.url));

async function main() {
  const { values: given } = parseArgs({ options: {
    files: { type: 'string' }, data: { type: 'string' }, port: { type: 'string', default: '8790' }, host: { type: 'string', default: '127.0.0.1' },
    origin: { type: 'string' }, parts: { type: 'string' }, source: { type: 'string' },
  } });
  const files = path.resolve(given.files || path.join(os.homedir(), 'Rutba Office Online'));
  const data = path.resolve(given.data || path.join(os.homedir(), '.rutba-office-online'));
  const program = path.resolve(here, '..', 'desktop', 'build', 'out');
  if (!fs.existsSync(path.join(program, 'app.js'))) throw new Error('The program is not built yet. Run: npm run online (it builds both parts first)');
  const browser = path.join(here, 'build', 'out');
  if (!fs.existsSync(path.join(browser, 'bridge.js'))) throw new Error('The browser part is not built yet. Run: npm run online (it builds both parts first)');

  let parts;
  if (given.parts) {
    const own = await import(pathToFileURL(path.resolve(given.parts)).href);
    parts = { identity: own.identity, access: own.access, storage: own.storage, leases: own.leases, settings: own.settings };
  } else {
    fs.mkdirSync(files, { recursive: true });
    parts = developmentParts({ folder: files });
  }
  const office = await createOnlineOffice({ data, program, browser, origin: given.origin || null, ...(given.source ? { source: given.source } : {}), ...parts, log: (...said) => console.error(...said) });
  const server = await office.listen({ port: Number(given.port), host: given.host });
  const { address, port } = server.address();
  console.log(`Rutba Office is at ${given.origin || `http://${address.includes(':') ? `[${address}]` : address}:${port}`}${given.parts ? '' : `, with its drive in ${files}`}`);

  let going = false;
  const stop = async () => {
    if (going) return;
    going = true;
    await office.close();
    if (!given.parts) parts.storage.close();
    process.exit(0);
  };
  process.on('SIGINT', stop);
  process.on('SIGTERM', stop);
}

main().catch((err) => {
  console.error(err.message);
  process.exitCode = 1;
});
