// Runs the browser checks, a file of them beside the other, keeps all they said
// in a file, and ends with 1 when anything in them failed.
//
//   node apps/online/verify/run.js [name ...]     only the files with these names
//
// Node's own runner ends with 0 when every check passed and only the clearing up
// after them failed. That is a failure too: it means something was left running.

import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const only = process.argv.slice(2);
const files = fs.readdirSync(here).filter((f) => f.endsWith('.test.js') && (!only.length || only.some((n) => f.startsWith(n))));
const logs = path.resolve(here, '..', 'build', 'out', 'verify');
fs.mkdirSync(logs, { recursive: true });
// The last ten are enough to look back at.
for (const old of fs.readdirSync(logs).filter((f) => f.endsWith('.txt')).sort().slice(0, -9)) fs.rmSync(path.join(logs, old), { force: true });
const log = path.join(logs, `${new Date().toISOString().slice(0, 19).replace(/[T:]/g, '-')}-${process.pid}.txt`);

const began = Date.now();
const child = spawn(process.execPath, ['--test', '--test-reporter=tap', ...files.map((f) => path.join(here, f))], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
let said = '';
for (const from of [child.stdout, child.stderr]) {
  from.setEncoding('utf8');
  from.on('data', (text) => {
    said += text;
    fs.appendFileSync(log, text);
  });
}
const code = await new Promise((resolve) => { child.once('close', resolve); });
const lines = said.split(/\r?\n/);
const failed = lines.filter((l) => /^\s*not ok /.test(l));
const passed = lines.filter((l) => /^ {4}ok /.test(l));
for (const l of passed) console.log(l.trim());
for (const l of failed) console.log(l.trim());
if (failed.length || code) {
  const at = lines.findIndex((l) => /^\s*not ok /.test(l));
  console.log(lines.slice(at, at + 40).join('\n'));
}
console.log(`${passed.length} passed, ${failed.length} not ok, ${Math.round((Date.now() - began) / 1000)} seconds. All of it is in ${log}`);
process.exit(failed.length || code || !passed.length ? 1 : 0);
