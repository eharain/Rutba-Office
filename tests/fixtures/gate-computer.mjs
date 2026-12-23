// The computer a test gives the gate, preloaded with `node --import`: on the
// mains or on its battery (GATE_TEST_BATTERY: 2 or 1), with so much memory
// free (GATE_TEST_FREE_GB). With GATE_TEST_STOP=1 the gate is ended where it
// would begin its first pass, so a test of its start never runs the checks.
import { createRequire, syncBuiltinESMExports } from 'node:module';

const require = createRequire(import.meta.url);
const os = require('node:os');
const fs = require('node:fs');
const cp = require('node:child_process');

const { GATE_TEST_BATTERY: battery, GATE_TEST_FREE_GB: free, GATE_TEST_STOP: stop } = process.env;
if (free) os.freemem = () => Number(free) * 2 ** 30;
const execFileSync = cp.execFileSync;
cp.execFileSync = (file, args, ...rest) => (battery && (args || []).some?.((a) => /Win32_Battery/.test(a)) ? `${battery}\r\n` : execFileSync(file, args, ...rest));
if (stop) {
  const say = console.log;
  // The first line of a pass, or the first of its processes: the gate has started.
  const spawn = cp.spawn;
  cp.spawn = (file, args, options) => {
    if (/powershell/i.test(file) && (args || []).includes('-EncodedCommand')) return spawn(file, args, options);
    say(`THE GATE STARTED: ${file} ${(args || []).slice(0, 3).join(' ')}`);
    process.exit(77);
  };
}
syncBuiltinESMExports();
