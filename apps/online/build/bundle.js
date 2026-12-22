// The browser's half of the online version: the window's shell and the first
// page. The program itself is the desktop's own bundle (apps/desktop/build).
//
//   node build/bundle.js

import esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const browser = path.resolve(here, '..', '..', '..', 'packages', 'office-online', 'browser');
export const OUT = path.join(here, 'out');

/** Only the labels these pages use, not the whole program's. */
const labels = {
  name: 'labels',
  setup(build) {
    build.onLoad({ filter: /catalogues[\\/]keys\.js$/ }, async ({ path: file }) => {
      const { default: all } = await import(pathToFileURL(file).href);
      const text = fs.readdirSync(browser).filter((f) => f.endsWith('.js')).map((f) => fs.readFileSync(path.join(browser, f), 'utf8')).join('\n');
      const used = [...text.matchAll(/\bt\(\s*'([^']+)'/g)].map((m) => m[1]);
      const missing = used.filter((k) => !Object.hasOwn(all, k));
      if (missing.length) throw new Error(`These labels have no key: ${missing.join(', ')}. Run node tools/extract-messages.mjs, then node tools/to-keys.mjs.`);
      return { contents: `export default ${JSON.stringify(Object.fromEntries(used.map((k) => [k, all[k]])))};`, loader: 'js' };
    });
  },
};

export async function build({ dev = false, out = OUT } = {}) {
  await esbuild.build({
    entryPoints: ['bridge.js', 'start.js', 'bridge.css', 'start.css'].map((f) => path.join(browser, f)),
    outdir: out,
    bundle: true,
    format: 'esm',
    platform: 'browser',
    target: ['chrome120', 'firefox121', 'safari17'],
    minify: !dev,
    legalComments: 'none',
    logLevel: 'warning',
    plugins: [labels],
  });
  return out;
}

if (process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href) await build({ dev: process.argv.includes('--dev') });
