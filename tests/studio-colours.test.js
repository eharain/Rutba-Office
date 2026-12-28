// Words over a coloured ground in the Recorder and Live Broadcast, worked out
// from the style sheets in the light and the dark theme: the saved setups bar
// and the Trying badge (B279), and the teleprompter's Edit button (B288).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (file) => fs.readFileSync(path.join(ROOT, file), 'utf8').replace(/\r\n/g, '\n').replace(/\/\*[\s\S]*?\*\//g, '');
const THEME = read('packages/office-ui/src/theme.css');
const block = (css, selector) => {
  const at = css.indexOf(`\n${selector} {`);
  assert.ok(at >= 0, `${selector} is there`);
  return css.slice(css.indexOf('{', at) + 1, css.indexOf('}', at));
};
const valueOf = (rule, name) => new RegExp(`(?:^|[;\\s])${name}: ([^;]+);`).exec(rule)?.[1];

function themed(dark) {
  const sheets = [...(dark ? [block(THEME, ":root[data-theme='dark']")] : []), block(THEME, ':root')];
  const colour = (value) => {
    let m;
    if ((m = /^var\(--([\w-]+)(?:, .*)?\)$/.exec(value))) {
      const found = sheets.map((s) => valueOf(s, `--${m[1]}`)).find(Boolean);
      assert.ok(found, `--${m[1]} is a colour of the theme`);
      return colour(found);
    }
    if ((m = /^color-mix\(in srgb, (.+) (\d+)%, (.+)\)$/.exec(value))) {
      const [a, b, part] = [colour(m[1]), colour(m[3]), Number(m[2]) / 100];
      return a.map((v, i) => v * part + b[i] * (1 - part));
    }
    if (value === 'black' || value === 'white') return value === 'black' ? [0, 0, 0] : [255, 255, 255];
    m = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(value);
    assert.ok(m, `${value} can be read`);
    const hex = m[1].length === 3 ? [...m[1]].map((c) => c + c).join('') : m[1];
    return [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  };
  return colour;
}
const light = (rgb) => rgb.map((v) => v / 255).map((v) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)).reduce((n, v, i) => n + v * [0.2126, 0.7152, 0.0722][i], 0);
const contrast = (a, b) => { const [x, y] = [light(a), light(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };

const STUDIO = read('apps/desktop/renderer/studio/css.js');
const BAR = read('apps/desktop/renderer/studio/live-bar.js');
const PROMPTER = read('apps/desktop/renderer/recording/css.js');
const WORDS = [
  ['the saved setups bar', block(STUDIO, '.st-band.saved'), block(STUDIO, '.st-band.saved')],
  ['its close button', block(STUDIO, '.st-band-close'), block(STUDIO, '.st-band.saved')],
  ['the Trying badge', block(BAR, '.lv-air.trying'), block(BAR, '.lv-air.trying')],
  ["the teleprompter's Edit button", block(PROMPTER, '.rec-prompter-head .rec-prompter-edit'), block(PROMPTER, '.rec-prompter')],
];

for (const dark of [false, true]) {
  test(`words over a coloured ground read 4.5:1 in the ${dark ? 'dark' : 'light'} theme`, () => {
    const colour = themed(dark);
    for (const [name, words, ground] of WORDS) {
      const ratio = contrast(colour(valueOf(words, 'color')), colour(valueOf(ground, 'background')));
      assert.ok(ratio >= 4.5, `${name}: ${ratio.toFixed(2)}`);
    }
  });
}
