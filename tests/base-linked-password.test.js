// The bar above a table linked to a database engine offers Password whenever
// the table could not be opened, whatever the reason and whether or not its
// link has SSL and a password kept: SSL can only be turned off from there
// (B276).

import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { transformSync } from 'esbuild';

const source = fs.readFileSync(new URL('../apps/desktop/renderer/apps/base/links.js', import.meta.url), 'utf8').replace(/\r\n/g, '\n');

/** The bar, taken from its own source and built, with the window's controls stood in for. */
function bar() {
  const m = /\/\*\*(?:(?!\*\/)[\s\S])*\*\/\nexport function LinkedBar[\s\S]*?\n\}\n/.exec(source);
  assert.ok(m, 'links.js has the bar');
  const { code } = transformSync(m[0].replace('export function', 'function'), { loader: 'jsx', jsx: 'transform', jsxFactory: 'React.createElement' });
  const Button = ({ label, className }) => React.createElement('button', { className }, label);
  const Icon = () => null;
  const Select = ({ children, className }) => React.createElement('select', { className }, children);
  const t = (key) => key;
  const tn = (n, key) => key;
  return new Function('React', 'useEffect', 'useState', 'Button', 'Icon', 'Select', 't', 'tn', 'whenWords', 'everyWords', `${code}\nreturn LinkedBar;`)(React, () => {}, React.useState, Button, Icon, Select, t, tn, () => '', () => '');
}

const html = (table, link = {}) => renderToStaticMarkup(React.createElement(bar(), {
  shell: {}, table: 'Sales', onChanged() {}, onPassword() {}, toast() {},
  db: { id: 1, links: [{ id: 'l1', name: 'Till', ...link }], tables: [{ name: 'Sales', linked: 'l1', key: 'id', ...table }] },
}));

test('a linked table that could not be opened offers Password, for every reason and in both ways of linking', () => {
  for (const mode of ['copy', 'live']) {
    for (const linkError of ['Its password is not kept on this computer.', 'The server does not support SSL connections', 'connect ECONNREFUSED 127.0.0.1:9', 'timeout expired']) {
      for (const link of [{}, { settings: { ssl: true }, hasPassword: true }, { settings: { ssl: false }, hasPassword: true }]) {
        assert.match(html({ mode, linkError }, link), /bs-linked-password/, `${mode}, "${linkError}", ${JSON.stringify(link)}`);
      }
    }
  }
});

test('one that was opened does not', () => {
  for (const mode of ['copy', 'live']) assert.doesNotMatch(html({ mode, linkError: '' }), /bs-linked-password/, mode);
});
