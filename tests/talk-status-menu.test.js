// The status menu in Talk (B277): it is given to the panel as the controls the
// panel draws in its heading, no window gives a panel controls it does not
// draw, and the window is told the status that was picked.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createTalkService } from '../apps/desktop/main/talk.js';

const renderer = new URL('../apps/desktop/renderer/', import.meta.url);
const read = (url) => fs.readFileSync(url, 'utf8').replace(/\r\n/g, '\n');

/** The opening tag of every use of a component: its text up to the `>` that ends it, braces and quotes minded. */
function tags(source, name) {
  const found = [];
  for (const m of source.matchAll(new RegExp(`<${name}(?=[\\s>/])`, 'g'))) {
    let depth = 0;
    let i = m.index + m[0].length;
    for (; i < source.length; i++) {
      if (source[i] === '{') depth += 1;
      else if (source[i] === '}') depth -= 1;
      else if (source[i] === '>' && depth === 0) break;
    }
    found.push(source.slice(m.index, i));
  }
  return found;
}
/** The names of the props given in an opening tag, leaving out what is inside their values. */
function props(tag) {
  let depth = 0;
  let flat = '';
  for (const c of tag) {
    if (c === '{') depth += 1;
    if (depth === 0) flat += c;
    if (c === '}') depth -= 1;
  }
  return [...flat.replace(/"[^"]*"/g, '').matchAll(/\s([\w-]+)(?==)/g)].map((m) => m[1]);
}

test('every window gives a panel only what the panel draws', () => {
  const ui = read(new URL('../packages/office-ui/src/index.js', import.meta.url));
  const taken = /export function Panel\(\{([^}]*)\}/.exec(ui);
  assert.ok(taken, 'office-ui has Panel');
  const known = new Set([...taken[1].split(',').map((p) => p.trim().split(/[\s=:]/)[0]), 'key']);
  let seen = 0;
  for (const file of fs.readdirSync(renderer, { recursive: true })) {
    if (!String(file).endsWith('.js')) continue;
    const source = read(new URL(String(file).replace(/\\/g, '/'), renderer));
    if (!/import \{[^}]*\bPanel\b[^}]*\} from '@rutba\/office-ui'/.test(source)) continue;
    for (const tag of tags(source, 'Panel')) {
      seen += 1;
      for (const p of props(tag)) assert.ok(known.has(p), `${file}: Panel is given ${p}, which it does not draw`);
    }
  }
  assert.ok(seen > 10, `panels looked at: ${seen}`);
  const talk = tags(read(new URL('apps/talk.js', renderer)), 'Panel').filter((tag) => tag.includes('tk-presence'));
  assert.equal(talk.length, 1, 'the status menu is in a panel');
  assert.ok(props(talk[0]).includes('actions'), 'among the controls of its heading');
});

test('the window is told the status picked, online or not, and it goes to the introducer', (_, done) => {
  const kept = new Map();
  const map = (m) => ({ get: (k, d) => (m.has(k) ? m.get(k) : d), set: (k, v) => m.set(k, v), delete: (k) => m.delete(k) });
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'talk-status-'));
  const sent = [];
  const told = [];
  const svc = createTalkService({
    stores: { settings: map(kept), secrets: map(new Map([['talk.token', 'amira']])) },
    dataDir,
    broadcast: (name, payload) => { if (name === 'talk:state') told.push(payload.presence); },
    connect: () => {
      const ws = { readyState: 1, close() {}, send: (text) => {
        const msg = JSON.parse(text);
        sent.push(msg);
        if (msg.type === 'hello') setImmediate(() => ws.onmessage({ data: JSON.stringify({ type: 'welcome', me: { id: 'u-a', name: 'Amira Khan' }, contacts: [], requests: { incoming: [], outgoing: [] } }) }));
      } };
      setImmediate(() => ws.onopen());
      return ws;
    },
  });
  (async () => {
    try {
      svc.resume();
      for (let i = 0; i < 100 && svc.state().phase !== 'online'; i++) await new Promise((r) => setTimeout(r, 5));
      assert.equal(svc.state().phase, 'online');
      told.length = 0;
      svc.send({ type: 'presence', presence: 'busy' });
      assert.equal(told.at(-1), 'busy', 'the window is told at once');
      assert.equal(svc.state().presence, 'busy');
      assert.deepEqual(sent.at(-1), { type: 'presence', presence: 'busy' });
      done();
    } catch (err) {
      done(err);
    } finally {
      svc.stop?.();
      fs.rmSync(dataDir, { recursive: true, force: true });
    }
  })();
});
