// B196: what the window says while a broadcast runs, and before it.
import test from 'node:test';
import assert from 'node:assert/strict';
import { LiveNotices, lineTrouble, QUIET_MS } from '../packages/stream/src/notices.js';

/** A broadcast looked at once a second: `at(s)` gives what is different at that second. */
function run(seconds, at) {
  const n = new LiveNotices();
  const out = [];
  let frames = 0;
  for (let s = 0; s <= seconds; s++) {
    const o = { made: 30, line: '', state: 'live', heard: true, level: 0.2, open: true, ...at(s) };
    frames += o.made;
    out.push(n.look({ now: 1000 + s * 1000, open: o.open, fps: 30, heard: o.heard, level: o.level, encoders: o.open ? [{ shape: 'wide', frames }] : [], destinations: o.open ? [{ id: 'a', state: o.state, line: o.line }] : [] }));
  }
  return out;
}
const changes = (list) => list.filter((x, i) => i && JSON.stringify(x) !== JSON.stringify(list[i - 1])).length;

test('a broadcast that goes well says nothing', () => {
  assert.ok(run(60, () => ({})).every((x) => !x.line && !x.computer && !x.sound));
});

test('a line that is behind or has stopped is said at once, by stream, and goes when it has been well for some seconds', () => {
  const out = run(30, (s) => ({ line: s >= 5 && s < 8 ? 'behind' : s >= 8 && s < 12 ? 'stopped' : '' }));
  assert.deepEqual(out[5].line, { how: 'behind', ids: ['a'] });
  assert.deepEqual(out[8].line, { how: 'stopped', ids: ['a'] });
  assert.equal(out[14].line?.how, 'stopped');
  assert.equal(out[17].line, null);
});

test('a line that comes and goes does not make the words flicker', () => {
  const line = run(40, (s) => ({ line: s >= 5 && s < 30 && s % 3 === 0 ? 'behind' : '' })).map((x) => x.line);
  assert.equal(changes(line), 2);
});

test('the worst is said, and a stream that is joining again is one that has stopped; one that is only starting is not', () => {
  assert.deepEqual(lineTrouble([{ id: 'a', state: 'live', line: 'behind' }, { id: 'b', state: 'reconnecting', line: '' }]), { how: 'stopped', ids: ['b'] });
  assert.equal(lineTrouble([{ id: 'a', state: 'connecting', line: '' }, { id: 'b', state: 'waiting' }, { id: 'c', state: 'error' }]), null);
});

test('a computer that makes too few pictures is said after some seconds, not for one slow second, and goes when it keeps up', () => {
  const out = run(60, (s) => ({ made: s === 5 || (s >= 20 && s < 35) ? 12 : 30 }));
  assert.ok(out.slice(0, 24).every((x) => !x.computer));
  assert.ok(out[27].computer);
  assert.ok(out[38].computer);
  assert.ok(!out[45].computer);
  assert.equal(changes(out.map((x) => x.computer)), 2);
});

test('a computer on the edge does not make the words flicker', () => {
  const out = run(60, (s) => ({ made: s < 10 ? 30 : s % 2 ? 20 : 24 }));
  assert.equal(changes(out.map((x) => x.computer)), 1);
});

test('a picture turned on in the middle of a broadcast is not taken for a slow computer', () => {
  const n = new LiveNotices();
  let wide = 0;
  let tall = 0;
  for (let s = 0; s < 40; s++) {
    wide += 30;
    if (s >= 10) tall += 30;
    const r = n.look({ now: s * 1000, open: true, fps: 30, heard: true, level: 0.2, encoders: [{ shape: 'wide', frames: wide }, ...(s >= 10 ? [{ shape: 'tall', frames: tall }] : [])] });
    assert.ok(!r.computer, `second ${s}`);
  }
});

test('a picture told to be made at half the rate for a poor line is not taken for a slow computer, and one below even that is (S73)', () => {
  const go = (perLook) => {
    const n = new LiveNotices();
    let frames = 0;
    const said = [];
    for (let s = 0; s < 60; s++) {
      const fewer = s >= 10;
      frames += fewer ? perLook : 30;
      said.push(Boolean(n.look({ now: s * 1000, open: true, fps: 30, heard: true, level: 0.2, encoders: [{ shape: 'wide', frames, ...(fewer ? { every: 2 } : {}) }] }).computer));
    }
    return said;
  };
  assert.ok(go(15).every((x) => !x));
  assert.ok(go(8).at(-1));
});

test('no sound is said before Go live and during the broadcast, and goes as soon as there is some', () => {
  const out = run(30, (s) => ({ open: s >= 10, heard: s >= 20 }));
  assert.equal(out[1].sound, null);
  assert.equal(out[2].sound, 'none');
  assert.equal(out[10].sound, 'none');
  assert.equal(out[19].sound, 'none');
  assert.equal(out[20].sound, null);
});

test('a sound that is on and gives nothing at all is said after a while, and a quiet room is not', () => {
  const s0 = QUIET_MS / 1000;
  const dead = run(s0 + 10, () => ({ level: 0 }));
  assert.equal(dead[s0 - 1].sound, null);
  assert.equal(dead[s0 + 3].sound, 'quiet');
  assert.ok(run(s0 + 10, () => ({ level: 0.0004 })).every((x) => !x.sound));
});

test('the broadcast ended: the words about its line and this computer go with it', () => {
  const out = run(20, (s) => ({ open: s < 12, line: 'stopped', made: 5 }));
  assert.ok(out[11].line && out[11].computer);
  assert.ok(!out[12].line && !out[12].computer);
});
