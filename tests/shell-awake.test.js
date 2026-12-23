// The computer held awake while on air or recording (B134): what each window
// asked for is held, and let go on every way out.
import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { createAwake, powerOf } from '../packages/office-shell/src/electron/awake.js';
import { fakePower } from '../packages/office-shell/src/electron/machine-fakes.js';
import { METHODS } from '../packages/office-shell/src/contract.js';

const windowOf = () => {
  const win = new EventEmitter();
  win.webContents = new EventEmitter();
  win.isDestroyed = () => false;
  return win;
};
const made = (o) => {
  const power = fakePower(o);
  const told = [];
  return { power, told, awake: createAwake({ power, tell: (win) => told.push(win) }) };
};

test('a picture keeps the screen on, a sound alone only the computer, and nothing else is held', () => {
  const { power, awake } = made();
  const win = windowOf();
  assert.deepEqual(awake.set(win, 'picture'), { held: 'picture', battery: false });
  assert.deepEqual(power.types(), ['prevent-display-sleep']);
  awake.set(win, 'picture');
  assert.equal(power.types().length, 1, 'asked twice, held once');
  awake.set(win, 'sound');
  assert.deepEqual(power.types(), ['prevent-app-suspension']);
  awake.set(win, null);
  assert.deepEqual(power.types(), []);
  assert.deepEqual(awake.set(win, 'anything'), { held: null, battery: false });
  assert.ok(METHODS.capture.includes('awake'));
});

test('it is let go when the window closes, its page crashes or its page is loaded again', () => {
  for (const [who, event] of [['win', 'closed'], ['page', 'render-process-gone'], ['page', 'did-navigate']]) {
    const { power, awake } = made();
    const win = windowOf();
    awake.set(win, 'picture');
    (who === 'win' ? win : win.webContents).emit(event);
    assert.deepEqual(power.types(), [], event);
    assert.equal(awake.busy(), false, event);
    // The same window can ask again, and nothing it was watched for is left behind.
    awake.set(win, 'sound');
    assert.deepEqual(power.types(), ['prevent-app-suspension'], event);
    awake.set(win, null);
    assert.equal(win.listenerCount('closed') + win.webContents.listenerCount('render-process-gone') + win.webContents.listenerCount('did-navigate'), 0, event);
  }
});

test('two windows hold for themselves', () => {
  const { power, awake } = made();
  const [a, b] = [windowOf(), windowOf()];
  const heard = [];
  const off = awake.onChange((busy) => heard.push(busy));
  awake.set(a, 'picture');
  awake.set(b, 'sound');
  awake.set(a, null);
  assert.deepEqual(power.types(), ['prevent-app-suspension']);
  assert.equal(awake.busy(), true);
  b.emit('closed');
  assert.equal(awake.busy(), false);
  assert.deepEqual(heard, [true, true, true, false]);
  off();
  awake.set(a, 'sound');
  assert.equal(heard.length, 4);
});

test('the battery is said once for each broadcast or recording, at its start or when the plug comes out', () => {
  const { power, told, awake } = made({ battery: true });
  const win = windowOf();
  assert.equal(awake.set(win, 'sound').battery, true);
  assert.equal(awake.set(win, 'picture').battery, false, 'the same one goes on');
  power.unplug();
  assert.deepEqual(told, []);
  awake.set(win, null);
  power.plug();
  assert.equal(awake.set(win, 'picture').battery, false);
  power.unplug();
  power.unplug();
  assert.deepEqual(told, [win]);
  awake.set(win, null);
  assert.equal(awake.set(win, 'picture').battery, true, 'the next one is told again');
});

test('a system that refuses, or has no word on its battery, never stops a broadcast', () => {
  const broken = () => { throw new Error('not here'); };
  const awake = createAwake({ power: { start: broken, stop: broken, onBattery: broken, whenOnBattery: broken } });
  const win = windowOf();
  assert.deepEqual(awake.set(win, 'picture'), { held: 'picture', battery: false });
  assert.deepEqual(awake.set(win, null), { held: null, battery: false });
  assert.deepEqual(createAwake().set(win, 'picture'), { held: 'picture', battery: false });
});

test('a check run\'s stand-in stays when the shell gives the computer\'s own', () => {
  const awake = createAwake();
  const power = fakePower();
  const calls = [];
  const system = powerOf({ powerMonitor: { isOnBatteryPower: () => false, on: () => {} }, powerSaveBlocker: { start: (type) => { calls.push(type); return 7; }, stop: (id) => calls.push(id) } });
  awake.use({ power });
  awake.use({ system });
  awake.set(windowOf(), 'picture');
  assert.deepEqual([power.types(), calls], [['prevent-display-sleep'], []]);
  const real = createAwake();
  real.use({ system });
  const win = windowOf();
  real.set(win, 'sound');
  real.set(win, null);
  assert.deepEqual(calls, ['prevent-app-suspension', 7]);
});
