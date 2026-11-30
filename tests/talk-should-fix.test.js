// B12 and B14 (2.29.0): the rest of Talk's "Should fix" lists of the screen review of 22 November.
//
// Talk says once that it connects by itself as Office
// starts; Settings has the gear, not Relays; a ring can be silenced without declining, Busy makes no
// ring, and a ring goes when the connection drops; the studio asks a guest to mute and can cut their
// sound itself, draws a guest whose connection dropped as "Reconnecting…", and looks at a meeting
// before going in; Talk's own Meet now can be recorded; the end of a recording is said; and blocked
// people who cannot be unblocked offline are told why.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { t } from '@rutba/office-ui/messages';
import { airEndedText, airText } from '../apps/desktop/renderer/apps/talk/meet-lines.js';
import { GuestSources } from '../apps/desktop/renderer/studio/guest-source.js';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const read = (rel) => fs.readFileSync(path.join(HERE, '..', rel), 'utf8');

/** A page that only draws cards: each fillText noted. */
function cardDoc() {
  const drawn = [];
  const g = { beginPath() {}, arc() {}, fill() {}, fillRect() {}, fillText: (text) => drawn.push(text) };
  return { drawn, doc: { createElement: () => ({ getContext: () => g }) } };
}

test('the studio draws a guest whose connection dropped as their card saying so, never their last frame', () => {
  const { drawn, doc } = cardDoc();
  const g = new GuestSources({ audio: () => null, local: () => null, air: () => null, doc });
  const seat = { kind: 'guest', ref: 'seat-1', on: true };
  const amira = { id: 'u-amira', name: 'Amira Khan' };
  g.set({ 'seat-1': amira }, [{ ...amira, connected: false }]);
  assert.equal(g.reconnecting('u-amira'), false, 'still coming in, not reconnecting');
  g.set({ 'seat-1': amira }, [{ ...amira, connected: true, camera: true }]);
  assert.equal(g.reconnecting('u-amira'), false);
  g.set({ 'seat-1': amira }, [{ ...amira, connected: false, camera: true }]);
  assert.equal(g.reconnecting('u-amira'), true);
  assert.equal(g.picture(seat), null, 'no picture, so no frozen frame');
  assert.ok(g.drawable(seat), 'a card instead');
  assert.ok(drawn.includes(t('Reconnecting…')) && drawn.includes('Amira Khan'));
  g.set({}, []);
  assert.equal(g.reconnecting('u-amira'), false, 'gone is gone, not reconnecting');
});

test('the host can cut a guest\'s sound from what goes out, and let it in again; Mute only asks', () => {
  const g = new GuestSources({ audio: () => null, local: () => null, air: () => null, doc: null });
  const ben = { id: 'u-ben', name: 'Ben Ortiz' };
  g.set({ 'seat-1': ben }, [{ ...ben, connected: true }]);
  g.sync({ items: [{ kind: 'guest', ref: 'seat-1', on: true }], sound: 'on' });
  assert.equal(g.onAir('u-ben'), true);
  let told = 0;
  g.onChange = () => { told += 1; };
  g.cutSound('u-ben', true);
  assert.equal(g.isCut('u-ben'), true);
  assert.equal(g.onAir('u-ben'), false, 'kept out of what is recorded and streamed');
  g.cutSound('u-ben', false);
  assert.equal(g.onAir('u-ben'), true);
  assert.equal(told, 2);

  const guests = read('apps/desktop/renderer/studio/guests.js');
  assert.match(guests, /label=\{t\('studio\.guests\.ask-to-mute'\)\}/);
  assert.match(guests, /className="st-guests-cut"/);
  assert.doesNotMatch(guests, /label=\{t\('common\.mute'\)\}/, 'no plain Mute that is only a request');
});

test('the end of a recording or a stream is said, not just dropped', () => {
  assert.equal(airEndedText('record'), t('Recording stopped.'));
  assert.equal(airEndedText('live'), t('The stream is off air.'));
  assert.equal(airEndedText(null), '');
  assert.notEqual(airEndedText('record'), airText({ on: true, how: 'record', you: false }));
  const meeting = read('apps/desktop/renderer/apps/talk/meeting.js');
  assert.match(meeting, /<AirMark air=\{air\} \/>/, 'drawn all the time, so it knows when it stopped');
  assert.match(meeting, /data-air-ended=\{ended\}/);
});

test('Talk\'s own Meet now can be set up to be recorded, chosen then and never after', () => {
  const meeting = read('apps/desktop/renderer/apps/talk/meeting.js');
  assert.match(meeting, /className="tk-meet-recorded" checked=\{taped\}/);
  assert.match(meeting, /\.\.\.\(!onServer && taped \? \{ recorded: true \} : \{\}\)/);
  assert.match(meeting, /setLive\(false\);\s+setTaped\(false\);/, 'a meeting on a server is neither');
});

test('the ring: Silence without declining, no ring when Busy, and none left after the connection drops', () => {
  const talk = read('apps/desktop/renderer/apps/talk.js');
  assert.match(talk, /incoming: Boolean\(ringing\) && !quiet && hushed !== ringing\?\.callId/);
  assert.match(talk, /const quiet = \(state\?\.presence \|\| 'online'\) === 'busy';/);
  assert.match(talk, /className="tk-ring-silence" onClick=\{\(\) => setHushed\(ringing\.callId\)\}/);
  assert.match(talk, /if \(state\?\.phase && state\.phase !== 'online' && ringRef\.current\) \{ ringRef\.current = null; setRinging\(null\); \}/);
});

test('Talk says once that it connects as Office starts, and Settings is the one with the gear', () => {
  const talk = read('apps/desktop/renderer/apps/talk.js');
  assert.match(talk, /state\.startWithOffice !== false && state\.startTold === false/, 'an older main process, which has no startTold, says nothing');
  assert.match(talk, /setOptions\(\{ startTold: true \}\)/);
  assert.match(talk, /<Button ghost label=\{t\('talk\.relays-2'\)\} className="tk-relays-btn"/);
  assert.match(talk, /<Button ghost icon="settings" label=\{t\('common\.settings'\)\} className="tk-settings-btn"/);
  const main = read('apps/desktop/main/talk.js');
  assert.match(main, /startTold: settings\.get\(START_TOLD_KEY, false\) === true/);
  assert.match(main, /if \(startTold === true\) settings\.set\(START_TOLD_KEY, true\);/);
  const settings = read('apps/desktop/renderer/apps/talk/settings.js');
  assert.ok(settings.includes("t('talk.settings.contacts-see-available')"));
  assert.match(t('talk.settings.contacts-see-available'), /^Your contacts see you as available.*from the next time Rutba Office starts\.$/);
});

test('blocked people: why nobody can be unblocked offline, and what a nameless one is', () => {
  const settings = read('apps/desktop/renderer/apps/talk/settings.js');
  assert.match(settings, /\{online \? null : <p className="tk-lead tk-unblock-offline" role="note">/);
  assert.ok(settings.includes("t('talk.settings.blocked-another-computer')"));
  assert.equal(t('talk.settings.blocked-another-computer'), 'Blocked on another computer, before Talk kept the names of people blocked.');
});
