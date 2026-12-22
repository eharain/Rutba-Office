// Where the message being written goes (compose-place.js): a draft opened to be
// finished shows where any message does and never over the Mail window; a new
// message or a reply stays where it was last put.

import test from 'node:test';
import assert from 'node:assert/strict';
import { opensAsMessage, composePlaceFor, samePlace } from '../apps/desktop/renderer/apps/mail/compose-place.js';

const draft = { fromDraft: true, subject: 'Numbers' };
const reply = { subject: 'Re: Numbers', inReplyTo: '<a@work.example>' };

test('a draft is one opened to be finished, not a new message or a reply', () => {
  assert.equal(opensAsMessage(draft), true);
  assert.equal(opensAsMessage(reply), false);
  assert.equal(opensAsMessage(null), false);
});

test('a draft shows where a message does, whatever was kept for new messages and the reading pane', () => {
  for (const composePlace of ['docked', 'full']) {
    for (const layout of ['right', 'bottom', 'off']) {
      for (const alone of [false, true]) {
        assert.equal(composePlaceFor({ draft, composePlace, layout, alone }), 'docked', `${composePlace} ${layout} ${alone}`);
      }
    }
  }
});

test('in a window of its own, a draft or a new message has the whole window', () => {
  assert.equal(composePlaceFor({ draft, composeAlone: true }), 'window');
  assert.equal(composePlaceFor({ draft: reply, composeAlone: true, composePlace: 'full' }), 'window');
});

test('a new message or a reply goes where it was last put, and full with no reading pane', () => {
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'right' }), 'docked');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'full', layout: 'right' }), 'full');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'off' }), 'full');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'off', alone: true }), 'docked');
});

test('two places are the same message only with the same account, folder and id', () => {
  const place = { accountId: 'a', folder: 'Drafts', id: '1' };
  assert.equal(samePlace(place, { ...place }), true);
  assert.equal(samePlace(place, { ...place, id: '2' }), false);
  assert.equal(samePlace(place, { ...place, accountId: 'b' }), false);
  assert.equal(samePlace(null, place), false);
  assert.equal(samePlace(undefined, undefined), false);
});
