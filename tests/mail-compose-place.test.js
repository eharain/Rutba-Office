// Where the message being written goes (compose-place.js): a draft opened to be
// finished shows where any message does and never over the Mail window; a new
// message or a reply stays where it was last put.

import test from 'node:test';
import assert from 'node:assert/strict';
import { opensAsMessage, composePlaceFor, noPaneFor, readInPlaceOfList, samePlace } from '../apps/desktop/renderer/apps/mail/compose-place.js';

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

test('in a window of its own, a draft is in the content area as a message read there is, under the ribbon (B258)', () => {
  for (const composePlace of ['docked', 'full']) {
    for (const layout of ['right', 'bottom', 'off']) {
      assert.equal(composePlaceFor({ draft, composeAlone: true, composePlace, layout }), 'docked', `${composePlace} ${layout}`);
    }
  }
});

test('a new message or a reply popped out has the whole window', () => {
  assert.equal(composePlaceFor({ draft: reply, composeAlone: true, composePlace: 'full' }), 'window');
  assert.equal(composePlaceFor({ draft: reply, composeAlone: true, composePlace: 'docked' }), 'window');
});

test('a new message or a reply goes where it was last put, and full with no reading pane', () => {
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'right' }), 'docked');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'full', layout: 'right' }), 'full');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'off' }), 'full');
  assert.equal(composePlaceFor({ draft: reply, composePlace: 'docked', layout: 'off', alone: true }), 'docked');
});

test('with the reading pane off, a message opened from its row is read in the place of the list (S63)', () => {
  const read = { layout: 'off', opened: true, shown: true };
  assert.equal(readInPlaceOfList(read), true);
  assert.equal(readInPlaceOfList({ ...read, opened: false }), false, 'a row only selected leaves the list');
  assert.equal(readInPlaceOfList({ ...read, shown: false }), false, 'the list stays until the message is here');
  assert.equal(readInPlaceOfList({ ...read, docked: true }), false, 'a form there is the form');
  for (const layout of ['right', 'bottom']) assert.equal(readInPlaceOfList({ ...read, layout }), false, layout);
  assert.equal(readInPlaceOfList({ ...read, alone: true }), false);
  assert.equal(readInPlaceOfList({ ...read, composeAlone: true }), false);
});

test('what acts on this message waits for the one shown wherever one is shown', () => {
  assert.equal(noPaneFor({ layout: 'off' }), true, 'the row selected');
  assert.equal(noPaneFor({ layout: 'off', opened: true }), false, 'read in the place of the list');
  assert.equal(noPaneFor({ layout: 'right' }), false);
  assert.equal(noPaneFor({ layout: 'bottom', opened: true }), false);
});

test('two places are the same message only with the same account, folder and id', () => {
  const place = { accountId: 'a', folder: 'Drafts', id: '1' };
  assert.equal(samePlace(place, { ...place }), true);
  assert.equal(samePlace(place, { ...place, id: '2' }), false);
  assert.equal(samePlace(place, { ...place, accountId: 'b' }), false);
  assert.equal(samePlace(null, place), false);
  assert.equal(samePlace(undefined, undefined), false);
});
