/**
 * A meeting's code and whether it will be recorded (B14). A reminder made
 * from a calendar event knows only the link, and the code in it said only
 * "streamed live" (`live-`) or not (`meet-`). Office now reads two more
 * codes as well, for when the server gives them: `rec-`, recorded and not
 * streamed, and `lrec-`, streamed and recorded. The server gives only
 * `live-` and `meet-` today, and those read exactly as before.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { meetingCode, MEETING_CODE } from '../apps/desktop/main/talk-meetings.js';
import { meetingInEvent, codeIsLive, codeIsRecorded } from '../apps/desktop/main/talk-notify.js';
import { meetingIn, isLive, isRecorded, meetingCode as wordsCode } from '../apps/desktop/renderer/talk-words.js';
import { meetingCodeIn } from '../apps/desktop/main/watch-calendar.js';
import { parseLink } from '../packages/office-shell/src/links.js';

const TAIL = 'ABCDEFGHIJ0123456789';
const PAGE = (code) => `https://introducer.rutba.io/m/${code}`;

test('every code is read wherever a meeting link is read: the page, the rutba-office link, a calendar event', () => {
  for (const code of [`meet-${TAIL}`, `live-${TAIL}`, `rec-${TAIL}`, `lrec-${TAIL}`]) {
    assert.match(code, MEETING_CODE);
    assert.equal(meetingCode(PAGE(code)), code);
    assert.equal(wordsCode(`rutba-office://talk/meet/${code}`), code);
    assert.deepEqual(parseLink(`rutba-office://talk/meet/${code}`), { app: 'talk', query: { meet: code } });
    assert.equal(meetingCodeIn(`see ${PAGE(code)} at noon`), code);
  }
  for (const bad of [`recd-${TAIL}`, `rec-${TAIL}A`, `rec-short`, `xlrec-${TAIL}`]) {
    assert.equal(meetingCode(bad), null, bad);
    assert.equal(parseLink(`rutba-office://talk/meet/${bad}`), null, bad);
  }
});

test('what a code says: streamed live, recorded, both or neither, the same on both sides', () => {
  const said = (code) => [codeIsLive(code), codeIsRecorded(code), isLive(code), isRecorded(code)];
  assert.deepEqual(said(`meet-${TAIL}`), [false, false, false, false]);
  assert.deepEqual(said(`live-${TAIL}`), [true, false, true, false]);
  assert.deepEqual(said(`rec-${TAIL}`), [false, true, false, true]);
  assert.deepEqual(said(`lrec-${TAIL}`), [true, true, true, true]);
  assert.deepEqual(said(''), [false, false, false, false]);
});

test('a reminder and Calendar read the event as the code says it', () => {
  assert.deepEqual(meetingInEvent('', `Join: ${PAGE(`rec-${TAIL}`)}`), { id: `rec-${TAIL}`, live: false, recorded: true });
  assert.deepEqual(meetingInEvent(PAGE(`live-${TAIL}`)), { id: `live-${TAIL}`, live: true, recorded: false });
  assert.equal(meetingInEvent('nothing here'), null);
  const m = meetingIn(PAGE(`lrec-${TAIL}`));
  assert.equal(m.code, `lrec-${TAIL}`);
  assert.equal(m.live, true);
  assert.equal(m.recorded, true);
  assert.equal(meetingIn(PAGE(`meet-${TAIL}`)).recorded, false);
});
