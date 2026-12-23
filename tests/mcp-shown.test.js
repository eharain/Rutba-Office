// What a person is asked before the AI tools write to a server or tell
// another person: the question shows everything that is then written or
// sent. Held here from both ends, so that a field added later cannot be
// missed: every field a tool takes is given words of its own, which must be
// in the question; and every word that is then saved, sent or put in the
// invitation's file must have been in the question too.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createReachTools, REACH_TOOL_LIST } from '../apps/desktop/main/mcp/reach-tools.js';
import { badRecipients, recipientLine, writeMailbox } from '@rutba/mailbox/recipients';
import { createConfirmations } from '../apps/desktop/main/mcp/confirm.js';
import { READERS } from '../apps/desktop/main/mcp/tools.js';
import { MODE_KEY, FOLDERS_KEY, resolveIn, foldersOf } from '../apps/desktop/main/mcp/access.js';
import { DATABASES_KEY } from '../apps/desktop/main/mcp/reach.js';
import { createCalendarService } from '../apps/desktop/main/calendar.js';
import { createContactsService } from '../apps/desktop/main/contacts.js';
import { unfold, parseLine, unescapeText, dateTimeAt } from '../packages/calendar/src/ical.js';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');
const SCHEMA = Object.fromEntries(REACH_TOOL_LIST.map((t) => [t.name, t.inputSchema]));

function memorySettings(initial = {}) {
  const s = { ...initial };
  return { get: (k, f) => (k in s ? s[k] : f), set: (k, v) => { s[k] = v; }, all: () => ({ ...s }) };
}

function world() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-shown-'));
  const work = path.join(dir, 'work');
  fs.mkdirSync(work);
  fs.writeFileSync(path.join(work, 'word-attachment.txt'), 'the file');
  const settings = memorySettings({
    [MODE_KEY]: 'always',
    [FOLDERS_KEY]: [work],
    [DATABASES_KEY]: { 'C:\\Data\\Shop.rbase': { step: 'act' } },
    'mail.accounts': [{ id: 'a1', email: 'me@home.example', name: 'Me', ai: 'act' }],
  });
  const stores = { dir, settings, vault: null };
  const calendar = createCalendarService({ stores, mail: { accounts: () => settings.get('mail.accounts', []) } });
  const contacts = createContactsService({ stores });
  calendar._dav.state().calendars.push({ id: 'server-cal', name: 'Work', colour: '#2b5fd9', visible: true, events: [], remote: { account: 'dav1', href: '/cal/work/' }, dirty: [], deleted: [] });
  contacts._dav.state().books = [{ id: 'server-book', account: 'dav1', href: '/book/', name: 'Office cards' }];
  calendar.saveCalendar({ calendar: { id: 'server-cal', ai: 'act' } });
  contacts.setBookAi({ id: 'server-book', ai: 'act' });
  const sent = [];
  const drafts = [];
  const mail = {
    accounts: () => settings.get('mail.accounts', []),
    archives: () => [],
    saveDraft: async (args) => { drafts.push(args); return { id: `d${drafts.length}` }; },
    addressLines: ({ lists }) => lists.map((list) => [list || []].flat().map((a) => writeMailbox(a.name, a.address)).join(', ')),
    readRecipients: ({ lines }) => ({ bad: badRecipients(...lines), lines: lines.map((l) => recipientLine(l)) }),
    send: async (args) => { sent.push(args); return { messageId: `s${sent.length}` }; },
  };
  const written = [];
  const base = {
    openForTools: async () => ({ id: 'd1', name: 'Shop', tables: [{ name: 'Products', linked: true, mode: 'live' }] }),
    insert: async (args) => { written.push(args); return { rowid: 1 }; },
    update: async (args) => { written.push(args); return { changed: 1 }; },
    close: () => {},
  };
  const confirm = createConfirmations({ waitMs: 3000 });
  const tools = createReachTools({
    settings, mail, calendar, contacts, base, confirm,
    files: { readable: (given) => resolveIn(foldersOf(settings.all()), given) },
    readers: READERS,
  });
  return { dir, work, settings, calendar, contacts, sent, drafts, written, confirm, tools };
}

/** A tool called, its question read as the window is given it, then answered. */
async function asked(w, name, args, choice = 'act') {
  const call = w.tools.call(name, args);
  for (let i = 0; i < 100 && !w.confirm.pending().length; i++) await new Promise((r) => setTimeout(r, 10));
  const [request] = w.confirm.pending();
  if (!request) assert.fail(`${name} put no question: ${textOf((await call).result)}`);
  await w.confirm.answer(request.id, choice);
  return { request, result: (await call).result };
}

/** Everything the question shows, as one text: its lines and its body. */
const shownOf = (request) => [...Object.values(request.fields || {}).filter((v) => v !== null && v !== undefined).map(String), request.body || ''].join('\n');

/** Every string a saved thing holds, at any depth, with the key it is under. */
function leaves(value, key = '', out = []) {
  if (typeof value === 'string') { if (value) out.push([key, value]); } else if (Array.isArray(value)) value.forEach((v) => leaves(v, key, out));
  else if (value && typeof value === 'object') for (const [k, v] of Object.entries(value)) leaves(v, k, out);
  return out;
}

/** Each field a tool takes is in the trial, so a field added to the tool must be added here, and then be shown. */
function wholeTrial(name, args) {
  const takes = Object.keys(SCHEMA[name].properties).sort();
  assert.deepEqual(Object.keys(args).sort(), takes, `${name} takes ${takes.join(', ')}: give each one words of its own here, and the question must show them`);
}

/** The words of a trial: each string given, wherever it is. */
const given = (args) => leaves(args).map(([, v]) => v);

test('a message to send: every field given is in the question, and so is every word that is then sent', async () => {
  const w = world();
  const args = {
    account: 'me@home.example', to: 'word-to@there.example', cc: 'word-cc@there.example', bcc: 'word-bcc@there.example',
    subject: 'word-subject', text: 'word-text\nand a second line', attachments: [path.join(w.work, 'word-attachment.txt')],
  };
  wholeTrial('send_message', args);
  const { request } = await asked(w, 'send_message', args);
  const shown = shownOf(request);
  for (const v of given({ ...args, attachments: ['word-attachment.txt'] })) assert.ok(shown.includes(v), `"${v}" is in the question`);
  assert.equal(w.sent.length, 1);
  // What went: a file's place on this computer is not a word that goes, its name is.
  for (const [key, v] of leaves(w.sent[0].draft)) if (key !== 'path') assert.ok(shown.includes(v), `${key} "${v}" was sent, so it was shown`);
});

test('a new event for a calendar a server keeps: every field given is in the question, and so is every word that is then written', async () => {
  const w = world();
  const args = {
    calendar: 'Work', summary: 'word-summary', start: '2026-11-03T10:00:00.000Z', end: '2026-11-03T11:30:00.000Z', allDay: true,
    location: 'word-location', description: 'word-description\nwith a second line', attendees: ['word-attendee@there.example', 'word-second@there.example'],
  };
  wholeTrial('create_event', args);
  const { request } = await asked(w, 'create_event', args);
  const shown = shownOf(request);
  for (const v of given(args)) assert.ok(shown.includes(v), `"${v}" is in the question`);
  assert.equal(request.fields.allDay, true, 'that it lasts all day is in the question');
  const [event] = w.calendar._dav.state().calendars.find((c) => c.id === 'server-cal').events;
  assert.ok(event, 'written on the press');
  // Not words: what the calendar gives an event itself, and how each person stands.
  // The day and time are shown as the person's own clock reads them (start and end), and when it was made is the calendar's own.
  const own = new Set(['id', 'uid', 'tzid', 'partstat', 'role', 'date', 'time']);
  for (const [key, v] of leaves(event)) if (!own.has(key)) assert.ok(shown.includes(v), `${key} "${v}" was written, so it was shown`);
  assert.equal(event.description, args.description);
  assert.deepEqual(event.attendees.map((a) => a.email), args.attendees);
});

test('an event without a description, people or a place asks with only the lines it has', async () => {
  const w = world();
  const { request } = await asked(w, 'create_event', { calendar: 'Work', summary: 'Review', start: '2026-11-04T10:00:00Z' }, 'cancel');
  for (const k of ['allDay', 'location', 'attendees', 'description']) assert.equal(request.fields[k], null, `${k} is left out`);
});

test('a new card for an address book a server keeps: every field given is in the question, and so is every word that is then written', async () => {
  const w = world();
  const args = {
    book: 'Office cards', name: 'Word-given Word-family', emails: ['word-email@there.example'], phones: ['+92 300 0000001'],
    organisation: 'word-organisation', title: 'word-title', note: 'word-note\nwith a second line',
  };
  wholeTrial('create_contact', args);
  const { request } = await asked(w, 'create_contact', args);
  const shown = shownOf(request);
  for (const v of given(args)) assert.ok(shown.includes(v), `"${v}" is in the question`);
  const card = w.contacts.get({ id: w.contacts.list({ query: 'word-given' })[0].id });
  assert.ok(card, 'written on the press');
  // Not words: what the address book gives a card itself, and the kind of each address and number.
  const own = new Set(['id', 'uid', 'version', 'kind', 'type', 'book', 'rev', 'updatedAt', 'createdAt', 'etag', 'href']);
  for (const [key, v] of leaves(card)) if (!own.has(key)) assert.ok(shown.includes(v), `${key} "${v}" was written, so it was shown`);
  assert.equal(card.org, 'word-organisation');
  assert.equal(card.title, 'word-title');
  assert.equal(card.note, args.note);
});

test('a record for a database engine: every field given is in the question, and what is written is what was shown', async () => {
  for (const [name, args] of [
    ['add_record', { database: 'Shop', table: 'Products', values: { Name: 'word-name', Kind: 'word-kind', Price: 42 } }],
    ['change_record', { database: 'Shop', table: 'Products', rowid: 7, values: { Name: 'word-new-name' } }],
  ]) {
    const w = world();
    wholeTrial(name, args);
    const { request } = await asked(w, name, args);
    const shown = shownOf(request);
    for (const v of given(args)) assert.ok(shown.includes(v), `${name}: "${v}" is in the question`);
    if (name === 'change_record') assert.ok(shown.includes('7'), 'the record changed is named');
    assert.equal(w.written.length, 1);
    assert.deepEqual(w.written[0].values, JSON.parse(request.fields.values), 'what is written is what was shown');
    assert.equal(w.written[0].table, request.fields.table);
  }
});

// The lines of an invitation's file that carry no words of the event's own: how the file is built, when, and what the calendar gave it.
const BUILT = new Set(['BEGIN', 'END', 'VERSION', 'PRODID', 'CALSCALE', 'METHOD', 'UID', 'DTSTAMP', 'SEQUENCE', 'CREATED', 'LAST-MODIFIED', 'ACTION', 'TRIGGER']);
// Lines the question shows in the person's own words and clock, so not letter for letter.
const WORDED = new Set(['DTSTART', 'DTEND', 'RRULE']);

test('an invitation: every word in the file that goes is in the question', async () => {
  const w = world();
  const mine = w.calendar.calendars().find((c) => !c.server && c.id !== 'server-cal');
  w.calendar.saveCalendar({ calendar: { id: mine.id, ai: 'act' } });
  const kept = w.calendar.save({
    calendarId: mine.id,
    event: {
      summary: 'word-summary', location: 'word-location', description: 'word-description\nwith a second line', url: 'https://word-url.example/a',
      categories: ['word-category', 'word-second-category'], status: 'CONFIRMED', transparency: 'OPAQUE', privacy: 'PRIVATE', priority: 5,
      start: dateTimeAt(Date.UTC(2026, 10, 3, 10), null, false), end: dateTimeAt(Date.UTC(2026, 10, 3, 11), null, false), allDay: false,
      rrule: { freq: 'WEEKLY', interval: 1, count: 4 },
      organizer: { email: 'word-organiser@home.example', name: 'Word Organiser' },
      attendees: [{ email: 'word-attendee@there.example', name: 'Word Attendee', partstat: 'NEEDS-ACTION', rsvp: true, role: 'REQ-PARTICIPANT' }],
      extra: [{ name: 'X-WORD-EXTRA', params: {}, value: 'word-extra' }],
      alarms: [{ action: 'DISPLAY', before: 10, description: 'word-alarm' }],
    },
  });
  const { request } = await asked(w, 'send_invitation', { id: kept.id }, 'draft');
  const shown = shownOf(request);
  assert.equal(w.drafts.length, 1, 'kept as a draft, with the file that would go');
  const file = fs.readFileSync(w.drafts[0].draft.attachments[0].path, 'utf8');
  let lines = 0;
  for (const raw of unfold(file)) {
    const line = parseLine(raw);
    if (!line || BUILT.has(line.name)) continue;
    lines += 1;
    if (line.name === 'DTSTART') { assert.ok(request.fields.start, 'when it starts is shown'); continue; }
    if (line.name === 'DTEND') { assert.ok(request.fields.end, 'when it ends is shown'); continue; }
    if (line.name === 'RRULE') { assert.ok(request.fields.repeats, 'that it repeats is shown'); continue; }
    assert.ok(!WORDED.has(line.name));
    const said = line.name === 'ORGANIZER' || line.name === 'ATTENDEE'
      ? [line.value.replace(/^mailto:/i, ''), ...(line.params.CN || [])]
      : line.name === 'CATEGORIES' ? line.value.split(',').map(unescapeText)
        : ['STATUS', 'TRANSP', 'CLASS', 'PRIORITY', 'COLOR'].includes(line.name) ? []
          : [unescapeText(line.value)];
    for (const v of said) assert.ok(shown.includes(v), `${line.name} "${v}" goes in the file, so it is in the question`);
  }
  assert.ok(lines >= 10, `the file was read (${lines} lines of the event's own)`);
  for (const word of ['word-summary', 'word-location', 'word-description\nwith a second line', 'https://word-url.example/a', 'word-category', 'word-second-category', 'Word Organiser', 'word-organiser@home.example', 'Word Attendee', 'word-attendee@there.example', 'word-extra', 'word-alarm']) {
    assert.ok(file.includes(word.split('\n')[0]), `${word} is in the file`);
    assert.ok(shown.includes(word), `${word} is in the question`);
  }
});

test('an answer to an invitation names the calendar it is kept in', async () => {
  const w = world();
  const mine = w.calendar.calendars().find((c) => !c.server && c.id !== 'server-cal');
  w.calendar.saveCalendar({ calendar: { id: mine.id, ai: 'act' } });
  const kept = w.calendar.save({
    calendarId: mine.id,
    event: {
      summary: 'Board meeting', start: dateTimeAt(Date.UTC(2026, 10, 3, 10), null, false), end: dateTimeAt(Date.UTC(2026, 10, 3, 11), null, false), allDay: false,
      organizer: { email: 'chair@there.example', name: 'Chair' },
      attendees: [{ email: 'me@home.example', name: 'Me', partstat: 'NEEDS-ACTION', rsvp: true, role: 'REQ-PARTICIPANT' }],
    },
  });
  const { request } = await asked(w, 'answer_invitation', { id: kept.id, answer: 'accept' }, 'cancel');
  assert.deepEqual(request.fields, { from: 'me@home.example', to: 'chair@there.example', subject: 'Board meeting', answer: 'accept', calendar: mine.name });
});

test('a description or a note too long to show whole is not asked about, and nothing is written', async () => {
  const w = world();
  const long = 'x'.repeat(200001);
  const event = (await w.tools.call('create_event', { calendar: 'Work', summary: 'Long', start: '2026-11-04T10:00:00Z', description: long })).result;
  assert.equal(event.isError, true);
  assert.match(textOf(event), /too long to show in full/);
  const card = (await w.tools.call('create_contact', { book: 'Office cards', name: 'Long Note', note: long })).result;
  assert.equal(card.isError, true);
  assert.match(textOf(card), /too long to show in full/);
  assert.equal(w.confirm.pending().length, 0);
  assert.equal(w.calendar._dav.state().calendars.find((c) => c.id === 'server-cal').events.length, 0);
  assert.equal(w.contacts.list({ query: 'long' }).length, 0);
});
