// Rutba Calendar.
//
// A calendar that lives on this computer: as many calendars as the person
// wants, each with a colour, shown together by month, week, day or as the
// list of what is coming. An event is a dialog away; a recurring one is one
// event with a rule, and moving a single Tuesday makes an exception rather
// than a mess. Files come and go as .ics: a file opened from disk is shown
// beside the person's own calendars with an offer to keep it, and an
// invitation gets Accept, Tentative and Decline, which answer through mail.

import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  Ribbon, Group, Button, Separator, Icon, Spacer, Chip, Empty, Panel, Content, Field, Input, Select, Dialog,
  useToast, useCommands, useMenu, menuItems, t, tn, language, numberTag,
} from '@rutba/office-ui';
import { localToUtc, utcToLocal, ianaZone, offsetMinutes, localZone, currentZone } from '@rutba/calendar/tz';
import { AppFrame, useAppMenu, pickOpen, pickSave, useFileDrop } from '../shell.js';
import { AccountsDialog } from '../dav-accounts.js';
import { mailWords } from './calendar-words.js';
import { RoomDeskDialog } from './calendar-room-desk.js';
import { invitePeople, canMeet, meetingOf, addMeeting, joinMeeting, canJoinMeeting, openTalk, meetingGuests } from './calendar-talk.js';
import { liveNotice, recordedNotice, meetRefusal, ownMeetingRule } from '../talk-words.js';

/** Why an event's Talk meeting could not be set up, in words. */
const meetProblemText = (code) => (code === 'no-talk' ? t('calendar.talk-not-installed')
  : code === 'signed-out' ? t('calendar.sign-talk-first')
  : code === 'offline' || code === 'no-answer' ? t('calendar.talk-could-not')
    : meetRefusal(code));
import { PrintDialog, pageWords } from '../print.js';
import { calendarPrintHtml, slotDays } from './calendar-print.js';

const DAY = 86400000;
/** Whether this computer's clock is a 12-hour or a 24-hour one, as its own language and region write the time. */
const computerHourCycle = () => {
  try {
    return new Intl.DateTimeFormat(navigator.language || undefined, { hour: 'numeric' }).resolvedOptions().hourCycle || 'h23';
  } catch {
    return 'h23';
  }
};
/**
 * The week's first day, counted as getDay counts (0 is Sunday): Monday in
 * English, as the suite has always had it; else the window language's own,
 * as the locale data gives it: Saturday in Arabic, Sunday in Urdu and Hindi.
 */
const WEEK_START = (() => {
  if (language() === 'en') return 1;
  try {
    const locale = new Intl.Locale(language());
    const info = typeof locale.getWeekInfo === 'function' ? locale.getWeekInfo() : locale.weekInfo;
    return info?.firstDay ? info.firstDay % 7 : 1;
  } catch {
    return 1;
  }
})();
/** A day's place in the week, from 0 for its first day. */
const weekIndex = (d) => (d.getDay() - WEEK_START + 7) % 7;
// The days, the week's first day first, and the months, as the window's
// language names them (Mon and January in English): 7 January 2024 was a Sunday.
const named = (options, count, at) => Array.from({ length: count }, (_, i) => at(i).toLocaleDateString(language(), options));
const DAYS = named({ weekday: 'short' }, 7, (i) => new Date(2024, 0, 7 + WEEK_START + i));
const DAY_LETTERS = named({ weekday: 'narrow' }, 7, (i) => new Date(2024, 0, 7 + WEEK_START + i));
const DAYS_LONG = named({ weekday: 'long' }, 7, (i) => new Date(2024, 0, 7 + WEEK_START + i));
const MONTHS = named({ month: 'long' }, 12, (i) => new Date(2024, i, 1));
const MONTHS_SHORT = named({ month: 'short' }, 12, (i) => new Date(2024, i, 1));

/**
 * The Hijri calendar (Umm al-Qura) beside the Gregorian, as Office's second
 * calendar shows it: a day's Hijri number, the month's name on its first day,
 * in the window's language and digits. Null where the system has no Hijri
 * calendar to ask.
 */
let hijriFormat;
function hijriOf(d) {
  try {
    if (hijriFormat === undefined) {
      const tag = numberTag();
      hijriFormat = new Intl.DateTimeFormat(`${tag}${tag.includes('-u-') ? '' : '-u'}-ca-islamic-umalqura`, { day: 'numeric', month: 'long', year: 'numeric' });
    }
    const parts = Object.fromEntries(hijriFormat.formatToParts(d).map((p) => [p.type, p.value]));
    return { day: parts.day, month: parts.month, year: parts.year };
  } catch {
    hijriFormat = null;
    return null;
  }
}
const hijriLabel = (d) => {
  const h = hijriOf(d);
  if (!h) return '';
  return /^[1١۱]$/.test(h.day) ? `${h.day} ${h.month}` : h.day;
};
/** A Gregorian month's Hijri months: "Rabiʻ II – Jumada I 1448". */
function hijriSpan(cursor) {
  const first = hijriOf(new Date(cursor.getFullYear(), cursor.getMonth(), 1));
  const last = hijriOf(new Date(cursor.getFullYear(), cursor.getMonth() + 1, 0));
  if (!first || !last) return '';
  if (first.month === last.month) return `${first.month} ${last.year}`;
  return first.year === last.year ? `${first.month} – ${last.month} ${last.year}` : `${first.month} ${first.year} – ${last.month} ${last.year}`;
}
const HOUR_PX = 44;
const VIEW_NAMES = { day: t('common.day'), week: t('calendar.week'), month: t('common.month'), agenda: t('calendar.agenda') };
const ANSWERS = { ACCEPTED: t('calendar.accepted'), DECLINED: t('calendar.declined'), TENTATIVE: t('calendar.tentative'), DELEGATED: t('calendar.delegated') };

/* ── dates on this machine's clock ─────────────────────────────────────── */

const startOfDay = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const sameDay = (a, b) => a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
/** Monday of the week that holds the date. */
const startOfWeek = (d) => addDays(startOfDay(d), -weekIndex(d));
const pad = (n) => String(n).padStart(2, '0');
const isoDate = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const isoTime = (d) => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const clock = (ms) => {
  const d = new Date(ms);
  return `${d.getHours()}:${pad(d.getMinutes())}`;
};

/* ── time zones ────────────────────────────────────────────────────────── */

/** This computer's zone, by today's name ("Asia/Kolkata", where Intl still says "Asia/Calcutta"). */
const LOCAL_ZONE = localZone();
/** Every zone the runtime knows, each once by today's name, this computer's among them. */
const ZONES = (() => {
  let all = [];
  try {
    all = Intl.supportedValuesOf('timeZone');
  } catch {
    /* an older runtime: this computer's zone and UTC */
  }
  return [...new Set([LOCAL_ZONE, 'UTC', ...all.map(currentZone)])].sort();
})();
/** A zone as a person reads it: its place, without the underscores. */
const zonePlace = (zone) => String(zone || '').split('/').pop().replace(/_/g, ' ');
/** "UTC+5:30", the offset a zone keeps at an instant. */
const zoneOffset = (zone, at) => {
  const m = offsetMinutes(zone, at);
  return `UTC${m < 0 ? '-' : '+'}${Math.floor(Math.abs(m) / 60)}${Math.abs(m) % 60 ? `:${pad(Math.abs(m) % 60)}` : ''}`;
};
/** The zones for a list to choose from, each with its offset on a day: "Europe/London (UTC+1)". */
const zoneChoices = (at) => ZONES.map((zone) => ({ zone, label: `${zone.replace(/_/g, ' ')} (${zoneOffset(zone, at)})` }));
/** An instant's date and time on a zone's clock: { date: '2026-10-26', time: '09:30' }. */
function wallIn(ms, zone) {
  const p = utcToLocal(ms, zone);
  return { date: `${p.y}-${pad(p.m)}-${pad(p.d)}`, time: `${pad(p.H)}:${pad(p.M)}` };
}
/** An instant's time on a zone's clock, as the hours down the side show it: "14:30". */
const clockIn = (ms, zone) => {
  const p = utcToLocal(ms, zone);
  return `${p.H}:${pad(p.M)}`;
};

/** The range a view shows, as instants. */
function rangeFor(view, cursor) {
  if (view === 'month') {
    const first = new Date(cursor.getFullYear(), cursor.getMonth(), 1);
    const from = startOfWeek(first);
    const to = addDays(from, 42);
    return { from, to };
  }
  if (view === 'week') {
    const from = startOfWeek(cursor);
    return { from, to: addDays(from, 7) };
  }
  if (view === 'day') {
    const from = startOfDay(cursor);
    return { from, to: addDays(from, 1) };
  }
  const from = startOfDay(cursor);
  return { from, to: addDays(from, 30) };
}

/* ── the event editor's form ───────────────────────────────────────────── */

function blankForm(at, allDay = false) {
  const start = at ? new Date(at) : new Date();
  if (!at) start.setMinutes(0, 0, 0), start.setHours(start.getHours() + 1);
  const end = new Date(start.getTime() + 3600000);
  return {
    id: null, calendarId: null, summary: '', location: '', description: '',
    allDay, date: isoDate(start), time: isoTime(start), endDate: isoDate(end), endTime: isoTime(end), zone: LOCAL_ZONE,
    repeat: 'none', repeatUntil: '', reminder: '15', attendees: '', original: null, rule: null, scope: 'all',
  };
}

/** The reminders the editor offers, in minutes before the start. */
const REMINDERS = [['0', t('calendar.at-the-time')], ['5', t('calendar.5-minutes-before')], ['15', t('calendar.15-minutes-before')], ['30', t('calendar.30-minutes-before')], ['60', t('calendar.1-hour-before')], ['1440', t('calendar.1-day-before')]];

/**
 * An event in the editor. A recurring one opened from one of its
 * occurrences (`original`, with the occurrence's own `slot`) is edited as
 * that occurrence until the person chooses every one: its own day and time
 * shown, the series' kept beside them for when they do. Times are on the
 * event's own zone's clock.
 */
function formFrom(event, original = null, slot = null) {
  const s = event.start;
  const e = event.end || event.start;
  const zone = (!event.allDay && ianaZone(s.tzid)) || LOCAL_ZONE;
  /** A start and an end as the form's four fields. */
  const whenOf = (startAt, endAt) => {
    if (event.allDay) {
      // All-day instants are UTC midnights of the dates; the last day is the one before the end.
      const day = (ms) => new Date(ms).toISOString().slice(0, 10);
      return { date: day(startAt), time: '09:00', endDate: day(Math.max(startAt, endAt - DAY)), endTime: '10:00' };
    }
    const a = wallIn(startAt, zone);
    const b = wallIn(endAt, zone);
    return { date: a.date, time: a.time, endDate: b.date, endTime: b.time };
  };
  const series = whenOf(s.at, e.at);
  const one = event.rrule && original != null && slot ? whenOf(slot.start, slot.end) : null;
  const rule = event.rrule;
  const repeat = !rule ? 'none' : rule.freq === 'DAILY' && rule.interval === 1 ? 'daily' : rule.freq === 'WEEKLY' && rule.interval === 1 && !(rule.byDay?.length > 1) ? 'weekly' : rule.freq === 'WEEKLY' && rule.byDay?.length === 5 ? 'weekdays' : rule.freq === 'MONTHLY' && rule.interval === 1 ? 'monthly' : rule.freq === 'YEARLY' && rule.interval === 1 ? 'yearly' : 'custom';
  const reminder = event.alarms?.[0]?.before != null ? String(event.alarms[0].before) : event.alarms?.length ? 'kept' : 'none';
  return {
    id: event.id, calendarId: event.calendarId, summary: event.summary || '', location: event.location || '', description: event.description || '',
    allDay: Boolean(event.allDay), ...(one || series), zone, seriesWhen: series, oneWhen: one,
    repeat, repeatUntil: rule?.until?.date || '', reminder, reminderWas: reminder, alarms: event.alarms || [],
    attendees: (event.attendees || []).map((a) => a.email).filter(Boolean).join(', '), people: event.attendees || [], original, rule: rule || null, scope: one ? 'this' : 'all',
    organizedHere: event.organizedHere !== false, sent: Boolean(event.sentTo?.length),
    uid: event.uid, sequence: event.sequence, organizer: event.organizer, extra: event.extra, exdates: event.exdates, rdates: event.rdates, recurrenceId: event.recurrenceId,
  };
}

/** The form back into an event the service keeps: its times on the chosen zone's clock. */
function eventFrom(form) {
  const tz = form.zone || LOCAL_ZONE;
  const [y, m, d] = form.date.split('-').map(Number);
  const [ey, em, ed] = (form.endDate || form.date).split('-').map(Number);
  let start;
  let end;
  if (form.allDay) {
    start = { date: form.date, time: null, tzid: null, utc: false, allDay: true, at: Date.UTC(y, m - 1, d) };
    const last = new Date(Date.UTC(ey, em - 1, ed + 1));
    end = { date: last.toISOString().slice(0, 10), time: null, tzid: null, utc: false, allDay: true, at: last.getTime() };
    if (end.at <= start.at) end = { ...start, date: new Date(Date.UTC(y, m - 1, d + 1)).toISOString().slice(0, 10), at: start.at + DAY };
  } else {
    const [H, M] = (form.time || '09:00').split(':').map(Number);
    const [eH, eM] = (form.endTime || form.time || '10:00').split(':').map(Number);
    const sAt = localToUtc({ y, m, d, H, M }, tz);
    let eAt = localToUtc({ y: ey, m: em, d: ed, H: eH, M: eM }, tz);
    if (eAt <= sAt) eAt = sAt + 3600000;
    const e = wallIn(eAt, tz);
    start = { date: form.date, time: `${pad(H)}:${pad(M)}:00`, tzid: tz, utc: false, allDay: false, at: sAt };
    end = { date: e.date, time: `${e.time}:00`, tzid: tz, utc: false, allDay: false, at: eAt };
  }
  const until = form.repeatUntil ? { date: form.repeatUntil, time: null, tzid: null, utc: false, allDay: true, at: new Date(`${form.repeatUntil}T00:00:00Z`).getTime() } : null;
  const weekday = (new Date(y, m - 1, d).getDay() + 0) % 7;
  const rules = {
    none: null,
    daily: { freq: 'DAILY', interval: 1, count: null, until, byDay: null, byMonthDay: null, byMonth: null, bySetPos: null, wkst: 'MO' },
    weekly: { freq: 'WEEKLY', interval: 1, count: null, until, byDay: [{ n: 0, day: weekday }], byMonthDay: null, byMonth: null, bySetPos: null, wkst: 'MO' },
    weekdays: { freq: 'WEEKLY', interval: 1, count: null, until, byDay: [1, 2, 3, 4, 5].map((day) => ({ n: 0, day })), byMonthDay: null, byMonth: null, bySetPos: null, wkst: 'MO' },
    monthly: { freq: 'MONTHLY', interval: 1, count: null, until, byDay: null, byMonthDay: [d], byMonth: null, bySetPos: null, wkst: 'MO' },
    yearly: { freq: 'YEARLY', interval: 1, count: null, until, byDay: null, byMonthDay: null, byMonth: null, bySetPos: null, wkst: 'MO' },
    custom: form.rule,
  };
  // Each address typed keeps the line it had (its answer, its name, a room's kind); a new one asks.
  const lines = [...(form.people || []), ...(form.picked || [])];
  const emails = [...new Set(form.attendees.split(/[,;\s]+/).map((s) => s.trim()).filter((s) => s.includes('@')).map((s) => s.toLowerCase()))];
  const attendees = emails.map((email) => {
    const kept = lines.find((a) => String(a.email || '').toLowerCase() === email);
    return kept ? { ...kept } : { email, name: null, role: 'REQ-PARTICIPANT', partstat: 'NEEDS-ACTION', rsvp: true };
  });
  return {
    id: form.id, uid: form.uid, sequence: form.sequence, organizer: form.organizer, extra: form.extra || [], exdates: form.exdates || [], rdates: form.rdates || [], recurrenceId: form.recurrenceId || null,
    summary: form.summary.trim() || '(no title)', location: form.location.trim(), description: form.description.trim(),
    allDay: form.allDay, start, end, rrule: rules[form.repeat] ?? null,
    // The reminders as they were while the choice is unchanged (a second one, one at a set time); the one chosen otherwise.
    alarms: form.reminder === form.reminderWas && form.alarms ? form.alarms : form.reminder && form.reminder !== 'none' && form.reminder !== 'kept' ? [{ action: 'DISPLAY', before: Number(form.reminder), at: null, related: 'START', description: null }] : [],
    attendees, status: 'CONFIRMED',
  };
}

/* ── the window ────────────────────────────────────────────────────────── */

export default function Calendar({ app, shell, boot }) {
  const toast = useToast();
  const menu = useMenu();
  const [view, setView] = useState('month');
  const [cursor, setCursor] = useState(() => new Date());
  // The Hijri calendar beside each day: on in an Arabic or Urdu window until
  // the person says otherwise, off elsewhere; the choice is kept.
  const [hijri, setHijri] = useState(() => ['ar', 'ur', 'fa'].includes(language()));
  useEffect(() => {
    shell.store.get({ key: 'calendar.hijri', fallback: null }).then((v) => { if (v !== null && v !== undefined) setHijri(Boolean(v)); }).catch(() => {});
  }, [shell]);
  const toggleHijri = useCallback(() => {
    setHijri((on) => {
      shell.store.set({ key: 'calendar.hijri', value: !on }).catch(() => {});
      return !on;
    });
  }, [shell]);
  const [calendars, setCalendars] = useState([]);
  const [slots, setSlots] = useState([]);
  const [file, setFile] = useState(null);
  const [form, setForm] = useState(null);
  const [opened, setOpened] = useState(null);
  // An event just saved with people invited: the offer to send them the invitation.
  const [offer, setOffer] = useState(null);
  // The account invitations go from (Mail's for new mail), or null: then Send opens the message in Mail instead.
  const [sender, setSender] = useState(null);
  const [suggestions, setSuggestions] = useState([]);
  // "Add a room": the rooms and resources for the editor's time, free first (calendar.rooms).
  const [rooms, setRooms] = useState(null);
  useEffect(() => {
    if (!form) return;
    shell.calendar.sendingAccount?.().then(setSender).catch(() => setSender(null));
  }, [shell, Boolean(form)]); // eslint-disable-line react-hooks/exhaustive-deps
  const [tab, setTab] = useState('home');
  const [now, setNow] = useState(() => Date.now());
  // A second zone's hours beside this computer's in the day and the week, as Outlook shows one; the choice is kept.
  const [secondZone, setSecondZone] = useState(null);
  useEffect(() => {
    shell.store.get({ key: 'calendar.secondZone', fallback: null }).then((v) => { if (v && ianaZone(v)) setSecondZone(ianaZone(v)); }).catch(() => {});
  }, [shell]);
  const chooseSecondZone = useCallback((zone) => {
    setSecondZone(zone || null);
    shell.store.set({ key: 'calendar.secondZone', value: zone || null }).catch(() => {});
  }, [shell]);
  const range = useMemo(() => rangeFor(view, cursor), [view, cursor]);
  const today = useMemo(() => startOfDay(new Date(now)), [now]);

  useEffect(() => {
    const t = setInterval(() => setNow(Date.now()), 60000);
    return () => clearInterval(t);
  }, []);

  const refresh = useCallback(async () => {
    try {
      const [cals, own] = await Promise.all([shell.calendar.calendars(), shell.calendar.events({ from: range.from.getTime(), to: range.to.getTime() })]);
      setCalendars(cals);
      let all = own;
      if (file) {
        const seen = await shell.calendar.openFile({ path: file.path, from: range.from.getTime(), to: range.to.getTime() });
        all = [...own, ...seen.events];
      }
      setSlots(all);
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [shell, range, file, toast]);

  useEffect(() => {
    refresh();
  }, [refresh]);
  useEffect(() => shell.on('calendar:changed', refresh), [shell, refresh]);

  // A file opened with the window, or dropped on it: shown, and offered.
  const showFile = useCallback(
    async (path) => {
      try {
        const seen = await shell.calendar.openFile({ path, from: range.from.getTime(), to: range.to.getTime() });
        setFile(seen);
        if (seen.first?.start?.at) setCursor(new Date(seen.first.allDay ? new Date(seen.first.start.date + 'T00:00:00') : seen.first.start.at));
        toast(seen.invitation ? t('calendar.invitation-name', { name: seen.invitation.organizer?.name || seen.invitation.organizer?.email || t('common.someone-2') }) : tn(seen.count, 'calendar.count-event-name', { name: seen.name }), { ms: 5000 });
      } catch (err) {
        toast(err.message, { tone: 'bad', ms: 8000 });
      }
    },
    [shell, range, toast]
  );
  useEffect(() => {
    if (boot.file) showFile(boot.file);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  useFileDrop(useCallback((files) => files.forEach((f) => (/\.ics$/i.test(f) ? showFile(f) : null)), [showFile]));

  // Opened at an event from its reminder or from the icon by the clock (main/watch.js): ?event=&at= as this window
  // starts, or told while it is open. The event is found again by the instant it starts, and shown on its day.
  const showAsked = useCallback(async (q) => {
    if (q?.show === 'today') setCursor(new Date());
    if (!q?.event) return;
    try {
      const at = Number(q.at);
      const event = await shell.calendar.get({ id: q.event });
      if (!event || !Number.isFinite(at)) return;
      const near = await shell.calendar.events({ from: at - 1, to: at + 60000, all: true });
      const slot = near.find((s) => s.id === q.event && s.start === at) || near.find((s) => s.id === q.event);
      if (!slot) return;
      const day = new Date(slot.start);
      setCursor(slot.allDay ? new Date(day.getUTCFullYear(), day.getUTCMonth(), day.getUTCDate()) : day);
      setOpened({ slot, event, readOnly: false });
    } catch {
      /* the event has gone since: the calendar is shown as it is */
    }
  }, [shell]);
  useEffect(() => {
    showAsked(Object.fromEntries(new URLSearchParams(window.location.search)));
    return shell.on('app:link', showAsked);
  }, [shell, showAsked]);

  /* ── actions ──────────────────────────────────────────────────────────── */

  const go = useCallback((n) => setCursor((c) => (view === 'month' ? new Date(c.getFullYear(), c.getMonth() + n, 1) : addDays(c, n * (view === 'week' ? 7 : view === 'day' ? 1 : 30)))), [view]);
  /** The small month's arrows: the main view a month on or back, on the same day of the month where there is one. */
  const shiftMonth = useCallback((n) => setCursor((c) => new Date(c.getFullYear(), c.getMonth() + n, Math.min(c.getDate(), new Date(c.getFullYear(), c.getMonth() + n + 1, 0).getDate()))), []);
  const newEvent = useCallback((at = null, allDay = false) => setForm({ ...blankForm(at, allDay), calendarId: calendars.find((c) => c.visible)?.id || calendars[0]?.id || null }), [calendars]);

  const openSlot = useCallback(
    async (slot) => {
      if (String(slot.id).startsWith('file:')) {
        setOpened({ slot, event: null, readOnly: true });
        return;
      }
      try {
        const event = await shell.calendar.get({ id: slot.id });
        setOpened({ slot, event, readOnly: false });
      } catch (err) {
        toast(err.message, { tone: 'bad' });
      }
    },
    [shell, toast]
  );

  /**
   * The form's event, with its Talk meeting set up first when one is asked for, so the event is never kept or sent
   * without its link. Null when the meeting could not be set up: the form then says why beside the meeting, and offers
   * to save the event without it (how.meeting === false).
   */
  const eventWithMeeting = useCallback(async (how) => {
    const event = eventFrom(form);
    if (!form.meet || how?.meeting === false || meetingOf(event)) return event;
    const made = await addMeeting(shell, { name: event.summary, at: event.allDay ? null : event.start?.at ?? null, live: form.meetLive === true, location: event.location, description: event.description });
    if (made.error) {
      setForm((f) => (f ? { ...f, meetProblem: made.error } : f));
      toast(meetProblemText(made.error), { tone: 'bad', ms: 6000 });
      return null;
    }
    setForm((f) => (f ? { ...f, location: made.location, description: made.description, meet: false, meetProblem: null } : f));
    return { ...event, location: made.location, description: made.description };
  }, [form, shell, toast]);

  const saveForm = useCallback(async (how) => {
    if (!form) return;
    try {
      const event = await eventWithMeeting(how);
      if (!event) return;
      const saved = await shell.calendar.save({ calendarId: form.calendarId, event, scope: form.scope, original: form.original });
      setForm(null);
      setOpened(null);
      await refresh();
      // People on the list: the message with the invitation offered, as the Invite field's hint says.
      if (saved?.attendees?.length) setOffer({ id: saved.id, summary: saved.summary, count: saved.attendees.length, fresh: !form.id });
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [form, shell, refresh, toast, eventWithMeeting]);

  /** Save and send: the invitation, or the change to one sent before, mailed from the account Mail sends new mail from. */
  const sendForm = useCallback(async () => {
    if (!form) return;
    let saved = null;
    try {
      // Sent with its meeting, or not sent: an invitation never goes out missing the link the person asked for.
      const event = await eventWithMeeting();
      if (!event) return;
      saved = await shell.calendar.save({ calendarId: form.calendarId, event, scope: form.scope, original: form.original });
      setForm(null);
      setOpened(null);
      const r = await shell.calendar.sendInvitation({ id: saved.id, words: mailWords() });
      await refresh();
      toast(tn(r.to.length, r.update ? 'The change is sent to {count} person from {address}.' : 'The invitation is sent to {count} person from {address}.', r.update ? 'The change is sent to {count} people from {address}.' : 'The invitation is sent to {count} people from {address}.', { address: r.from }), { tone: 'good', ms: 6000 });
      if (r.refused?.length) toast(t('calendar.server-turned-down', { addresses: r.refused.join(', ') }), { tone: 'bad', ms: 10000 });
    } catch (err) {
      await refresh();
      toast(saved ? t('calendar.saved-not-sent', { reason: err.message }) : err.message, { tone: 'bad', ms: 10000 });
    }
  }, [form, shell, refresh, toast]);

  const removeOpened = useCallback(
    async (scope = 'all') => {
      if (!opened?.event) return;
      const event = opened.event;
      // A meeting this person sent out: the people invited are asked about first, as Outlook asks.
      if (event.organizedHere && event.sentTo?.length) {
        const { response } = await shell.dialog.message({
          type: 'question',
          message: t('calendar.tell-people-invited'),
          detail: tn(event.sentTo.length, 'calendar.cancellation-goes-count'),
          buttons: [t('calendar.send-the-cancellation'), t('calendar.delete-without-telling'), t('common.cancel')],
          cancelId: 2,
        });
        if (response === 2) return;
        if (response === 0) {
          try {
            const r = await shell.calendar.sendCancel({ id: event.id, scope, original: opened.slot.original, words: mailWords() });
            if (r.sent) toast(tn(r.to.length, 'calendar.cancellation-sent-count'), { tone: 'good' });
          } catch (err) {
            toast(t('calendar.not-deleted-cancellation', { reason: err.message }), { tone: 'bad', ms: 10000 });
            return;
          }
        }
      }
      await shell.calendar.remove({ id: event.id, scope, original: opened.slot.original });
      setOpened(null);
      await refresh();
    },
    [opened, shell, refresh, toast]
  );

  const importFile = useCallback(
    async (path = null) => {
      const target = path || (await pickOpen(shell, 'calendar'));
      if (!target) return;
      try {
        const r = await shell.calendar.importFile({ path: target });
        setFile(null);
        await refresh();
        toast(t('calendar.added-added-updated', { added: r.added, updated: r.updated, calendar: r.calendar }), { tone: 'good', ms: 6000 });
      } catch (err) {
        toast(err.message, { tone: 'bad', ms: 8000 });
      }
    },
    [shell, refresh, toast]
  );

  const exportFile = useCallback(async () => {
    const target = await pickSave(shell, 'calendar', 'calendar.ics');
    if (!target) return;
    try {
      const r = await shell.calendar.exportFile({ path: target });
      toast(tn(r.count, 'calendar.wrote-count-event'), { tone: 'good' });
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [shell, toast]);

  const respond = useCallback(
    async (partstat) => {
      if (!file?.invitation) return;
      try {
        const r = await shell.calendar.answer({ path: file.path, partstat, words: mailWords() });
        // No account of the address invited to send it from: the answer opens in Mail, ready to send.
        if (!r.sent && r.replyPath && r.organizer?.email) {
          shell.win.create({ app: 'mail', query: { to: r.organizer.email, subject: r.subject, attach: r.replyPath, size: r.replySize } });
        }
        setFile(null);
        await refresh();
        if (r.sent) toast(r.kept ? t('calendar.added-calendar-answer', { name: r.organizer?.name || r.organizer?.email }) : t('calendar.declined-answer-sent', { name: r.organizer?.name || r.organizer?.email }), { tone: 'good', ms: 6000 });
        else toast(r.kept ? t('calendar.added-calendar-reply') : t('calendar.declined-reply-ready'), { tone: 'good', ms: 6000 });
      } catch (err) {
        toast(err.message, { tone: 'bad', ms: 8000 });
      }
    },
    [file, shell, refresh, toast]
  );

  /** A message to the people invited, with the invitation attached, opened in Mail. */
  const sendInvitation = useCallback(async (id) => {
    try {
      const r = await shell.calendar.invitationFile({ id });
      shell.win.create({ app: 'mail', query: { to: r.to.join(', '), subject: r.subject, attach: r.path, size: r.size } });
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [shell, toast]);
  const invite = useCallback(() => {
    if (opened?.event?.attendees?.length) sendInvitation(opened.event.id);
  }, [opened, sendInvitation]);

  const toggleCalendar = useCallback(
    async (cal) => {
      await shell.calendar.saveCalendar({ calendar: { id: cal.id, visible: !cal.visible } });
      await refresh();
    },
    [shell, refresh]
  );
  // Home → Sync: every account now, and what moved said.
  const [accountsOpen, setAccountsOpen] = useState(false);
  // File, Print: the shown view on paper (calendar-print.js).
  const [printing, setPrinting] = useState(false);
  const [deskOpen, setDeskOpen] = useState(false);
  // Month: each day shows as many of its events as its box has room for and
  // "+N more" at its foot for the rest, as Outlook's month does. The room is
  // measured as the window draws it (a day's box, its date's line, an event
  // and "+N more", from a probe kept out of sight in the grid) and measured
  // again whenever the month changes size: `all` events fit when none is
  // left out, `withMore` when "+N more" takes the last line.
  const [monthFit, setMonthFit] = useState(null);
  const monthRef = useRef(null);
  const measureMonth = useCallback(() => {
    const host = monthRef.current;
    const probe = host?.querySelector('.cal-month-probe');
    const cells = host ? [...host.querySelectorAll('.cal-month-grid > .cal-day')] : [];
    if (!probe || !cells.length) return;
    const cs = getComputedStyle(cells[0]);
    const px = (v) => parseFloat(v) || 0;
    // The shortest of the six weeks (they differ by a fraction of a pixel), less its borders and padding.
    const box = Math.min(...cells.filter((_, i) => i % 7 === 0).map((c) => c.getBoundingClientRect().height))
      - px(cs.borderTopWidth) - px(cs.borderBottomWidth) - px(cs.paddingTop) - px(cs.paddingBottom);
    const gap = px(cs.rowGap);
    const tall = (sel) => probe.querySelector(sel)?.getBoundingClientRect().height || 0;
    const room = box - tall('.cal-probe-top');
    const step = tall('.cal-probe-chip') + gap;
    if (step <= gap) return;
    const next = {
      all: Math.max(0, Math.floor((room + 0.01) / step)),
      withMore: Math.max(0, Math.floor((room - gap - tall('.cal-probe-more') + 0.01) / step)),
    };
    setMonthFit((was) => (was && was.all === next.all && was.withMore === next.withMore ? was : next));
  }, []);
  useLayoutEffect(() => {
    if (view !== 'month') return undefined;
    measureMonth();
    const grid = monthRef.current?.querySelector('.cal-month-grid');
    const watch = grid && typeof ResizeObserver === 'function' ? new ResizeObserver(() => measureMonth()) : null;
    watch?.observe(grid);
    window.addEventListener('resize', measureMonth);
    return () => {
      watch?.disconnect();
      window.removeEventListener('resize', measureMonth);
    };
  }, [view, hijri, measureMonth]);
  // "+N more" opens the day's events in a small list over the month, as
  // Outlook's does: the day's name opens the day, an event opens the event,
  // and Escape, a click elsewhere or a change of size puts it away.
  const [peek, setPeek] = useState(null);
  const peekRef = useRef(null);
  useEffect(() => setPeek(null), [view, cursor]);
  useEffect(() => {
    if (!peek) return undefined;
    const off = () => setPeek(null);
    const key = (e) => { if (e.key === 'Escape') setPeek(null); };
    window.addEventListener('mousedown', off);
    window.addEventListener('blur', off);
    window.addEventListener('resize', off);
    window.addEventListener('keydown', key);
    peekRef.current?.focus({ preventScroll: true });
    return () => {
      window.removeEventListener('mousedown', off);
      window.removeEventListener('blur', off);
      window.removeEventListener('resize', off);
      window.removeEventListener('keydown', key);
    };
  }, [peek]);
  // Kept inside the month: a list taller than the room left under its day moves up.
  useLayoutEffect(() => {
    const el = peekRef.current;
    const host = monthRef.current;
    if (!el || !host) return;
    const over = el.offsetTop + el.offsetHeight - host.clientHeight;
    if (over > 0) el.style.top = `${Math.max(0, el.offsetTop - over)}px`;
  }, [peek]);
  const syncAll = useCallback(async () => {
    const results = (await shell.dav.sync({})) || [];
    if (!results.length) { setAccountsOpen(true); return; }
    const failed = results.find((r) => r.error);
    if (failed) toast(failed.error, { tone: 'warn', ms: 5500 });
    else toast(t('common.synced-received-sent', { received: results.reduce((n, r) => n + (r.received || 0), 0), sent: results.reduce((n, r) => n + (r.sent || 0), 0) }), { tone: 'good' });
    await refresh();
  }, [shell, toast, refresh]);
  const addCalendar = useCallback(async () => {
    const name = `Calendar ${calendars.length + 1}`;
    await shell.calendar.saveCalendar({ calendar: { name } });
    await refresh();
  }, [shell, calendars, refresh]);

  const appMenu = useAppMenu({ shell, appKey: 'calendar', onNew: () => newEvent(), onOpen: () => importFile() });
  const commands = useMemo(
    () => ({
      'event.new': { label: t('calendar.new-event'), icon: 'plus', key: 'Mod+N', run: () => newEvent() },
      'view.today': { label: t('common.today'), icon: 'clock', key: 'Mod+T', run: () => setCursor(new Date()) },
      'view.month': { label: t('common.month'), icon: 'grid', run: () => setView('month') },
      'view.week': { label: t('calendar.week'), icon: 'table', run: () => setView('week') },
      'view.day': { label: t('common.day'), icon: 'file', run: () => setView('day') },
      'view.agenda': { label: t('calendar.agenda'), icon: 'list', run: () => setView('agenda') },
      'file.import': { label: t('common.import-2'), icon: 'import', key: 'Mod+O', run: () => importFile() },
      'file.export': { label: t('common.export-2'), icon: 'export', run: exportFile },
      'file.print': { label: t('common.print-2'), icon: 'print', key: 'Mod+P', global: true, run: () => setPrinting(true) },
    }),
    [newEvent, importFile, exportFile]
  );
  useCommands(commands, [view, cursor]);

  const title = view === 'month' ? `${MONTHS[cursor.getMonth()]} ${cursor.getFullYear()}${hijri && hijriSpan(cursor) ? ` · ${hijriSpan(cursor)}` : ''}` : view === 'week' ? t('calendar.week-of-date', { date: `${range.from.getDate()} ${MONTHS_SHORT[range.from.getMonth()]} ${range.from.getFullYear()}` }) : view === 'day' ? `${DAYS[weekIndex(cursor)]} ${cursor.getDate()} ${MONTHS[cursor.getMonth()]} ${cursor.getFullYear()}` : t('calendar.next-30-days');

  /* ── views ────────────────────────────────────────────────────────────── */

  const visible = useMemo(() => slots.filter((s) => s.file || calendars.find((c) => c.id === s.calendarId)?.visible !== false), [slots, calendars]);

  const chip = (slot, key, extra = '') => (
    <button
      type="button"
      key={key}
      className={`cal-chip${slot.allDay ? ' allday' : ''}${extra}`}
      style={{ '--c': slot.colour }}
      title={`${slot.summary}${slot.location ? ` — ${slot.location}` : ''}`}
      onClick={(e) => { e.stopPropagation(); openSlot(slot); }}
    >
      {slot.allDay ? null : <span className="t">{clock(slot.start)}</span>}
      <span className="s">{slot.summary}</span>
    </button>
  );

  const monthView = () => {
    const days = [];
    for (let i = 0; i < 42; i++) days.push(addDays(range.from, i));
    const byDay = new Map();
    for (const s of visible) {
      const { first, last } = slotDays(s);
      for (let d = first; d <= last; d = addDays(d, 1)) {
        const k = isoDate(d);
        if (!byDay.has(k)) byDay.set(k, []);
        byDay.get(k).push(s);
      }
    }
    const order = (a, b) => Number(b.allDay) - Number(a.allDay) || a.start - b.start;
    // An event over several days keeps one row through each week it crosses, its pieces joined from day to day as
    // one bar: the rows are given out a week at a time, longest first, each the lowest free on all its days there.
    const lanes = new Map(); // week index -> Map(slot -> lane)
    for (let w = 0; w < 6; w++) {
      const weekFirst = days[w * 7];
      const weekLast = days[w * 7 + 6];
      const spanning = visible.filter((sl) => { const { first, last } = slotDays(sl); return last > first && first <= weekLast && last >= weekFirst; })
        .sort((a, b) => slotDays(a).first - slotDays(b).first || (slotDays(b).last - slotDays(b).first) - (slotDays(a).last - slotDays(a).first) || order(a, b));
      const taken = []; // lane -> Set of day indexes in the week
      const mine = new Map();
      for (const sl of spanning) {
        const { first, last } = slotDays(sl);
        const from = Math.max(0, Math.round((first - weekFirst) / DAY));
        const to = Math.min(6, Math.round((last - weekFirst) / DAY));
        let lane = 0;
        while (taken[lane] && [...Array(to - from + 1).keys()].some((k) => taken[lane].has(from + k))) lane++;
        taken[lane] ||= new Set();
        for (let k = from; k <= to; k++) taken[lane].add(k);
        mine.set(sl, lane);
      }
      lanes.set(w, mine);
    }
    /** A day's chips: its events over several days in their rows (an empty row kept where one does not reach), then the rest. */
    const dayList = (d, index) => {
      const all = (byDay.get(isoDate(d)) || []).slice().sort(order);
      const mine = lanes.get(Math.floor(index / 7));
      const rows = [];
      for (const sl of all) if (mine.has(sl)) rows[mine.get(sl)] = sl;
      const spans = Array.from({ length: rows.length }, (_, i) => rows[i] || null);
      return [...spans, ...all.filter((sl) => !mine.has(sl))];
    };
    // Until the first measure, a guess; the measure comes before the first paint.
    const fit = monthFit || { all: 3, withMore: 2 };
    const peekDay = peek ? days.find((d) => isoDate(d) === peek.day) : null;
    return (
      <div className="cal-month" ref={monthRef}>
        <div className="cal-month-head">{DAYS.map((d) => <div key={d}>{d}</div>)}</div>
        <div className="cal-month-grid" data-fit={monthFit ? `${monthFit.all}/${monthFit.withMore}` : ''}>
          {days.map((d, index) => {
            const list = dayList(d, index);
            const shown = list.length > fit.all ? list.slice(0, fit.withMore) : list;
            const more = list.length > shown.length ? (
              <button
                type="button"
                className="cal-more"
                onMouseDown={(e) => { if (peek?.day === isoDate(d)) e.stopPropagation(); }}
                onClick={(e) => {
                  e.stopPropagation();
                  if (peek?.day === isoDate(d)) { setPeek(null); return; }
                  const box = e.currentTarget.closest('.cal-day').getBoundingClientRect();
                  const host = monthRef.current.getBoundingClientRect();
                  setPeek({ day: isoDate(d), left: box.left - host.left, top: box.top - host.top, width: box.width });
                }}
              >
                {t('calendar.count-more', { count: list.length - shown.length })}{/* words-ok: code, not words */}
              </button>
            ) : null;
            return (
              <div
                key={isoDate(d)}
                data-date={isoDate(d)}
                role="group"
                aria-label={d.toLocaleDateString(language(), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })}
                aria-current={sameDay(d, today) ? 'date' : undefined}
                className={`cal-day${d.getMonth() !== cursor.getMonth() ? ' other' : ''}${sameDay(d, today) ? ' today' : ''}`}
                onClick={() => newEvent(new Date(d.getFullYear(), d.getMonth(), d.getDate(), 9), false)}
                onDoubleClick={(e) => e.stopPropagation()}
              >
                <div className="cal-day-top">
                  {hijri ? <span className="cal-day-h">{hijriLabel(d)}</span> : <span />}
                  <div className="cal-day-n">{d.getDate() === 1 ? `${d.getDate()} ${MONTHS_SHORT[d.getMonth()]}` : d.getDate()}</div>
                </div>
                {shown.map((s, i) => {
                  if (!s) return <span key={`gap-${i}`} className="cal-chip-gap" aria-hidden="true" />;
                  const { first, last } = slotDays(s);
                  if (last <= first) return chip(s, `${s.id}-${s.original}-${i}`);
                  // A piece of the bar: joined to the day before and after within the week, its words where it starts.
                  const column = index % 7;
                  const before = d > first && column > 0;
                  const after = d < last && column < 6;
                  const lead = !before;
                  return chip(s, `${s.id}-${s.original}-${i}`, ` span${before ? ' from-before' : ''}${after ? ' to-after' : ''}${lead ? '' : ' quiet'}`);
                })}
                {more}
              </div>
            );
          })}
          {/* Its own class names, drawn by the same rules, so nothing that looks for a day's events finds it. */}
          <div className="cal-month-probe" aria-hidden="true">
            <div className="cal-probe-top">
              {hijri ? <span className="cal-probe-h">{hijriLabel(days[0])}</span> : <span />}
              <div className="cal-probe-n">30</div>
            </div>
            <span className="cal-probe-chip"><span className="t">10:00</span><span className="s">Ag</span></span>{/* words-ok: a sample to measure, never seen */}
            <span className="cal-probe-more">+9</span>
          </div>
        </div>
        {peekDay ? (
          <div
            ref={peekRef}
            className={`cal-peek${sameDay(peekDay, today) ? ' today' : ''}`}
            role="dialog"
            tabIndex={-1}
            aria-label={`${DAYS_LONG[weekIndex(peekDay)]} ${peekDay.getDate()} ${MONTHS[peekDay.getMonth()]}`}
            style={{ left: Math.max(0, Math.min(peek.left - 10, (monthRef.current?.clientWidth || 0) - Math.max(peek.width + 20, 240))), top: Math.max(0, peek.top - 6), width: Math.max(peek.width + 20, 240) }}
            onMouseDown={(e) => e.stopPropagation()}
            onClickCapture={(e) => { if (e.target.closest('.cal-chip')) setPeek(null); }}
            onClick={(e) => e.stopPropagation()}
          >
            <div className="cal-peek-top">
              <button type="button" className="cal-peek-head" onClick={() => { setCursor(peekDay); setView('day'); setPeek(null); }}>
                <span className="dd">{peekDay.getDate()}</span>
                <span className="dw">
                  <span className="dn">{DAYS_LONG[weekIndex(peekDay)]}</span>
                  <span className="dm">{MONTHS[peekDay.getMonth()]} {peekDay.getFullYear()}</span>
                </span>
              </button>
              <button type="button" className="cal-peek-x" aria-label={t('common.close')} onClick={() => setPeek(null)}><Icon name="close" size={14} /></button>
            </div>
            <div className="cal-peek-list">{(byDay.get(isoDate(peekDay)) || []).slice().sort(order).map((s, i) => chip(s, `${s.id}-${s.original}-${i}`))}</div>
          </div>
        ) : null}
      </div>
    );
  };

  const timeGrid = (days) => {
    const allDay = visible.filter((s) => s.allDay);
    const timed = visible.filter((s) => !s.allDay);
    // The second zone's hours: what its clock says at each of this computer's hours on the first day shown.
    const two = secondZone && secondZone !== LOCAL_ZONE;
    const first = days[0];
    return (
      <div className={`cal-time${two ? ' two' : ''}`}>
        <div className="cal-time-head">
          {two ? <div className="cal-gutter cal-zone-name" title={secondZone}>{zonePlace(secondZone)}</div> : null}
          <div className={`cal-gutter${two ? ' cal-zone-name' : ''}`} title={two ? LOCAL_ZONE : undefined}>{two ? zonePlace(LOCAL_ZONE) : null}</div>
          {days.map((d) => (
            <div key={isoDate(d)} className={`cal-col-head${sameDay(d, today) ? ' today' : ''}`}>
              <span className="dn">{DAYS[weekIndex(d)]}</span> <span className="dd">{d.getDate()}</span>
              {hijri ? <span className="dh">{hijriLabel(d)}</span> : null}
            </div>
          ))}
        </div>
        <div className="cal-allday">
          {two ? <div className="cal-gutter" /> : null}
          <div className="cal-gutter">{t('calendar.all-day-2')}</div>
          {days.map((d) => (
            <div key={isoDate(d)} className="cal-allday-cell" onClick={() => newEvent(new Date(d.getFullYear(), d.getMonth(), d.getDate()), true)}>
              {allDay.filter((s) => { const { first, last } = slotDays(s); return d >= first && d <= last; }).map((s, i) => chip(s, `${s.id}-${i}`))}
            </div>
          ))}
        </div>
        <div
          className="cal-hours"
          ref={(el) => {
            // Opened on 8:00, as Outlook opens on the working day, or an hour before the first event shown if that is earlier.
            const key = `${view}:${isoDate(days[0])}`;
            if (!el || el.dataset.opened === key) return;
            el.dataset.opened = key;
            const firsts = timed.filter((s) => days.some((d) => s.start < d.getTime() + DAY && s.end > d.getTime())).map((s) => new Date(s.start).getHours());
            // Less a little, so the hour's label, drawn over its line, is not cut off at the top.
            el.scrollTop = Math.max(0, Math.max(0, Math.min(8, ...firsts.map((h) => h - 1))) * HOUR_PX - 10);
          }}
        >
          {two ? (
            <div className="cal-gutter cal-zone-hours">
              {Array.from({ length: 24 }, (_, h) => <div key={h} className="cal-hour" style={{ height: HOUR_PX }}>{h ? clockIn(new Date(first.getFullYear(), first.getMonth(), first.getDate(), h).getTime(), secondZone) : ''}</div>)}
            </div>
          ) : null}
          <div className="cal-gutter">
            {Array.from({ length: 24 }, (_, h) => <div key={h} className="cal-hour" style={{ height: HOUR_PX }}>{h ? `${h}:00` : ''}</div>)}
          </div>
          {days.map((d) => {
            const dayStart = d.getTime();
            const mine = timed.filter((s) => s.start < dayStart + DAY && s.end > dayStart);
            return (
              <div
                key={isoDate(d)}
                className={`cal-col${sameDay(d, today) ? ' today' : ''}`}
                style={{ height: HOUR_PX * 24 }}
                onClick={(e) => {
                  const rect = e.currentTarget.getBoundingClientRect();
                  const hour = Math.floor(((e.clientY - rect.top) / HOUR_PX) * 2) / 2;
                  newEvent(new Date(d.getFullYear(), d.getMonth(), d.getDate(), Math.floor(hour), (hour % 1) * 60), false);
                }}
              >
                {Array.from({ length: 24 }, (_, h) => <div key={h} className="cal-line" style={{ top: h * HOUR_PX }} />)}
                {sameDay(d, today) ? <div className="cal-now" style={{ top: ((now - dayStart) / 3600000) * HOUR_PX }} /> : null}
                {mine.map((s, i) => {
                  const top = (Math.max(s.start, dayStart) - dayStart) / 3600000 * HOUR_PX;
                  const bottom = (Math.min(s.end, dayStart + DAY) - dayStart) / 3600000 * HOUR_PX;
                  const overlap = mine.filter((o) => o !== s && o.start < s.end && o.end > s.start);
                  const lane = overlap.filter((o) => o.start < s.start || (o.start === s.start && mine.indexOf(o) < i)).length;
                  const lanes = overlap.length + 1;
                  return (
                    <button
                      type="button"
                      key={`${s.id}-${s.original}-${i}`}
                      className={`cal-block${bottom - top < 36 ? ' short' : ''}`}
                      style={{ '--c': s.colour, top, height: Math.max(18, bottom - top), left: `${(lane / lanes) * 100}%`, width: `${100 / lanes}%` }}
                      title={s.summary}
                      onClick={(e) => { e.stopPropagation(); openSlot(s); }}
                    >
                      <span className="s">{s.summary}</span>
                      <span className="t">{clock(s.start)} – {clock(s.end)}</span>
                    </button>
                  );
                })}
              </div>
            );
          })}
        </div>
      </div>
    );
  };

  const agendaView = () => {
    const groups = new Map();
    for (const s of visible) {
      const { first, last } = slotDays(s);
      const count = Math.round((last - first) / DAY) + 1;
      for (let n = 0, d = first; d <= last; n++, d = addDays(d, 1)) {
        // Only the days inside the thirty: an event begun last week shows from today.
        if (d < range.from || d >= range.to) continue;
        const k = isoDate(d);
        if (!groups.has(k)) groups.set(k, []);
        groups.get(k).push(count > 1 ? { ...s, dayOf: { n: n + 1, count } } : s);
      }
    }
    const keys = [...groups.keys()].sort();
    return (
      <div className="cal-agenda">
        {keys.length ? keys.map((k) => {
          const d = new Date(`${k}T00:00:00`);
          return (
            <div key={k} className={`cal-agenda-day${sameDay(d, today) ? ' today' : ''}`}>
              <div className="cal-agenda-date"><span className="dn">{DAYS[weekIndex(d)]}</span><span className="dd">{d.getDate()}</span><span className="dm">{MONTHS_SHORT[d.getMonth()]}</span></div>
              <div className="cal-agenda-list">
                {groups.get(k).sort((a, b) => Number(b.allDay) - Number(a.allDay) || a.start - b.start).map((s, i) => (
                  <button type="button" key={`${s.id}-${i}`} className="cal-agenda-item" style={{ '--c': s.colour }} onClick={() => openSlot(s)}>
                    <span className="t">{s.dayOf ? t('calendar.day-n-count', s.dayOf) : s.allDay ? t('calendar.all-day-2') : `${clock(s.start)} – ${clock(s.end)}`}</span>
                    <span className="s">{s.summary}</span>
                    {s.location ? <span className="l">{s.location}</span> : null}
                  </button>
                ))}
              </div>
            </div>
          );
        }) : <Empty icon="calendar" title={t('calendar.nothing-next-thirty')}>{t('calendar.press-ctrl-n')}</Empty>}
      </div>
    );
  };

  const body = view === 'month' ? monthView() : view === 'week' ? timeGrid(Array.from({ length: 7 }, (_, i) => addDays(range.from, i))) : view === 'day' ? timeGrid([startOfDay(cursor)]) : agendaView();

  /* ── dialogs ──────────────────────────────────────────────────────────── */

  const set = (patch) => setForm((f) => ({ ...f, ...patch }));
  /** A person picked from Contacts for the Invite line: the address typed so far replaced by theirs, their name kept for the invitation. */
  const pickInvitee = (p) => setForm((f) => {
    const parts = f.attendees.split(/,\s*/);
    parts[parts.length - 1] = p.email;
    return { ...f, attendees: `${parts.filter(Boolean).join(', ')}, `, picked: [...(f.picked || []), { email: p.email, name: p.name || null, role: 'REQ-PARTICIPANT', partstat: 'NEEDS-ACTION', rsvp: true }] };
  });
  // Who does the address being typed match: the cards, then the people mail has seen.
  const typing = form ? (form.attendees.split(/,\s*/).pop() || '').trim() : '';
  useEffect(() => {
    if (typing.length < 2) { setSuggestions([]); return undefined; }
    let live = true;
    invitePeople(shell, typing, 6).then((list) => { if (live) setSuggestions(list || []); }).catch(() => {});
    return () => { live = false; };
  }, [shell, typing]);
  /** A room or a resource invited: its mailbox on the Invite line as a room's line (CUTYPE), and its name the place when none is set. */
  const pickRoom = (r) => setForm((f) => {
    const typed = f.attendees.split(/,\s*/).map((x) => x.trim()).filter(Boolean);
    if (typed.some((x) => x.toLowerCase() === r.email.toLowerCase())) return f;
    return {
      ...f,
      attendees: [...typed, r.email].join(', '),
      location: f.location.trim() ? f.location : [r.name, r.where].filter(Boolean).join(', '),
      picked: [...(f.picked || []), { email: r.email, name: r.name, role: 'NON-PARTICIPANT', partstat: 'NEEDS-ACTION', rsvp: true, type: r.kind === 'resource' ? 'RESOURCE' : 'ROOM' }],
    };
  });
  // The rooms for the time being chosen, asked again as it changes.
  const roomSpan = form && rooms !== null ? (() => { try { const e = eventFrom(form); return `${e.start.at}|${e.end.at}`; } catch { return null; } })() : null;
  const peopleCount = form ? form.attendees.split(/[,;\s]+/).filter((x) => x.includes('@')).length : 0;
  // A Talk meeting on the event: who of the invitees it cannot take, said before it is saved.
  const [meetGuests, setMeetGuests] = useState(null);
  const meetGuestsKey = form && (form.meet || meetingOf(form)) && canMeet(shell) ? form.attendees : null;
  useEffect(() => {
    if (meetGuestsKey == null) { setMeetGuests(null); return undefined; }
    let gone = false;
    const timer = setTimeout(() => {
      meetingGuests(shell, meetGuestsKey.split(/[,;\s]+/)).then((g) => { if (!gone) setMeetGuests(g); }, () => { if (!gone) setMeetGuests(null); });
    }, 300);
    return () => { gone = true; clearTimeout(timer); };
  }, [shell, meetGuestsKey]);
  // "Check availability": each address on the Invite line, free or busy then (calendar.availability).
  const [avail, setAvail] = useState(null);
  const availKey = form ? (() => { try { const e = eventFrom(form); return `${e.start.at}|${e.end.at}|${form.attendees}`; } catch { return null; } })() : null;
  useEffect(() => setAvail(null), [availKey]);
  const checkAvailability = useCallback(async (ask = true) => {
    if (!availKey || !shell.calendar.availability) return;
    const [start, end] = availKey.split('|').map(Number);
    const emails = form.attendees.split(/[,;\s]+/).map((x) => x.trim()).filter((x) => x.includes('@'));
    if (!emails.length) return;
    if (ask) setAvail((a) => ({ ...(a || {}), busy: true }));
    try {
      const r = await shell.calendar.availability({ emails, start, end, ask });
      setAvail({ key: availKey, rows: r.rows, from: r.from });
    } catch (err) {
      setAvail(null);
      toast(err.message, { tone: 'bad' });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [availKey, shell, toast]);
  // An answer by mail arrives as a change to the calendar: looked at again, nobody asked twice.
  const waitingOn = avail?.rows?.some((r) => r.asked && r.free === null);
  useEffect(() => (waitingOn ? shell.on('calendar:changed', () => checkAvailability(false)) : undefined), [waitingOn, shell, checkAvailability]);
  useEffect(() => {
    if (!roomSpan || !shell.calendar.rooms) return undefined;
    let live = true;
    const [start, end] = roomSpan.split('|').map(Number);
    shell.calendar.rooms({ start, end, uid: form?.uid || null, people: peopleCount + 1 }).then((list) => { if (live) setRooms(list || []); }).catch(() => { if (live) setRooms([]); });
    return () => { live = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, roomSpan, peopleCount]);
  /** The start moved, and the end with it: the event keeps its length, as Outlook's does. */
  const moveStart = (patch) => setForm((f) => {
    const at = (date, time) => {
      const [y, m, d] = String(date || '').split('-').map(Number);
      const [H, M] = String(time || '00:00').split(':').map(Number);
      return Date.UTC(y, m - 1, d, H || 0, M || 0);
    };
    const next = { ...f, ...patch };
    const length = at(f.endDate || f.date, f.allDay ? null : f.endTime) - at(f.date, f.allDay ? null : f.time);
    const end = at(next.date, next.allDay ? null : next.time) + Math.max(0, length);
    // Half typed (a date being cleared to type another): the end stays until there is a start.
    if (!Number.isFinite(end)) return next;
    const iso = new Date(end).toISOString();
    return { ...next, endDate: iso.slice(0, 10), endTime: next.allDay ? next.endTime : iso.slice(11, 16) };
  });
  /** Only this occurrence, or every one: the day and time shown follow, unless they were changed. */
  const setScope = (scope) => setForm((f) => {
    const was = scope === 'all' ? f.oneWhen : f.seriesWhen;
    const next = scope === 'all' ? f.seriesWhen : f.oneWhen;
    const untouched = was && ['date', 'time', 'endDate', 'endTime'].every((k) => f[k] === was[k]);
    return { ...f, scope, ...(untouched && next ? next : {}) };
  });
  const formAt = form && !form.allDay ? (() => {
    const [y, m, d] = form.date.split('-').map(Number);
    const [H, M] = (form.time || '09:00').split(':').map(Number);
    return localToUtc({ y, m, d, H, M }, form.zone || LOCAL_ZONE);
  })() : null;
  const occurrence = form && form.id && form.rule && form.original != null;
  // People on the list, an account to send from, and this person organizing it: Send mails the invitation.
  const canSend = Boolean(form && sender && form.organizedHere !== false && /@/.test(form.attendees || ''));
  const editor = form ? (
    <Dialog
      title={form.id ? t('calendar.edit-event') : t('calendar.new-event')}
      width={560}
      onClose={() => setForm(null)}
      actions={
        canSend ? (
          <>
            <Button label={t('common.cancel')} onClick={() => setForm(null)} />
            <Button label={t('common.save')} title={t('calendar.keep-without-sending')} onClick={saveForm} />
            <Button primary className="cal-send" icon="send" label={form.sent ? t('calendar.send-update') : t('common.send')} title={t('calendar.from-address', { address: sender.address })} onClick={sendForm} />
          </>
        ) : (
          <>
            <Button label={t('common.cancel')} onClick={() => setForm(null)} />
            <Button primary label={t('common.save')} onClick={saveForm} />
          </>
        )
      }
    >
      <div className="cal-form">
        <Input className="rw-input cal-title" value={form.summary} placeholder={t('common.title')} autoFocus onChange={(e) => set({ summary: e.target.value })} onKeyDown={(e) => { if (e.key === 'Enter') saveForm(); }} />
        {occurrence ? (
          <Field label={t('common.change')}>
            <Select className="cal-scope" value={form.scope} onChange={(e) => setScope(e.target.value)}>
              <option value="this">{t('calendar.only-this-occurrence')}</option>
              <option value="all">{t('calendar.every-occurrence')}</option>
            </Select>
          </Field>
        ) : null}
        <label className="cal-check"><input type="checkbox" checked={form.allDay} onChange={(e) => set({ allDay: e.target.checked })} /> {t('calendar.all-day')}</label>
        <div className="cal-when">
          <Field label={t('common.starts')}><div className="cal-dt"><Input type="date" value={form.date} onChange={(e) => moveStart({ date: e.target.value })} />{form.allDay ? null : <Input type="time" aria-label={t('calendar.start-time')} value={form.time} onChange={(e) => moveStart({ time: e.target.value })} />}</div></Field>
          <Field label={t('common.ends')}><div className="cal-dt"><Input type="date" value={form.endDate} onChange={(e) => set({ endDate: e.target.value })} />{form.allDay ? null : <Input type="time" aria-label={t('calendar.end-time')} value={form.endTime} onChange={(e) => set({ endTime: e.target.value })} />}</div></Field>
        </div>
        {form.allDay ? null : (
          <Field label={t('calendar.time-zone')} hint={form.zone !== LOCAL_ZONE && formAt != null ? t('calendar.time-computer', { time: new Date(formAt).toLocaleString(language(), { weekday: 'short', hour: '2-digit', minute: '2-digit' }) }) : null}>
            <Select className="cal-zone" value={form.zone || LOCAL_ZONE} onChange={(e) => set({ zone: e.target.value })}>
              {zoneChoices(formAt ?? Date.now()).map((z) => <option key={z.zone} value={z.zone}>{z.label}</option>)}
            </Select>
          </Field>
        )}
        <div className="cal-when">
          {form.scope === 'this' && occurrence ? null : (
          <Field label={t('common.repeat')}>
            <Select value={form.repeat} onChange={(e) => set({ repeat: e.target.value })}>
              <option value="none">{t('calendar.does-not-repeat')}</option>
              <option value="daily">{t('calendar.every-day')}</option>
              <option value="weekdays">{t('calendar.every-weekday')}</option>
              <option value="weekly">{t('calendar.every-week')}</option>
              <option value="monthly">{t('calendar.every-month')}</option>
              <option value="yearly">{t('calendar.every-year')}</option>
              {form.rule ? <option value="custom">{t('calendar.freq', { freq: form.rule.freq.toLowerCase() })}</option> : null}
            </Select>
          </Field>
          )}
          {/* A repeating event keeps its Reminder beside its Until. */}
          <Field label={t('calendar.reminder')}>
            <Select className="cal-reminder" value={form.reminder} onChange={(e) => set({ reminder: e.target.value })}>
              <option value="none">{t('common.none')}</option>
              {REMINDERS.map(([v, label]) => <option key={v} value={v}>{label}</option>)}
              {form.reminder !== 'none' && form.reminder !== 'kept' && !REMINDERS.some(([v]) => v === form.reminder) ? <option value={form.reminder}>{tn(Number(form.reminder), 'calendar.count-minute-before')}</option> : null}
              {form.reminderWas === 'kept' ? <option value="kept">{t('common.as-it-is')}</option> : null}
            </Select>
          </Field>
        </div>
        {form.repeat !== 'none' && !(form.scope === 'this' && occurrence) ? (
          <div className="cal-when">
            <Field label={t('calendar.until')} hint={t('calendar.blank-no-end')}><Input type="date" value={form.repeatUntil} onChange={(e) => set({ repeatUntil: e.target.value })} /></Field>
          </div>
        ) : null}
        <Field label={t('common.location')}><Input value={form.location} placeholder={t('common.where')} onChange={(e) => set({ location: e.target.value })} /></Field>
        <Field label={t('common.calendar')}>
          <Select value={form.calendarId || ''} onChange={(e) => set({ calendarId: e.target.value })}>{calendars.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}</Select>
        </Field>
        <Field label={t('calendar.invite')} hint={canSend ? t('calendar.addresses-separated-commas', { address: sender.address }) : t('calendar.addresses-separated')}>
          <Input className="cal-invitees" value={form.attendees} placeholder="kim@example.com, sam@example.org" onChange={(e) => set({ attendees: e.target.value })} />{/* words-ok: example addresses */}
          {suggestions.length ? (
            <div className="cal-suggest" role="listbox" aria-label={suggestions.some((p) => p.source === 'talk') ? t('calendar.people-contacts-talk') : t('calendar.people-from-contacts')}>
              {suggestions.map((p) => (
                <button key={p.email} type="button" role="option" aria-selected="false" className="cal-suggest-item" data-source={p.source || null} onClick={() => { pickInvitee(p); setSuggestions([]); }}>
                  <b>{p.name || p.email}</b>{p.name ? <span>{p.email}</span> : null}
                </button>
              ))}
            </div>
          ) : null}
          <div className="cal-room-bar">
            <Button ghost className="cal-add-room" icon="home" label={rooms === null ? t('calendar.add-a-room') : t('calendar.hide-the')} onClick={() => setRooms((r) => (r === null ? [] : null))} />
            {shell.calendar.availability && peopleCount ? <Button ghost className="cal-avail-check" icon="clock" label={avail?.busy ? t('common.checking') : t('calendar.check')} title={t('calendar.each-person-invited')} disabled={Boolean(avail?.busy)} onClick={() => checkAvailability(true)} /> : null}
          </div>
          {avail?.rows ? (
            <div className="cal-avail" role="list" aria-label={t('calendar.availability')}>
              {avail.rows.map((r) => (
                <div key={r.email} role="listitem" className="cal-avail-row" data-email={r.email} data-state={r.free === true ? 'free' : r.free === false ? 'busy' : r.asked ? 'asked' : 'unknown'}>
                  <span className="cal-avail-who">{r.email}</span>
                  <span className={`cal-room-state ${r.free === true ? 'free' : r.free === false ? 'busy' : 'unknown'}`}>
                    {r.free === true ? t('common.free') : r.free === false ? t('common.busy') : r.asked ? t('calendar.asked-email-answer') : t('calendar.not-known')}
                  </span>
                </div>
              ))}
            </div>
          ) : null}
          {rooms !== null ? (
            <div className="cal-rooms" role="list" aria-label={t('calendar.rooms-and-resources')}>
              {!rooms.length ? <div className="cal-rooms-none">{t('calendar.no-rooms-yet')}</div> : null}
              {rooms.map((r) => {
                const invited = form.attendees.toLowerCase().includes(r.email.toLowerCase());
                return (
                  <div key={r.id} role="listitem" className={`cal-room${r.free === false ? ' busy' : ''}`} data-email={r.email}>
                    <div className="cal-room-text">
                      <b>{r.name}</b>
                      <span>{[r.kind === 'resource' ? t('common.resource') : t('common.room'), r.capacity ? tn(r.capacity, 'common.count-seat') : null, r.where].filter(Boolean).join(', ')}</span>
                      {r.equipment?.length ? <span className="cal-room-kit">{r.equipment.join(', ')}</span> : null}
                    </div>
                    <span className={`cal-room-state ${r.free === true ? 'free' : r.free === false ? 'busy' : 'unknown'}`}>{r.free === true ? t('common.free') : r.free === false ? t('common.busy') : t('calendar.no-clash-known')}</span>
                    <Button className="cal-room-add" label={invited ? t('common.added') : t('common.add')} disabled={invited} onClick={() => pickRoom(r)} />
                  </div>
                );
              })}
            </div>
          ) : null}
        </Field>
        {canMeet(shell) ? (
          <Field label={t('common.meeting')}>
            {meetingOf(form) ? (
              <div className="cal-meet" data-meeting={meetingOf(form).code}>
                <span>{t('calendar.event-talk-meeting')}</span>
                {meetingOf(form).live ? <span className="cal-meet-live">{liveNotice({ name: form.organizer?.name || '' })}</span> : null}
                {meetingOf(form).recorded ? <span className="cal-meet-live cal-meet-recorded">{recordedNotice({ name: form.organizer?.name || '' })}</span> : null}
              </div>
            ) : (
              <div className="cal-meet">
                <label className="cal-meet-add"><input type="checkbox" checked={Boolean(form.meet)} onChange={(e) => set({ meet: e.target.checked, meetLive: e.target.checked ? form.meetLive : false, meetProblem: null })} /><span>{t('calendar.add-talk-meeting')}</span></label>
                {form.meet ? (
                  <label className="cal-meet-add cal-meet-live-switch"><input type="checkbox" checked={Boolean(form.meetLive)} onChange={(e) => set({ meetLive: e.target.checked })} /><span>{t('calendar.meeting-streamed-live')}</span></label>
                ) : null}
                {form.meet && form.meetLive ? <span className="cal-meet-hint">{t('calendar.invitation-says-everyone')}</span> : null}
                {form.meet && !form.meetLive ? <span className="cal-meet-hint cal-meet-plain">{t('calendar.not-streamed-live')}</span> : null}
                {form.meet ? <span className="cal-meet-hint cal-meet-rule">{ownMeetingRule()} {t('calendar.link-goes-invitation')}</span> : null}
                {form.meet && form.meetProblem ? (
                  <div className="cal-meet-problem" role="alert" data-problem={form.meetProblem}>
                    <span>{meetProblemText(form.meetProblem)}</span>
                    <span className="cal-meet-problem-actions">
                      {form.meetProblem === 'signed-out' || form.meetProblem === 'offline' || form.meetProblem === 'no-answer' ? <Button label={t('studio.guests.open-talk')} className="cal-meet-open-talk" onClick={() => openTalk(shell)} /> : null}
                      <Button label={t('calendar.save-without-meeting')} className="cal-meet-save-without" onClick={() => saveForm({ meeting: false })} />
                    </span>
                  </div>
                ) : null}
              </div>
            )}
            {meetGuests?.tooMany ? <span className="cal-meet-warn" role="status" data-warn="too-many">{t('calendar.talk-meeting-holds', { count: meetGuests.count })}</span> : null}
            {meetGuests?.strangers?.length ? <span className="cal-meet-warn" role="status" data-warn="not-contacts">{t('calendar.not-among-talk', { who: meetGuests.strangers.join(', ') })}</span> : null}
          </Field>
        ) : null}
        <Field label={t('common.notes')}><textarea className="rw-input cal-notes" rows={3} value={form.description} onChange={(e) => set({ description: e.target.value })} /></Field>
      </div>
    </Dialog>
  ) : null;

  const offerBox = offer ? (
    <Dialog
      title={offer.fresh ? t('calendar.send-the-invitation') : t('calendar.send-the-change')}
      width={420}
      className="cal-offer"
      onClose={() => setOffer(null)}
      actions={
        <>
          <Button label={t('common.not-now')} onClick={() => setOffer(null)} />
          <Button primary className="cal-offer-send" icon="send" label={offer.fresh ? t('calendar.send') : t('calendar.send-the')} onClick={() => { const id = offer.id; setOffer(null); sendInvitation(id); }} />
        </>
      }
    >
      <p className="cal-offer-text">{tn(offer.count, 'calendar.summary-count-person', { summary: offer.summary })}</p>
    </Dialog>
  ) : null;

  // The event's own zone, when it is not this computer's: its times on that clock too.
  const openedZone = opened?.event && !opened.slot.allDay ? ianaZone(opened.event.start?.tzid) : null;
  // The Talk meeting the opened event carries, read from its place and notes.
  const openedMeeting = opened ? meetingOf(opened.event || opened.slot) : null;
  const detail = opened ? (
    <Dialog
      title={opened.slot.summary}
      width={440}
      onClose={() => setOpened(null)}
      actions={
        opened.readOnly ? (
          <>
            <Button label={t('common.close')} onClick={() => setOpened(null)} />
            {file ? <Button primary label={t('calendar.add-calendar')} onClick={() => importFile(file.path)} /> : null}
          </>
        ) : (
          <>
            {opened.event?.rrule ? <Button label={t('calendar.delete-this')} onClick={() => removeOpened('this')} /> : null}
            <Button label={opened.event?.rrule ? t('calendar.delete-all') : t('common.delete')} onClick={() => removeOpened('all')} />
            {opened.event?.attendees?.length ? <Button label={t('calendar.send')} onClick={invite} /> : null}
            <Button primary label={opened.event?.rrule ? t('calendar.edit-this') : t('common.edit')} title={opened.event?.rrule ? t('calendar.occurrence-choose-every') : undefined} onClick={() => { setForm(formFrom(opened.event, opened.slot.original, opened.slot)); setOpened(null); }} />
          </>
        )
      }
    >
      <div className="cal-detail" style={{ '--c': opened.slot.colour }}>
        <div className="cal-detail-when">
          <Icon name="clock" size={14} />
          <span>
            {opened.slot.allDay
              ? t('calendar.when-all-day', { when: `${new Date(opened.slot.start).toUTCString().slice(0, 16)}${opened.slot.end - opened.slot.start > DAY ? ` – ${new Date(opened.slot.end - DAY).toUTCString().slice(0, 16)}` : ''}` })
              : `${new Date(opened.slot.start).toLocaleString(undefined, { weekday: 'short', day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' })} – ${clock(opened.slot.end)}`}
          </span>
        </div>
        {openedZone && openedZone !== LOCAL_ZONE ? <div className="cal-detail-line cal-detail-zone"><Icon name="globe" size={14} /><span>{t('calendar.start-end-zone', { start: clockIn(opened.slot.start, openedZone), end: clockIn(opened.slot.end, openedZone), zone: zonePlace(openedZone) })}</span></div> : null}
        {opened.event?.rule && opened.event.rule !== 'Does not repeat' ? <div className="cal-detail-line"><Icon name="refresh" size={14} /><span>{opened.event.rule}</span></div> : null}
        {opened.slot.location ? <div className="cal-detail-line"><Icon name="globe" size={14} /><span>{opened.slot.location}</span></div> : null}
        {opened.event?.attendees?.length ? <div className="cal-detail-line"><Icon name="contacts" size={14} /><span>{opened.event.attendees.map((a) => `${a.name || a.email}${a.partstat && a.partstat !== 'NEEDS-ACTION' ? ` (${ANSWERS[a.partstat] ?? a.partstat.toLowerCase()})` : ''}`).join(', ')}</span></div> : null}
        {openedMeeting ? (
          <div className="cal-detail-meet" data-meeting={openedMeeting.code}>
            {canJoinMeeting(shell) ? <Button primary icon="camera" className="cal-join" label={t('calendar.join-the-meeting')} onClick={() => joinMeeting(shell, openedMeeting.link)} /> : <span>{t('calendar.joining-needs-talk')}</span>}
            {openedMeeting.live ? <span className="cal-meet-live">{liveNotice({ name: opened.event?.organizer?.name || '' })}</span> : null}
            {openedMeeting.recorded ? <span className="cal-meet-live cal-meet-recorded">{recordedNotice({ name: opened.event?.organizer?.name || '' })}</span> : null}
          </div>
        ) : null}
        {opened.event?.description ? <p className="cal-detail-notes">{opened.event.description}</p> : null}
        <div className="cal-detail-cal"><span className="dot" />{opened.slot.calendar}</div>
      </div>
    </Dialog>
  ) : null;

  return (
    <AppFrame
      app={app}
      shell={shell}
      title={title}
      menu={appMenu}
      ribbon={
        <Ribbon
          tabs={[{ id: 'home', label: t('common.home') }, { id: 'view', label: t('common.view') }]}
          active={tab}
          onTab={setTab}
          quick={
            <>
              <Button icon="plus" title={t('calendar.new-event-ctrl')} onClick={() => newEvent()} />
              <Button icon="clock" title={t('calendar.today-ctrl-t')} onClick={() => setCursor(new Date())} />
            </>
          }
        >
          {tab === 'home' ? (
            <>
              <Group label={t('common.new')}>
                <Button tall icon="plus" label={t('calendar.new-event')} onClick={() => newEvent()} />
              </Group>
              <Group label={t('calendar.go-to')}>
                <Button tall icon="clock" label={t('common.today')} onClick={() => setCursor(new Date())} />
                <Button icon="chevronLeft" title={t('common.back')} onClick={() => go(-1)} />
                <Button icon="chevronRight" title={t('common.forward')} onClick={() => go(1)} />
              </Group>
              <Group label={t('common.arrange')}>
                <Button tall icon="file" label={t('common.day')} pressed={view === 'day'} onClick={() => setView('day')} />
                <Button tall icon="table" label={t('calendar.week')} pressed={view === 'week'} onClick={() => setView('week')} />
                <Button tall icon="grid" label={t('common.month')} pressed={view === 'month'} onClick={() => setView('month')} />
                <Button tall icon="list" label={t('calendar.agenda')} pressed={view === 'agenda'} onClick={() => setView('agenda')} />
                <Button tall icon="moon" label={t('calendar.hijri')} title={t('calendar.hijri-dates-beside')} pressed={hijri} onClick={toggleHijri} />
              </Group>
              <Group label={t('common.files')}>
                <Button tall icon="import" label={t('common.import')} title={t('calendar.events-ics')} onClick={() => importFile()} />
                <Button tall icon="export" label={t('common.export')} title={t('calendar.calendars-ics')} onClick={exportFile} />
                <Button tall icon="print" label={t('common.print')} title={t('calendar.print-view-shown')} onClick={() => setPrinting(true)} />
              </Group>
              <Group label={t('common.accounts')}>
                <Button tall icon="globe" label={t('common.accounts')} title={t('common.accounts-cal-dav')} onClick={() => setAccountsOpen(true)} />
                <Button tall icon="refresh" label={t('common.sync')} title={t('common.sync-every-account')} onClick={syncAll} />
              </Group>
            </>
          ) : (
            <>
              <Group label={t('common.calendars')}>
                <Button tall icon="plus" label={t('calendar.new-calendar')} onClick={addCalendar} />
              </Group>
              {shell.calendar.roomMailboxes ? (
                <Group label={t('calendar.rooms')}>
                  <Button tall icon="home" className="cal-desk-open" label={t('calendar.room-mailboxes')} title={t('calendar.mail-accounts-copy')} onClick={() => setDeskOpen(true)} />
                </Group>
              ) : null}
              <Group label={t('calendar.time-zones')}>
                <Field label={t('calendar.second-time-zone')}>
                  <Select className="cal-second-zone" value={secondZone || ''} onChange={(e) => chooseSecondZone(e.target.value)} title={t('calendar.hours-beside-computers')}>
                    <option value="">{t('common.none')}</option>
                    {zoneChoices(Date.now()).filter((z) => z.zone !== LOCAL_ZONE).map((z) => <option key={z.zone} value={z.zone}>{z.label}</option>)}
                  </Select>
                </Field>
              </Group>
            </>
          )}
        </Ribbon>
      }
    >
      <style>{CSS}</style>
      {accountsOpen ? <AccountsDialog shell={shell} kind="calendar" toast={toast} onClose={() => setAccountsOpen(false)} /> : null}
      {printing ? (
        <PrintDialog
          shell={shell}
          job={{
            name: title,
            // A month and a week are wider than they are tall: the way the paper goes unless a person chooses.
            orientation: () => (view === 'month' || view === 'week' ? 'landscape' : 'portrait'),
            // The calendars shown, for the key that names them on paper, and the computer's own clock style.
            html: (options) => calendarPrintHtml({
              view, from: range.from, to: range.to, cursor, slots: visible, title, options, ...pageWords(),
              calendars: calendars.filter((c) => c.visible !== false).map((c) => ({ id: c.id, name: c.name, colour: c.colour })),
              hourCycle: computerHourCycle(),
            }),
          }}
          onClose={() => setPrinting(false)}
        />
      ) : null}
      {deskOpen ? <RoomDeskDialog shell={shell} toast={toast} onClose={() => setDeskOpen(false)} /> : null}
      <Panel width={220} resizable>
        <div className="cal-side">
          <MiniMonth cursor={cursor} today={today} onPick={(d) => { setCursor(d); if (view === 'month') setView('day'); }} onShift={shiftMonth} />
          <div className="cal-cals">
            <div className="cal-cals-head">{t('calendar.my-calendars')}</div>
            {calendars.map((c) => (
              <label key={c.id} className="cal-cal" title={c.account ? t('calendar.kept-step-account') : undefined}>
                <input type="checkbox" checked={c.visible} onChange={() => toggleCalendar(c)} />
                <span className="dot" style={{ background: c.colour }} />
                <span className="n">{c.name}</span>
                <span className="k">{c.count || ''}</span>
              </label>
            ))}
            {file ? (
              <div className="cal-cal file">
                <span className="dot" style={{ background: '#8c6d1f' }} />
                <span className="n">{file.name}</span>
                <Button ghost icon="close" title={t('calendar.close-the-file')} onClick={() => setFile(null)} />
              </div>
            ) : null}
          </div>
        </div>
      </Panel>
      <Content>
        {file?.invitation ? (
          <div className="cal-invite">
            <Icon name="mail" size={16} />
            <div className="grow">
              <b>{file.invitation.organizer?.name || file.invitation.organizer?.email || t('common.someone')}</b> {t('calendar.invites-you-to')} <b>{file.invitation.summary}</b>
              {file.invitation.me?.partstat && file.invitation.me.partstat !== 'NEEDS-ACTION' ? <span> {'\u2014'} {t('calendar.you-answered-answer', { answer: ANSWERS[file.invitation.me.partstat] ?? file.invitation.me.partstat.toLowerCase() })}</span> : null}
            </div>
            <Button primary icon="check" label={t('common.accept')} onClick={() => respond('ACCEPTED')} />
            <Button label={t('common.tentative')} onClick={() => respond('TENTATIVE')} />
            <Button label={t('common.decline')} onClick={() => respond('DECLINED')} />
          </div>
        ) : file ? (
          <div className="cal-invite">
            <Icon name="file" size={16} />
            <div className="grow">{tn(file.count, 'calendar.count-event-from')} <b>{file.name}</b>, {t('calendar.shown-beside-not')}</div>
            <Button primary icon="import" label={t('calendar.add-calendar')} onClick={() => importFile(file.path)} />
          </div>
        ) : null}
        <div className="cal-toolbar">
          <Button icon="chevronLeft" title={t('common.back')} onClick={() => go(-1)} />
          <Button icon="chevronRight" title={t('common.forward')} onClick={() => go(1)} />
          <h2 className="cal-title">{title}</h2>
          <Spacer />
          <div className="cal-views">
            {['day', 'week', 'month', 'agenda'].map((v) => <button type="button" key={v} className={`cal-view${view === v ? ' on' : ''}`} aria-pressed={view === v} onClick={() => setView(v)}>{VIEW_NAMES[v]}</button>)}
          </div>
        </div>
        <div className="cal-body">{body}</div>
      </Content>
      {editor}
      {detail}
      {offerBox}
    </AppFrame>
  );
}

/** The small month beside the calendars: a day picked opens it; its arrows move the main view a month too. */
function MiniMonth({ cursor, today, onPick, onShift }) {
  const [shown, setShown] = useState(() => new Date(cursor.getFullYear(), cursor.getMonth(), 1));
  useEffect(() => setShown(new Date(cursor.getFullYear(), cursor.getMonth(), 1)), [cursor]);
  // The month on show moves with the main view; a view already on another month goes by the one on show.
  const shift = (n) => {
    const away = (shown.getFullYear() - cursor.getFullYear()) * 12 + shown.getMonth() - cursor.getMonth();
    onShift(away + n);
  };
  const from = startOfWeek(shown);
  const cells = Array.from({ length: 42 }, (_, i) => addDays(from, i));
  return (
    <div className="cal-mini">
      <div className="cal-mini-head">
        <button type="button" className="cal-mini-prev" aria-label={t('common.previous-month')} data-tip={t('common.previous-month')} onClick={() => shift(-1)}>‹</button>
        <span>{MONTHS_SHORT[shown.getMonth()]} {shown.getFullYear()}</span>
        <button type="button" className="cal-mini-next" aria-label={t('common.next-month')} data-tip={t('common.next-month')} onClick={() => shift(1)}>›</button>
      </div>
      <div className="cal-mini-grid">
        {DAY_LETTERS.map((d, i) => <span key={i} className="h" aria-hidden="true">{d}</span>)}
        {/* Each day named in full to a screen reader, today and the chosen day said so. */}
        {cells.map((d) => (
          <button type="button" key={isoDate(d)} className={`${d.getMonth() !== shown.getMonth() ? 'other' : ''}${sameDay(d, today) ? ' today' : ''}${sameDay(d, cursor) ? ' on' : ''}`}
            aria-label={d.toLocaleDateString(language(), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })}
            aria-current={sameDay(d, today) ? 'date' : undefined} aria-pressed={sameDay(d, cursor)} onClick={() => onPick(d)}>{d.getDate()}</button>
        ))}
      </div>
    </div>
  );
}

const CSS = `
.cal-side { display: flex; flex-direction: column; gap: 12px; padding: 10px; }
.cal-mini { font-size: 12px; }
.cal-mini-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 4px; font-weight: 600; }
.cal-mini-head button { border: 0; background: none; font: inherit; color: var(--ink-2); cursor: pointer; padding: 2px 6px; min-width: 24px; min-height: 24px; border-radius: 4px; }
.cal-mini-head button:hover { background: var(--hover); }
.cal-mini-grid { display: grid; grid-template-columns: repeat(7, 1fr); gap: 1px; }
.cal-mini-grid .h { text-align: center; color: var(--ink-3); font-size: 10px; padding: 2px 0; }
.cal-mini-grid button { border: 0; background: none; font: inherit; font-size: 11px; padding: 3px 0; min-height: 24px; border-radius: 4px; color: var(--ink); cursor: pointer; }
.cal-mini-grid button.other { color: var(--ink-3); }
.cal-mini-grid button.today { font-weight: 700; color: var(--accent-text); }
.cal-mini-grid button.on { background: var(--selected); }
.cal-mini-grid button:hover { background: var(--hover); }
.cal-cals-head { font-size: 11px; font-weight: 600; color: var(--ink-3); letter-spacing: .04em; text-transform: uppercase; margin: 6px 0 4px; }
.cal-cal { display: flex; align-items: center; gap: 8px; padding: 4px 2px; font-size: 13px; cursor: pointer; }
.cal-cal .dot { width: 10px; height: 10px; border-radius: 50%; flex: none; }
.cal-cal .n { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cal-cal .k { color: var(--ink-3); font-size: 11px; }
.cal-invite { display: flex; align-items: center; gap: 10px; margin: 10px 14px 0; padding: 10px 12px; border-radius: var(--r-2); background: var(--sunken); font-size: 13px; }
.cal-invite .grow { flex: 1; }
.cal-toolbar { display: flex; align-items: center; gap: 6px; padding: 10px 14px 6px; }
.cal-title { margin: 0 0 0 6px; font-size: 18px; font-weight: 600; }
.cal-views { display: flex; border: 1px solid var(--line); border-radius: var(--r-2); overflow: hidden; }
.cal-view { border: 0; background: none; padding: 5px 12px; font: inherit; font-size: 12.5px; color: var(--ink-2); cursor: pointer; }
.cal-view.on { background: var(--selected); color: var(--ink); font-weight: 600; }
.cal-body { flex: 1; min-height: 0; overflow: auto; padding: 0 14px 14px; display: flex; flex-direction: column; }
.cal-month { display: flex; flex-direction: column; flex: 1; min-height: 0; position: relative; }
.cal-month-head { display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); font-size: 11px; font-weight: 600; color: var(--ink-3); padding: 4px 0; }
.cal-month-head div { padding-left: 6px; }
.cal-month-grid { position: relative; display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); grid-template-rows: repeat(6, minmax(0, 1fr)); flex: 1; min-height: 0; border-top: 1px solid var(--line); border-left: 1px solid var(--line); }
/* What a day's lines measure, out of sight: the month counts the events that fit from it. */
.cal-month-probe { position: absolute; top: 0; left: 0; width: 120px; visibility: hidden; pointer-events: none; display: flex; flex-direction: column; }
.cal-day { min-width: 0; border-right: 1px solid var(--line); border-bottom: 1px solid var(--line); padding: 2px 4px 1px; min-height: 0; overflow: hidden; display: flex; flex-direction: column; gap: 2px; cursor: cell; }
.cal-day.other { background: var(--sunken); color: var(--ink-3); }
.cal-day.today .cal-day-n { background: var(--accent-fill); color: white; }
.cal-day-n, .cal-probe-n { align-self: flex-end; font-size: 12px; line-height: 14px; font-weight: 600; padding: 1px 6px; border-radius: 10px; }
.cal-day-top, .cal-probe-top { flex: none; display: flex; align-items: center; justify-content: space-between; gap: 4px; }
.cal-day-h, .cal-probe-h, .cal-col-head .dh { font-size: 10.5px; color: var(--ink-3); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.cal-col-head .dh { margin-inline-start: 6px; }
.cal-chip, .cal-probe-chip { flex: none; display: flex; align-items: center; gap: 4px; border: 0; border-left: 3px solid var(--c); border-radius: 3px; background: color-mix(in srgb, var(--c) 14%, var(--surface)); color: var(--ink); font: inherit; font-size: 11.5px; line-height: 14px; padding: 1px 5px; text-align: left; cursor: pointer; overflow: hidden; white-space: nowrap; }
.cal-chip.allday { background: var(--c); color: white; border-left-color: var(--c); }
.cal-chip .t { color: var(--ink-3); flex: none; }
.cal-chip.allday .t { color: white; }
.cal-chip .s { overflow: hidden; text-overflow: ellipsis; }
/* An event over several days: its pieces reach the cell's edges and join as one bar; only the first piece in a week has words. */
.cal-chip.span.from-before { margin-left: -4px; border-left-width: 0; border-top-left-radius: 0; border-bottom-left-radius: 0; padding-left: 9px; }
.cal-chip.span.to-after { margin-right: -4px; border-top-right-radius: 0; border-bottom-right-radius: 0; }
.cal-chip.span.quiet .s, .cal-chip.span.quiet .t { visibility: hidden; }
.cal-chip-gap { flex: none; height: 16px; }
/* At the foot of the day, under the events it did not have room for. */
.cal-more, .cal-probe-more { flex: none; margin-top: auto; align-self: flex-start; border: 0; border-radius: 3px; background: none; font: inherit; font-size: 11px; line-height: 14px; font-weight: 600; color: var(--accent-text); text-align: left; padding: 0 5px; cursor: pointer; }
.cal-more:hover { background: var(--hover); }
.cal-peek { outline: none; position: absolute; z-index: 5; display: flex; flex-direction: column; max-height: 100%; box-sizing: border-box; background: var(--surface); border: 1px solid var(--line); border-radius: 10px; box-shadow: var(--shadow-3); padding: 8px 8px 10px; animation: rw-pop 120ms var(--ease); }
.cal-peek-top { display: flex; align-items: center; gap: 6px; margin-bottom: 6px; }
.cal-peek-head { flex: 1; min-width: 0; display: flex; align-items: center; gap: 8px; border: 0; background: none; font: inherit; color: var(--ink); text-align: left; padding: 2px 6px; border-radius: 6px; cursor: pointer; }
.cal-peek-head:hover { background: var(--hover); }
.cal-peek-head:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
.cal-peek-head .dd { font-size: 24px; font-weight: 700; line-height: 1; }
.cal-peek-head .dw { display: flex; flex-direction: column; min-width: 0; line-height: 1.2; }
.cal-peek-head .dn { font-size: 12.5px; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cal-peek-head .dm { font-size: 11px; color: var(--ink-3); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cal-peek.today .cal-peek-head .dd { color: var(--accent-text); }
.cal-peek-x { flex: none; display: grid; place-items: center; width: 26px; height: 26px; border: 0; border-radius: 6px; background: none; color: var(--ink-2); cursor: pointer; }
.cal-peek-x:hover { background: var(--hover); color: var(--ink); }
.cal-peek-list { display: flex; flex-direction: column; gap: 3px; overflow-y: auto; min-height: 0; }
.cal-peek-list .cal-chip { padding: 4px 6px; font-size: 12px; line-height: 16px; }
.cal-time { display: flex; flex-direction: column; flex: 1; min-height: 0; }
.cal-time-head, .cal-allday, .cal-hours { display: grid; grid-template-columns: 56px repeat(auto-fit, minmax(0, 1fr)); }
/* The hours scroll and the rows over them do not: each keeps room for the scroll bar, so the days line up from the headings down. */
.cal-time-head, .cal-allday { overflow: hidden; scrollbar-gutter: stable; }
.cal-hours { scrollbar-gutter: stable; }
.cal-gutter { font-size: 10.5px; color: var(--ink-3); text-align: right; padding-right: 6px; }
/* A second zone's hours: their own column before this computer's, each headed by its place. */
.cal-time.two .cal-time-head, .cal-time.two .cal-allday, .cal-time.two .cal-hours { grid-template-columns: 56px 56px repeat(auto-fit, minmax(0, 1fr)); }
.cal-zone-name { align-self: end; padding-bottom: 4px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cal-offer-text { margin: 0; font-size: 13px; }
/* The people from Contacts the address being typed matches, under the Invite line. */
.cal-suggest { display: flex; flex-direction: column; margin-top: 4px; border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface); overflow: hidden; }
.cal-suggest-item { display: flex; gap: 8px; align-items: baseline; padding: 5px 8px; border: 0; background: none; color: var(--ink); font: inherit; font-size: 12.5px; text-align: start; cursor: pointer; }
.cal-suggest-item:hover, .cal-suggest-item:focus-visible { background: var(--hover); }
.cal-suggest-item span { color: var(--ink-3); }
/* Add a room: each room for the time chosen, free ones first. */
.cal-room-bar { margin-top: 4px; display: flex; gap: 6px; flex-wrap: wrap; }
.cal-avail { display: flex; flex-direction: column; gap: 2px; margin-top: 4px; }
.cal-avail-row { display: flex; align-items: center; gap: 8px; font-size: 12.5px; padding: 2px 6px; }
.cal-avail-who { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.cal-rooms { display: flex; flex-direction: column; gap: 2px; margin-top: 4px; max-height: 220px; overflow-y: auto; border: 1px solid var(--line); border-radius: var(--r-2); padding: 4px; }
.cal-rooms-none { padding: 6px 8px; font-size: 12.5px; color: var(--ink-3); }
.cal-room { display: flex; align-items: center; gap: 8px; padding: 4px 6px; border-radius: var(--r-1, 4px); }
.cal-room:hover { background: var(--hover); }
.cal-room-text { flex: 1; min-width: 0; display: flex; flex-direction: column; font-size: 12.5px; }
.cal-room-text span { color: var(--ink-3); }
.cal-room-state { font-size: 12px; padding: 1px 8px; border-radius: 10px; background: var(--sunken); color: var(--ink-2); white-space: nowrap; }
.cal-room-state.free { color: #1a7f5a; }
.cal-room-state.busy { color: var(--bad, #b3261e); }
.cal-col-head { padding: 4px 6px; font-size: 12px; color: var(--ink-2); border-bottom: 1px solid var(--line); }
.cal-col-head.today .dd { background: var(--accent-fill); color: white; border-radius: 10px; padding: 0 6px; }
.cal-col-head .dd { font-weight: 700; }
.cal-allday { min-height: 28px; border-bottom: 1px solid var(--line); }
.cal-allday .cal-gutter { padding-top: 6px; }
.cal-allday-cell { display: flex; flex-direction: column; gap: 2px; padding: 3px; border-left: 1px solid var(--line); cursor: cell; min-width: 0; overflow: hidden; }
.cal-allday-cell .cal-chip { max-width: 100%; }
.cal-hours { flex: 1; overflow: auto; position: relative; }
.cal-hour { transform: translateY(-7px); }
.cal-col { position: relative; border-left: 1px solid var(--line); cursor: cell; }
.cal-col.today { background: color-mix(in srgb, var(--accent) 4%, transparent); }
.cal-line { position: absolute; left: 0; right: 0; border-top: 1px solid var(--line); }
.cal-now { position: absolute; left: 0; right: 0; border-top: 2px solid var(--bad); z-index: 2; }
.cal-block { position: absolute; box-sizing: border-box; display: flex; flex-direction: column; gap: 1px; border: 0; border-left: 3px solid var(--c); border-radius: 4px; background: color-mix(in srgb, var(--c) 18%, var(--surface)); color: var(--ink); font: inherit; font-size: 11.5px; padding: 3px 6px; text-align: left; overflow: hidden; cursor: pointer; z-index: 1; }
.cal-block .s { flex: none; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
/* A short event (half an hour): its title and its time on one line, the title first. */
.cal-block.short { flex-direction: row; align-items: baseline; gap: 6px; padding-top: 2px; padding-bottom: 0; }
.cal-block.short .s { flex: none; max-width: 100%; }
/* Narrow (two at once), the time gives way before the title. */
.cal-block.short .t { flex: 1 1 0; min-width: 0; overflow: hidden; white-space: nowrap; }
.cal-block .t { color: var(--ink-3); font-size: 10.5px; }
.cal-agenda { display: flex; flex-direction: column; gap: 6px; padding-top: 6px; }
.cal-agenda-day { display: grid; grid-template-columns: 64px 1fr; gap: 12px; padding: 8px 0; border-top: 1px solid var(--line); }
.cal-agenda-date { display: flex; flex-direction: column; align-items: center; line-height: 1.1; }
.cal-agenda-date .dn { font-size: 11px; color: var(--ink-3); }
.cal-agenda-date .dd { font-size: 22px; font-weight: 700; }
.cal-agenda-date .dm { font-size: 11px; color: var(--ink-3); }
.cal-agenda-day.today .cal-agenda-date .dd { color: var(--accent-text); }
.cal-agenda-list { display: flex; flex-direction: column; gap: 4px; }
.cal-agenda-item { display: grid; grid-template-columns: 110px 1fr auto; gap: 10px; align-items: baseline; border: 0; border-left: 3px solid var(--c); border-radius: 4px; background: var(--sunken); font: inherit; font-size: 13px; padding: 6px 10px; text-align: left; color: var(--ink); cursor: pointer; }
.cal-agenda-item .t { color: var(--ink-3); font-size: 12px; }
.cal-agenda-item .s { font-weight: 500; }
.cal-agenda-item .l { color: var(--ink-3); font-size: 12px; }
.cal-form { display: flex; flex-direction: column; gap: 10px; padding: 2px 0 8px; }
.cal-title.rw-input, .cal-form .cal-title { font-size: 18px; font-weight: 600; }
.cal-check { display: flex; align-items: center; gap: 6px; font-size: 13px; }
.cal-when { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
.cal-dt { display: grid; grid-template-columns: 1fr 96px; gap: 6px; }
.cal-notes { width: 100%; resize: vertical; font: inherit; }
.cal-detail { display: flex; flex-direction: column; gap: 8px; font-size: 13px; padding: 2px 0 6px; border-left: 4px solid var(--c); padding-left: 12px; }
.cal-detail-when, .cal-detail-line { display: flex; align-items: center; gap: 8px; color: var(--ink-2); }
.cal-detail-notes { margin: 4px 0; white-space: pre-line; }
.cal-meet { display: grid; gap: 6px; font-size: 13px; }
.cal-meet-add { display: flex; align-items: center; gap: 8px; cursor: pointer; }
.cal-meet-hint { color: var(--ink-3); font-size: 12px; line-height: 1.45; }
.cal-meet-problem { display: grid; gap: 6px; padding: 8px 10px; border-radius: 6px; border: 1px solid #c0392b; background: rgba(192,57,43,0.08); font-size: 12.5px; line-height: 1.45; }
.cal-meet-problem-actions { display: flex; flex-wrap: wrap; gap: 6px; }
.cal-meet-warn { display: block; margin-top: 6px; padding: 4px 8px; border-radius: 6px; border: 1px solid #d9822b; background: rgba(217,130,43,0.12); font-size: 12.5px; line-height: 1.45; }
.cal-meet-live { padding: 4px 8px; border-radius: 6px; border: 1px solid #d9822b; background: rgba(217,130,43,0.12); font-size: 12.5px; line-height: 1.45; }
.cal-detail-meet { display: grid; justify-items: start; gap: 6px; margin: 2px 0; }
.cal-detail-cal { display: flex; align-items: center; gap: 6px; color: var(--ink-3); font-size: 12px; }
.cal-detail-cal .dot { width: 8px; height: 8px; border-radius: 50%; background: var(--c); }
`;
