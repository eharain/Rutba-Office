// A title's lines read again by themselves while live (S83, the owner, 24 Dec
// 2026: "if we can have some automatic voice going in the middle of broadcast
// would be very handy"). Off until a title is given its minutes. The minutes
// count from the end of that title's last reading, whoever started it, or
// from when the broadcast went out.
//
// It never cuts anything off: while a line is being read or typed words are
// being said, it waits, and then leaves a moment's quiet. A voice nobody
// would hear, with Sound not on, waits for the Sound. A reading a person
// starts always wins, as `start` stops whatever was being read. End broadcast
// ends the count and stops a reading this began, never one a person began.
//
// While a reading of this kind goes on the microphones are lowered a little
// (media.lowerMics), so the voice is heard over the room. Readings a person
// starts are as they were: that person can stop talking.

import React, { useEffect, useRef } from 'react';
import { Select, t } from '@rutba/office-ui';
import { linesOf } from '@rutba/studio/spoken';

/** The minutes offered. A saved setup may hold any other from 1 to 240 (normaliseSpoken). */
export const AGAIN_MINUTES = [2, 3, 5, 10, 15, 20, 30, 60];
/** The quiet left after anything that was read, before one of these begins, in milliseconds. */
export const QUIET_MS = 3000;
const LOOK_MS = 1000;

/** The minutes a title is read again after, or 0. */
export const againOf = (item) => (item?.kind === 'title' && linesOf(item.lines).length ? item.spoken?.again || 0 : 0);

/** When each title is next read, and the reading of it. No React and no timer in it, so the rules are tested in Node. */
export class ReadAgain {
  /**
   * @param {object} o
   * @param {(id: string) => Promise<boolean>} o.start  read a title's lines (useSpokenRun)
   * @param {() => void} o.stop  stop what is being read
   * @param {(on: boolean) => void} [o.lower]  the microphones lowered, or put back
   * @param {(err: Error) => void} [o.failed]  a reading could not be made: told once in a broadcast
   */
  constructor({ start, stop, lower = () => {}, failed = () => {} }) {
    Object.assign(this, { start, stop, lower, failed });
    this.last = new Map();
    this.quiet = -Infinity;
    this.mine = null;
    this.told = false;
  }

  /**
   * One look, about once a second while on air.
   * @param {{ now: number, items: object[], reading: string|null, sound: string }} o  `reading`: what is being read, by anyone
   * @returns {string|null} the title whose reading began
   */
  look({ now, items, reading, sound }) {
    const due = items.filter((it) => againOf(it) > 0);
    for (const id of this.last.keys()) if (!due.some((it) => it.id === id)) this.last.delete(id);
    for (const it of due) if (!this.last.has(it.id)) this.last.set(it.id, now);
    const busy = this.mine || reading;
    if (busy) {
      if (this.last.has(busy)) this.last.set(busy, now);
      this.quiet = now;
      return null;
    }
    if (now - this.quiet < QUIET_MS) return null;
    const over = (it) => now - this.last.get(it.id) - againOf(it) * 60000;
    const next = due.filter((it) => over(it) >= 0 && (it.spoken?.play === false || sound === 'on')).sort((a, b) => over(b) - over(a))[0];
    if (!next) return null;
    this.last.set(next.id, now);
    this.read(next.id);
    return next.id;
  }

  async read(id) {
    const run = {};
    this.run = run;
    this.mine = id;
    this.lower(true);
    try {
      await this.start(id);
    } catch (err) {
      if (!this.told && this.run === run) { this.told = true; this.failed(err); }
    }
    // Ended meanwhile, and perhaps begun again: that broadcast's reading is not this one's to close.
    if (this.run !== run) return;
    this.run = null;
    this.mine = null;
    this.lower(false);
  }

  /** The broadcast ended: nothing is counted on, and a reading this began stops. */
  end() {
    const reading = this.mine;
    this.run = null;
    this.mine = null;
    this.last.clear();
    this.quiet = -Infinity;
    this.told = false;
    if (!reading) return;
    this.lower(false);
    this.stop();
  }
}

/** The titles read again by themselves, for as long as `live` says the broadcast is out. */
export function useReadAgain({ live, stack, spoken, media, toast }) {
  const now = useRef(null);
  now.current = { stack, spoken, toast };
  useEffect(() => {
    if (!live) return undefined;
    const again = new ReadAgain({
      start: (id) => now.current.spoken.start(id),
      stop: () => now.current.spoken.stop(),
      lower: (on) => media.lowerMics(on),
      failed: (err) => now.current.toast?.(t('common.lines-could-not', { reason: err?.message || String(err) }), { tone: 'bad', ms: 8000 }),
    });
    const look = () => again.look({ now: performance.now(), items: now.current.stack.items, reading: now.current.spoken.state.itemId, sound: media.mode ?? 'on' });
    look();
    const tick = setInterval(look, LOOK_MS);
    return () => { clearInterval(tick); again.end(); };
  }, [live, media]);
}

/** What a title is set to, in a few words, or '' when it is not read again. */
export const againText = (item) => (againOf(item) ? t('studio.read-again.every-n-minutes', { n: againOf(item) }) : '');

/** The choice, in a title's Properties. */
export function ReadAgainChoice({ Row, value = 0, onChange }) {
  const minutes = value && !AGAIN_MINUTES.includes(value) ? [...AGAIN_MINUTES, value].sort((a, b) => a - b) : AGAIN_MINUTES;
  return (
    <>
      <Row label={t('studio.read-again.while-live')}>
        <Select className="rw-select st-read-again" value={String(value || 0)} onChange={(e) => onChange(Number(e.target.value) || undefined)}>
          <option value="0">{t('common.off')}</option>
          {minutes.map((n) => <option key={n} value={String(n)}>{t('studio.read-again.every-n-minutes', { n })}</option>)}
        </Select>
      </Row>
      {value ? <p className="st-col-note">{t('studio.read-again.waits-and-lowers')}</p> : null}
    </>
  );
}
