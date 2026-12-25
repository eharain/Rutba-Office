// What a call does when the line is poor: rules only. They are handed plain
// figures and the time, and answer with what to send and what to say, so a
// check can drive them and any caller can use them: a call between two
// (apps/talk/call.js), a small meeting (mesh.js), and either in a browser.
//
// Sound comes first. WebRTC already makes the picture smaller as a line gets
// poorer, but it never stops it: some 30 kb/s of picture goes on being sent
// down a line that cannot carry the voice beside it, and a third of the words
// can be lost for as long as that lasts. So here the picture stops when a
// narrow line begins to lose, and is tried again once the voice has been
// getting through for a while. A narrow line that loses nothing keeps its
// small picture. Nothing is held back to be sent late, as a broadcast may do:
// in a conversation a late word is worse than a lost one.

/** A line narrower than this (kb/s to one person) shows a small, unclear picture: poor, and said so. By itself no reason to stop the picture: in a meeting of four, pictures of 35 kb/s got through beside the voice with nothing lost. */
export const BOTH = 130;
/** The share of packets lost from which a line is poor: words begin to go missing. */
export const LOST = 0.05;
/** The share lost on a narrow line from which the picture is what is in the way; under BOTH, the first words lost are enough. */
export const CROWDED = 0.08;
/** A line this narrow (kb/s) and losing that much is crowded; a wider one loses for some other reason, and stopping the picture would not help it. */
export const NARROW = 300;

/** How long a bad line has to stay bad before the picture stops. */
const STOP_AFTER = 3000;
/** How long a good one has to stay good before the picture is tried again; doubled each time that was too soon. */
const TRY_AFTER = 12000;
const TRY_MOST = 120000;
/** A picture stopped again this soon after coming back was tried too soon. */
const TOO_SOON = 30000;
/** While it is only being tried, this long, the first loss on a narrow line ends it: a good line shows its room within two seconds. */
const TRYING = 6000;
/** How long the line has to have been good before a person is no longer told it is poor. */
const CLEAR_AFTER = 6000;
/** A report on what the other side received is worth something for this long: a voice alone is reported on every five seconds or so. */
export const REPORT_LASTS = 7000;

/**
 * The figures the rules want, out of what a connection tells about itself.
 * @param {Iterable<object>} stats the values of a WebRTC stats report
 * @param {object|null} was what this answered the last time
 * @returns {{ room: number|null, lost: number, heard: number, got: number, missed: number }}
 *   room: kb/s this side can send; lost: the share of what it sends that does not arrive;
 *   heard: the share of the other side's voice that does not arrive here; got, missed: its packets so far
 */
export function readLine(stats, was = null) {
  let room = null;
  let lost = 0;
  let got = 0;
  let missed = 0;
  for (const s of stats) {
    if (s.type === 'candidate-pair' && s.nominated && Number.isFinite(s.availableOutgoingBitrate)) room = Math.round(s.availableOutgoingBitrate / 1000);
    else if (s.type === 'remote-inbound-rtp' && Number.isFinite(s.fractionLost)) {
      const age = Number.isFinite(s.age) ? s.age : 0;
      if (age <= REPORT_LASTS) lost = Math.max(lost, s.fractionLost);
    } else if (s.type === 'inbound-rtp' && s.kind === 'audio') { got += s.packetsReceived || 0; missed += Math.max(0, s.packetsLost || 0); }
  }
  const more = was ? Math.max(0, got - was.got) : 0;
  const gone = was ? Math.max(0, missed - was.missed) : 0;
  return { room, lost, heard: more + gone > 0 ? gone / (more + gone) : 0, got, missed };
}

/** Whether a line is to be called poor: bad for a while before it is said, good for a while before it is taken back. */
export const poorly = () => new Steady(STOP_AFTER, CLEAR_AFTER);

/** Something that has to stay true a while before it counts, and false a while before it stops counting. */
export class Steady {
  constructor(on, off) { this.on = on; this.off = off; this.value = false; this.since = null; }
  next(now, at) {
    if (now === this.value) { this.since = null; return this.value; }
    if (this.since === null) this.since = at;
    if (at - this.since >= (now ? this.on : this.off)) { this.value = now; this.since = null; }
    return this.value;
  }
}

/** Whether the picture goes to one person, from what the line to them carries. */
export class PictureRule {
  constructor() {
    this.sending = true;
    this.badSince = null;
    this.goodSince = null;
    this.wait = TRY_AFTER;
    this.backAt = null;
  }

  /** The figures of this moment (readLine): true while the picture is to be sent. */
  next({ room, lost }, at) {
    if (this.sending) {
      const trying = this.backAt !== null && at - this.backAt < TRYING;
      const bad = room !== null && room < NARROW && lost >= (room < BOTH ? LOST : CROWDED);
      if (!bad) { this.badSince = null; return true; }
      if (this.badSince === null) this.badSince = at;
      if (at - this.badSince < STOP_AFTER && !(trying && room < NARROW && lost >= LOST)) return true;
      this.wait = this.backAt !== null && at - this.backAt < TOO_SOON ? Math.min(TRY_MOST, this.wait * 2) : TRY_AFTER;
      this.sending = false;
      this.goodSince = null;
      return false;
    }
    // With no picture going the line's room is not known, only whether the voice arrives.
    if (lost >= LOST) { this.goodSince = null; return false; }
    if (this.goodSince === null) this.goodSince = at;
    if (at - this.goodSince < this.wait) return false;
    this.sending = true;
    this.badSince = null;
    this.backAt = at;
    return true;
  }
}

/**
 * A connection that was up and has gone quiet: when to ask for it to be
 * joined again, and when to stop asking. A short gap closes by itself, so
 * the first moments are waited out, unless the connection says it has failed.
 */
export class Rejoin {
  /**
   * @param {number} at when the connection was lost
   * @param {{ wait?: number, every?: number, most?: number }} [o] how long before the first ask, between asks, and in all
   */
  constructor(at, { wait = 2000, every = 12000, most = 45000 } = {}) {
    Object.assign(this, { at, wait, every, most });
    this.askedAt = null;
  }

  /**
   * 'wait' (it may come back by itself), 'ask' (now), 'asked' (an answer is waited for, or there is nobody to ask yet) or 'over'.
   * @param {number} at
   * @param {{ failed?: boolean, able?: boolean }} [o] the connection has given up; the other side can be asked now
   */
  next(at, { failed = false, able = true } = {}) {
    if (at - this.at >= this.most) return 'over';
    if (this.askedAt === null && !failed && at - this.at < this.wait) return 'wait';
    if (!able || (this.askedAt !== null && at - this.askedAt < this.every)) return 'asked';
    this.askedAt = at;
    return 'ask';
  }

  /** The asking went nowhere: tried again in a moment rather than after the full time. */
  unsent(at) { this.askedAt = at - this.every + this.wait; }
}

/**
 * Whose line is poor, for the person looking at the screen. Voices arriving
 * badly from everyone at once, when there is more than one, is this person's
 * own line and not each of theirs.
 * @param {{ id: string, mine: boolean, theirs: boolean }[]} people what is known of the line to each
 * @returns {{ mine: boolean, theirs: Set<string> }}
 */
export function whoseLine(people) {
  const bad = people.filter((p) => p.theirs);
  const all = people.length > 1 && bad.length === people.length;
  const sent = people.filter((p) => p.mine);
  // Sent badly to one of several only: it is the way to that person, theirs as far as anyone here can tell.
  const one = people.length > 1 && sent.length === 1;
  const mine = all || (sent.length > 0 && !one);
  return { mine, theirs: new Set(all ? [] : [...bad, ...(one ? sent : [])].map((p) => p.id)) };
}
