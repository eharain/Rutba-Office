// A small meeting in Talk (Office 2.27): up to four people, each computer
// connected to each other.
//
// Kept plain on purpose (owner, 2026-10-21: "for chats and conference call
// etc build clean simple user interface do not complicate them like Ms
// teams"): one dialog sets a meeting up, one shows it before joining, and the
// meeting itself is the people, one row of buttons, and a side that shows
// either who is here or what was written.
//
// Before coming in, a person chooses their microphone and their camera and
// sees their own picture (the screen review of 2026-11-22); nothing listens
// until they have joined. A microphone or a camera that cannot be used is
// said in words, never left as a button that does nothing. Someone who
// cannot come in (the meeting is full, locked or over) is told so with
// nothing to press but Close. The person who set a meeting up is asked,
// when they hang up, whether they are leaving or ending it for everyone.
//
// A meeting set up to be streamed live says so where it is set up, before
// anyone joins and all the while they are in it (D-2026-11-22-19): that is
// chosen at set-up and there is no switch for it in the meeting.
//
// A meeting for more than four is held on a Talk Server. That too is chosen
// at set-up, with one switch, and the switch is there only when Talk's
// service says this person has a server that can hold a meeting now. In the
// meeting nothing is added but tiles: the same row of buttons, the same side.
// While the person is on the way into the server's room a line says where
// they are, and whatever stops them has a sentence (meet-lines.js).

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Button, Dialog, Icon, Input, Spinner, formatWhen } from '@rutba/office-ui';
import { t, tn } from '../talk-words.js';
import { airEndedText, airMarks, airText, cannotJoin, controlWord, deviceWords, isCarried, liveNotice, liveSwitchText, noticeBy, meetRefusal, meetingName, notCarriedText, notConnectedText, personMarks, plainNotice, recordedNotice, serverChoice, serverLead, serverNotice, serverSeenText, serverStepText, serverSwitchText, studioFor, tilesAcross, unreadableText, whenText, whoCanJoin } from './meet-lines.js';
import { Preview } from '../../meeting/devices.js';
import { copyAndSay } from '../../copy-out.js';

const nameOf = (p) => p?.name || p?.email || t('common.someone');
const initials = (name) => String(name || '?').split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0].toUpperCase()).join('') || '?';
/** A hand, raised: a sign every language reads. */
const HAND = '✋';

/** The notice of a meeting set up to be streamed live; `by` is who streams it (noticeBy). */
export function LiveNotice({ by, className = '' }) {
  return <p className={`tk-live ${className}`} role="note" data-live="yes"><Icon name="globe" size={15} /><span>{liveNotice(by)}</span></p>;
}

/** The same for a meeting set up to be recorded. */
export function RecordedNotice({ by, className = '' }) {
  return <p className={`tk-live ${className}`} role="note" data-recorded="yes"><Icon name="record" size={15} /><span>{recordedNotice(by)}</span></p>;
}

/** The same in a few words, as a mark that is not read past: on a conversation's line, and on the card that asks someone in. */
export function AirChip({ mark }) {
  return <span className="tk-air-chip" data-mark={mark.kind}><Icon name={mark.kind === 'live' ? 'globe' : 'record'} size={12} />{mark.words}</span>;
}

/**
 * While the meeting is on air or being recorded: said to everyone in it, and
 * to each whether they are in the picture. Nothing while it is neither.
 */
export function AirMark({ air }) {
  // Once the recording stops or the stream goes off air, that is said for a while (B14), then the mark goes.
  const was = useRef(null);
  const [ended, setEnded] = useState(null);
  const how = air?.on ? air.how || 'live' : null;
  useEffect(() => {
    if (how) { was.current = how; setEnded(null); return undefined; }
    if (!was.current) return undefined;
    setEnded(was.current);
    was.current = null;
    const timer = setTimeout(() => setEnded(null), 15000);
    return () => clearTimeout(timer);
  }, [how]);
  const words = airText(air);
  if (!words) return ended ? <p className="tk-air ended" role="status" data-air-ended={ended}><span>{airEndedText(ended)}</span></p> : null;
  return <p className={`tk-air${air.you ? ' you' : ''}`} role="status" aria-live="assertive" data-air={air.how} data-you={air.you ? 'yes' : 'no'}><i aria-hidden="true" /><span>{words}</span></p>;
}

/* ── the microphone and the camera, before coming in ──────────────── */

/** A stream shown in a video element, kept in step as tracks come and go. */
function Screen({ stream, muted = false, className }) {
  const ref = useRef(null);
  useEffect(() => {
    if (ref.current && ref.current.srcObject !== stream) ref.current.srcObject = stream || null;
  });
  return <video ref={ref} className={className} autoPlay playsInline muted={muted} />;
}

function OwnPicture({ track }) {
  const stream = useMemo(() => new MediaStream([track]), [track]);
  return <Screen stream={stream} muted className="tk-devices-picture" />;
}

/** What the person chooses before coming in (renderer/meeting/devices.js), held for as long as its dialog is open; the camera is let go if they do not join. */
export function usePreview(rtc = null) {
  const [, tick] = useState(0);
  const ref = useRef(null);
  if (!ref.current) ref.current = new Preview({ rtc, onChange: () => tick((n) => n + 1) });
  useEffect(() => () => ref.current.close(), []);
  return ref.current;
}

/**
 * Before coming in: the microphone and the camera, each a switch, and the
 * person's own picture once the camera is on. The microphone is only chosen
 * here; nothing listens until they have joined.
 */
export function DevicePick({ pick }) {
  return (
    <div className="tk-devices" data-mic={pick.micOn ? 'on' : 'off'} data-camera={pick.camera ? 'on' : 'off'}>
      {pick.camera ? <OwnPicture track={pick.camera} /> : null}
      <div className="tk-devices-switches">
        <label className="tk-device"><input type="checkbox" className="tk-device-mic" checked={pick.micOn} onChange={(e) => pick.setMic(e.target.checked)} /><span>{t('common.microphone')}</span></label>
        <label className="tk-device"><input type="checkbox" className="tk-device-camera" checked={Boolean(pick.camera) || pick.opening} disabled={pick.opening} onChange={(e) => pick.setCamera(e.target.checked)} /><span>{t('common.camera')}</span></label>
      </div>
      <p className="tk-devices-says">{pick.micOn ? t('talk.meeting.microphone-turn-off') : t('talk.meeting.microphone-off-turn')}</p>
      {pick.cameraFault ? <p className="tk-device-fault" role="alert" data-fault="camera">{deviceWords('camera', pick.cameraFault)}</p> : null}
    </div>
  );
}

/* ── setting one up, to start now ─────────────────────────────────── */

/**
 * Meet now: a name, who to ask (in a group conversation, everyone in it is
 * told), the one switch, and the microphone and camera to start with.
 * `group` is { id, title } when it starts there. Someone with a Talk Server
 * that can hold a meeting now has one switch more: held there, for more
 * people. Such a meeting is not streamed live or recorded, so that switch
 * gives way to a line that says so. `servers` is what Talk's service said
 * of this person's servers where the caller has it already, and `startHeld`
 * has that switch on from the start (the checks draw the dialog both ways).
 */
export function MeetSetup({ shell, state, group = null, toast, onClose, onStarted, servers = null, startHeld = false }) {
  const [name, setName] = useState(() => meetingName({ group: group?.title || null, me: state.me }));
  const [chosen, setChosen] = useState([]);
  const [live, setLive] = useState(false);
  // Recorded, as an interview in the Recorder is (B14): chosen here too, and like live never after.
  const [taped, setTaped] = useState(false);
  const [held, setHeld] = useState(Boolean(startHeld));
  const [mine, setMine] = useState(servers);
  const [busy, setBusy] = useState(false);
  const pick = usePreview();
  const shown = useRef(true);
  useEffect(() => { shown.current = true; return () => { shown.current = false; }; }, []);
  // What this person can do with Talk Servers. Nothing of it is offered until Talk's service has answered.
  useEffect(() => {
    if (servers || typeof shell.talk.serverMine !== 'function') return undefined;
    let gone = false;
    Promise.resolve(shell.talk.serverMine()).then((r) => { if (!gone) setMine(r); }, () => {});
    return () => { gone = true; };
  }, [shell, servers]);
  const choice = serverChoice(mine);
  const onServer = held && choice.can;
  const most = onServer ? choice.asked : 3;
  const toggle = (id) => setChosen((c) => (c.includes(id) ? c.filter((x) => x !== id) : c.length < most ? [...c, id] : c));
  // No more stay asked than the meeting holds: three in a small one.
  useEffect(() => { setChosen((c) => (c.length > most ? c.slice(0, most) : c)); }, [most]);
  // On a server, it is not streamed live. Whether a server can hold it is the answer of the minute, so it is asked
  // again as the switch is turned on; if none can any more, the switch goes and the meeting is a small one.
  const hold = (on) => {
    setHeld(on);
    if (!on) return;
    setLive(false);
    setTaped(false);
    if (servers || typeof shell.talk.serverMine !== 'function') return;
    Promise.resolve(shell.talk.serverMine()).then((r) => { if (!shown.current) return; setMine(r); if (!serverChoice(r).can) setHeld(false); }, () => {});
  };
  const start = async () => {
    setBusy(true);
    try {
      const r = await shell.talk.meetCreate({ name: name.trim(), live: onServer ? false : live, ...(!onServer && taped ? { recorded: true } : {}), groupId: group?.id || null, invite: group ? [] : chosen, now: true, ...(onServer ? { carried: 'server', most: choice.most } : {}) });
      if (r.error) { toast(meetRefusal(r.error, r), { tone: 'bad', ms: 5000 }); return; }
      // Set up as a small meeting all the same: said, so nobody waits for a fifth person.
      if (onServer && !isCarried(r.meeting)) toast(notCarriedText(), { ms: 8000 });
      const how = pick.take();
      onClose();
      onStarted(r.meeting, how);
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 5000 });
    } finally {
      setBusy(false);
    }
  };
  const ready = name.trim() && (group || chosen.length > 0);
  return (
    <Dialog
      title={t('talk.meet-now')}
      width={460}
      className="tk-meet-setup"
      onClose={onClose}
      actions={<><Button label={t('common.cancel')} onClick={onClose} /><Button primary className="tk-meet-start" label={t('common.start')} disabled={busy || !ready || pick.opening} onClick={start} /></>}
    >
      <p className="tk-lead">{group ? t('talk.meeting.everyone-group-told') : onServer ? serverLead(choice.most) : t('talk.meeting.meeting-holds-four')}</p>
      <label className="tk-field"><span>{t('talk.meeting.name-meeting')}</span><Input className="tk-meet-name" value={name} maxLength={80} onChange={(e) => setName(e.target.value)} /></label>
      {group ? null : state.contacts.length ? (
        <div className="tk-pick-list" role="group" aria-label={t('common.contacts')}>
          {state.contacts.map((c) => (
            <label key={c.id} className="tk-pick" data-pick={c.id}>
              <input type="checkbox" checked={chosen.includes(c.id)} disabled={!chosen.includes(c.id) && chosen.length >= most} onChange={() => toggle(c.id)} />
              <span className="tk-who"><strong>{nameOf(c)}</strong><small>{c.presence && c.presence !== 'offline' ? c.email : t('talk.offline')}</small></span>
            </label>
          ))}
        </div>
      ) : <p className="tk-none">{t('contacts.no-contacts-yet')}</p>}
      {choice.can ? (
        <label className="tk-meet-live-switch tk-meet-server-switch">
          <input type="checkbox" className="tk-meet-server" checked={held} onChange={(e) => hold(e.target.checked)} />
          <span><strong>{t('talk.meeting.hold-talk-server')}</strong><small data-says={held ? 'on' : 'off'}>{serverSwitchText(held, choice.most)}</small></span>
        </label>
      ) : choice.why ? <p className="tk-lead tk-meet-server-why" data-server="no">{[t('talk.meeting.meeting-more-four'), choice.why].join(' ')}</p> : null}
      {onServer ? <p className="tk-lead tk-meet-server-plain" data-carried="yes">{meetRefusal('carried')}</p> : (
        <label className="tk-meet-live-switch">
          <input type="checkbox" className="tk-meet-live" checked={live} onChange={(e) => setLive(e.target.checked)} />
          <span><strong>{t('calendar.meeting-streamed-live')}</strong><small data-says={live ? 'on' : 'off'}>{liveSwitchText(live)}</small></span>
        </label>
      )}
      {onServer ? null : (
        <label className="tk-meet-live-switch tk-meet-recorded-switch">
          <input type="checkbox" className="tk-meet-recorded" checked={taped} onChange={(e) => setTaped(e.target.checked)} />
          <span><strong>{t('talk.meeting.recorded')}</strong><small data-says={taped ? 'on' : 'off'}>{taped ? t('talk.meeting.everyone-asked-told') : t('talk.meeting.choose-now-meeting')}</small></span>
        </label>
      )}
      <DevicePick pick={pick} />
    </Dialog>
  );
}

/* ── before joining ───────────────────────────────────────────────── */

/**
 * A meeting looked at before joining: what it is, who set it up, who is in
 * it, the notice when it will be streamed live or recorded, and the
 * microphone and camera to come in with. `seen` is what the introducer
 * said of it (null while it is asked). Someone who cannot come in is told
 * why, and is shown no microphone or camera.
 */
export function MeetSeen({ online, seen, me = null, pick }) {
  if (!online) return <p className="tk-lead">{t('talk.invite.talk-not-connected')}</p>;
  if (!seen) return <Spinner />;
  if (seen.error) return <p className="tk-lead tk-meet-refused" role="alert" data-refused={seen.error}>{meetRefusal(seen.error, seen)}</p>;
  const m = seen.meeting;
  const no = cannotJoin(m, me?.id);
  const inIt = (m.people || []).map(nameOf);
  return (
    <div className="tk-meet-seen" data-meeting={m.id} data-can={no ? 'no' : 'yes'}>
      {m.live ? <LiveNotice by={noticeBy(m, me?.id)} /> : null}
      {m.recorded ? <RecordedNotice by={noticeBy(m, me?.id)} /> : null}
      <p className="tk-lead">{[t('talk.meeting.set-name', { name: nameOf(m.starter) }), whenText(m.at)].filter(Boolean).join(' · ')}</p>
      <p className="tk-lead">{inIt.length ? t('talk.meeting.now-names', { names: inIt.join(', ') }) : t('talk.meeting.nobody-yet')}</p>
      {isCarried(m) ? <p className="tk-lead tk-meet-held" data-carried="yes">{serverSeenText(m, me?.id)}</p> : null}
      {no ? <p className="tk-lead tk-meet-refused" role="alert" data-refused={no}>{meetRefusal(no, { most: m.most })}</p> : (
        <>
          {!m.live && !m.recorded ? <p className="tk-lead tk-meet-plain" data-plain="yes">{plainNotice()}</p> : null}
          <DevicePick pick={pick} />
        </>
      )}
    </div>
  );
}

/** A meeting looked at before joining. `onSeen` hears what the introducer said of it, so a line that offered it can stop once it is over. */
export function MeetJoin({ shell, link, online, me = null, onClose, onJoin, onSeen = null }) {
  const [seen, setSeen] = useState(null);
  const pick = usePreview();
  useEffect(() => {
    if (!online) return undefined;
    let gone = false;
    setSeen(null);
    shell.talk.meetPeek({ link }).then((r) => { if (!gone) { setSeen(r); onSeen?.(r); } }, () => { if (!gone) setSeen({ error: 'offline' }); });
    return () => { gone = true; };
  }, [shell, link, online]);
  const m = seen?.meeting || null;
  const can = Boolean(m) && online && !cannotJoin(m, me?.id);
  return (
    <Dialog
      title={m ? m.name : t('talk.meeting.join-a-meeting')}
      width={440}
      className="tk-meet-join"
      onClose={onClose}
      actions={can ? (
        <><Button label={t('common.cancel')} onClick={onClose} /><Button primary className="tk-meet-join-go" label={t('common.join')} disabled={pick.opening} onClick={() => { const how = pick.take(); onClose(); onJoin(m, how); }} /></>
      ) : <Button label={t('common.close')} onClick={onClose} />}
    >
      <MeetSeen online={online} seen={seen} me={me} pick={pick} />
    </Dialog>
  );
}

/** Asked into a meeting that is on now: who asks, the mark when it will be streamed live or recorded, and Join. */
export function MeetCard({ asked, onJoin, onDismiss }) {
  const m = asked.meeting;
  const marks = airMarks(m);
  return (
    <div className="tk-ring tk-meet-card" role="alertdialog" aria-label={t('common.meeting')} data-meeting={m.id}>
      <span className="tk-glyph" aria-hidden="true"><Icon name="camera" size={16} /></span>
      <span className="tk-who"><strong>{m.name}</strong><small>{t('talk.meeting.name-started-meeting', { name: nameOf(asked.by) })}</small>{marks.length ? <span className="tk-air-marks">{marks.map((a) => <AirChip key={a.kind} mark={a} />)}</span> : null}</span>
      <Button primary label={t('common.join')} className="tk-meet-card-join" onClick={onJoin} />
      <Button label={t('common.not-now')} className="tk-meet-card-later" onClick={onDismiss} />
    </div>
  );
}

/* ── the meeting ──────────────────────────────────────────────────── */

/**
 * The person who set a meeting up has hung up: leaving it, which lets it go
 * on for the others, or ending it for everyone. Asked each time, so neither
 * happens by accident.
 */
export function LeaveAsk({ onLeave, onEnd, onCancel }) {
  return (
    <Dialog
      title={t('talk.meeting.leave-end-meeting')}
      width={440}
      className="tk-meet-leaving"
      onClose={onCancel}
      actions={<><Button label={t('common.cancel')} onClick={onCancel} /><Button className="tk-meet-end-all" label={t('talk.meeting.end-for-everyone')} onClick={onEnd} /><Button primary className="tk-meet-leave-only" label={t('talk.meeting.leave')} onClick={onLeave} /></>}
    >
      <p className="tk-lead">{t('talk.meeting.set-meeting-leave')}</p>
    </Dialog>
  );
}

/** One of the meeting's round buttons with its word under it. The word is for the eye; the button names itself to a screen reader. */
function Ctl({ word, children }) {
  return <span className="tk-ctl">{children}<small aria-hidden="true">{word}</small></span>;
}

function Tile({ person, local, onAgain = null }) {
  const picture = person.me ? Boolean(local) : (person.camera || person.sharing) && person.stream;
  return (
    <div className={`tk-tile${person.hand ? ' hand' : ''}`} data-person={person.id} data-connected={person.connected ? 'yes' : 'no'}>
      {person.me
        ? (local ? <Screen stream={local} muted className={`tk-tile-video${person.sharing ? '' : ' mirror'}`} /> : null)
        : person.stream ? <Screen stream={person.stream} className={picture ? 'tk-tile-video' : 'tk-hidden'} /> : null}
      {picture ? null : <span className="tk-tile-face" aria-hidden="true">{initials(person.name)}</span>}
      <span className="tk-tile-name">
        {person.muted ? <Icon name="micOff" size={13} /> : null}
        {person.hand ? <span aria-hidden="true">{HAND}</span> : null}
        <span>{person.me ? t('common.you') : nameOf(person)}</span>
        {!person.me && !person.connected && !person.failed ? <small>{person.line === 'again' ? t('talk.meeting.joining-again') : t('talk.meeting.connecting')}</small> : null}
        {!person.me && person.connected && person.line === 'poor' ? <small data-line="poor">{t('talk.meeting.poor-connection')}</small> : null}
      </span>
      {/* Someone who could not be reached: who, the likely reason, and a way to try again. */}
      {!person.me && person.failed ? (
        <span className="tk-tile-fault" role="status" data-failed="yes">
          <span>{notConnectedText(nameOf(person))}</span>
          <Button label={t('voices-dialog.try-again')} className="tk-tile-again" onClick={() => onAgain?.(person)} />
        </span>
      ) : null}
    </div>
  );
}

/**
 * The meeting: the people, one row of buttons, and a side for who is here
 * or what was written. `onShare` shares a screen the way a call does.
 * `onStudio`, for the person who set up a meeting to be streamed or recorded,
 * takes it to Live Broadcast or the Recorder, where they put it on air.
 */
export function MeetingView({ shell, room, toast, asked, onShare, onStudio = null }) {
  const [side, setSide] = useState(null);
  const [text, setText] = useState('');
  const [leaving, setLeaving] = useState(false);
  const end = useRef(null);
  const mesh = room.mesh;
  const meeting = room.meeting;
  const by = noticeBy(meeting, room.me?.id);
  const people = room.people();
  const me = people[0];
  const local = useMemo(() => new MediaStream(), []);
  const shown = mesh?.screen || mesh?.camera || null;
  for (const tr of local.getTracks()) if (tr !== shown) local.removeTrack(tr);
  if (shown && !local.getTracks().includes(shown)) local.addTrack(shown);

  useEffect(() => { if (side === 'messages') { room.seen(); end.current?.scrollIntoView({ block: 'end' }); } }, [side, room, room.says.length]);

  // Still coming in: said in words, with a way out.
  if (!mesh || !meeting || !me) {
    return (
      <div className="tk-callview tk-meeting" data-state={room.state}>
        <div className="tk-stage">
          <div className="tk-joining" role="status">
            <Spinner />
            <strong>{room.wanted ? t('talk.meeting.joining-name', { name: room.wanted }) : t('talk.meeting.joining')}</strong>
            <Button label={t('common.cancel')} className="tk-join-cancel" onClick={() => room.leave()} />
          </div>
        </div>
      </div>
    );
  }

  const refuse = (r) => { if (r?.error) toast(meetRefusal(r.error, r), { tone: 'bad', ms: 5000 }); };
  const say = () => {
    const words = text.trim();
    if (!words) return;
    setText('');
    room.say(words);
  };
  const copy = async () => {
    // Said with the link, so nobody sends it to someone it will turn away.
    const said = [t('talk.meeting.link-copied'), whoCanJoin(meeting, room.mine ? meeting.starter?.id : null)].join(' ');
    await copyAndSay(toast, () => shell.clipboard.writeText({ text: meeting.link }), said, { tone: 'good', ms: 6000 });
  };
  const takeOut = async (p) => {
    if (!(await asked(t('talk.meeting.take-name-out', { name: nameOf(p) }), t('talk.meeting.cannot-join-meeting'), t('talk.groups.take-out')))) return;
    refuse(await room.remove(p.id));
  };
  const endAll = async () => {
    if (!(await asked(t('talk.meeting.end-the-meeting-for-everyone'), t('talk.meeting.everyone-taken-out'), t('talk.meeting.end-meeting')))) return;
    refuse(await room.end());
  };
  const across = tilesAcross(people.length);
  const micTitle = !mesh.mic ? t('talk.meeting.try-microphone-again') : me.muted ? t('common.unmute') : t('common.mute');
  const cameraTitle = mesh.camera ? t('talk.turn-camera-off') : t('talk.turn-camera');
  const screenTitle = mesh.screen ? t('talk.stop-sharing') : t('talk.share-screen');
  const studio = room.mine && onStudio ? studioFor(meeting) : null;
  const air = room.air || { on: false };
  // A meeting held on a Talk Server: how far this person is into its room; null in any other meeting.
  const step = room.server;

  return (
    <div className="tk-callview tk-meeting" data-state={room.state} data-meeting={meeting.id} data-live={meeting.live ? 'yes' : 'no'} data-recorded={meeting.recorded ? 'yes' : 'no'}>
      <header className="tk-meet-head">
        <strong>{meeting.name}</strong>
        <span>{tn(people.length, 'talk.count-person')}</span>
        {meeting.locked ? <span className="tk-meet-locked"><Icon name="lock" size={13} />{t('talk.meeting.meeting-locked')}</span> : null}
        {studio ? <Button icon={studio === 'broadcast' ? 'broadcast' : 'record'} label={studio === 'broadcast' ? t('talk.meeting.open-live-broadcast') : t('talk.meeting.open-recorder')} title={studio === 'broadcast' ? t('talk.meeting.people-become-guests') : t('talk.meeting.people-become-guests-recording')} className="tk-meet-studio" onClick={() => onStudio(room, studio)} /> : null}
      </header>
      <AirMark air={air} />
      {/* A meeting set up for both keeps the other notice in view: on air it is still one that is recorded. */}
      {meeting.live && !(air.on && air.how !== 'record') ? <LiveNotice by={by} className="in" /> : null}
      {meeting.recorded && !(air.on && air.how === 'record') ? <RecordedNotice by={by} className="in" /> : null}
      {step && step !== 'in' ? <p className="tk-meet-step" role="status" data-step={step}><Spinner /><span>{serverStepText(step, meeting.starter)}</span></p> : null}
      {step === 'in' && mesh.unreadable ? <p className="tk-device-fault in" role="alert" data-fault="unreadable"><span>{unreadableText(Boolean(mesh.unreadableAll))}</span></p> : null}
      {step === 'in' && mesh.encrypted && !mesh.unreadable ? <p className="tk-meet-held in" role="note" data-carried="yes"><Icon name="lock" size={13} /><span>{serverNotice()}</span></p> : null}
      {mesh.poor ? <p className="tk-meet-step" role="status" data-line="mine"><span>{t('talk.connection-poor')}</span></p> : null}
      {mesh.micFault && !mesh.mic ? <p className="tk-device-fault in" role="alert" data-fault="microphone"><span>{deviceWords('microphone', mesh.micFault)}</span><Button label={t('voices-dialog.try-again')} className="tk-device-again" onClick={() => mesh.retryMic()} /></p> : null}
      {mesh.cameraFault && !mesh.camera ? <p className="tk-device-fault in" role="alert" data-fault="camera"><span>{deviceWords('camera', mesh.cameraFault)}</span></p> : null}
      <div className="tk-meet-body">
        <div className={`tk-tiles${people.length > 16 ? ' many' : ''}`} style={{ gridTemplateColumns: `repeat(${across}, minmax(0, 1fr))` }} role="group" aria-label={t('common.people')}>
          {people.map((p) => <Tile key={p.id} person={p} local={p.me ? (shown ? local : null) : null} onAgain={(x) => room.redial(x.id)} />)}
        </div>
        {side ? (
          <aside className="tk-meet-side" data-side={side}>
            <header><strong>{side === 'people' ? t('common.people') : t('mail.messages')}</strong><Button ghost icon="close" title={t('common.close')} aria-label={t('common.close')} onClick={() => setSide(null)} /></header>
            {side === 'people' ? (
              <>
                <div className="tk-meet-list">
                  {people.map((p) => (
                    <div key={p.id} className="tk-meet-row" data-person={p.id}>
                      <span className="tk-who"><strong>{nameOf(p)}</strong><small>{personMarks(p, { me: p.me, starter: p.starter })}</small></span>
                      {room.mine && !p.me ? (
                        <>
                          <Button ghost label={t('common.mute')} className="tk-meet-mute" disabled={p.muted || !p.connected} onClick={() => room.mute(p.id)} />
                          <Button ghost label={t('talk.groups.take-out')} className="tk-meet-remove" onClick={() => takeOut(p)} />
                        </>
                      ) : null}
                    </div>
                  ))}
                </div>
                <div className="tk-meet-foot">
                  <Button ghost icon="link" label={t('talk.meeting.copy-meeting-link')} className="tk-meet-copy" onClick={copy} />
                  {room.mine ? (
                    <>
                      <label className="tk-meet-lock"><input type="checkbox" checked={Boolean(meeting.locked)} onChange={async (e) => refuse(await room.lock(e.target.checked))} /><span>{t('talk.meeting.lock-meeting-nobody')}</span></label>
                      <Button ghost label={t('talk.meeting.end-meeting-everyone')} className="tk-meet-end" onClick={endAll} />
                    </>
                  ) : null}
                </div>
              </>
            ) : (
              <>
                <div className="tk-meet-says" role="log" aria-live="polite">
                  {room.says.length ? room.says.map((s) => (
                    <div key={s.id} className={`tk-bubble${s.mine ? ' mine' : ''}`} data-say={s.id}>
                      {s.mine ? null : <strong className="tk-from">{s.name || t('common.someone')}</strong>}
                      <span className="tk-text">{s.text}</span>
                      <span className="tk-meta"><time>{formatWhen(s.at)}</time></span>
                    </div>
                  )) : <p className="tk-none">{t('talk.meeting.written-seen-people')}</p>}
                  <div ref={end} />
                </div>
                <form className="tk-compose" onSubmit={(e) => { e.preventDefault(); say(); }}>
                  <textarea className="tk-input tk-meet-input" rows={1} value={text} placeholder={t('common.write-a-message')} aria-label={t('common.write-a-message')} onChange={(e) => setText(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); say(); } }} />
                  <Button primary icon="send" title={t('common.send')} className="tk-meet-send" disabled={!text.trim()} onClick={say} />
                </form>
              </>
            )}
          </aside>
        ) : null}
      </div>
      {/* Each button says what it is in a word under it, and one that is off is struck through: never by colour alone. */}
      <div className="tk-controls">
        <Ctl word={controlWord('microphone', !me.muted)}><button type="button" className={`tk-round tk-meet-mic${me.muted ? ' off' : ''}`} aria-pressed={me.muted} data-microphone={mesh.mic ? 'yes' : 'no'} title={micTitle} aria-label={micTitle} onClick={() => (mesh.mic ? mesh.setMuted(!mesh.muted) : mesh.retryMic())}><Icon name={me.muted ? 'micOff' : 'mic'} size={20} /></button></Ctl>
        <Ctl word={controlWord('camera', Boolean(mesh.camera))}><button type="button" className={`tk-round tk-meet-camera${mesh.camera ? '' : ' off'}`} aria-pressed={!mesh.camera} title={cameraTitle} aria-label={cameraTitle} onClick={() => mesh.setCamera(!mesh.camera)}><Icon name={mesh.camera ? 'camera' : 'cameraOff'} size={20} /></button></Ctl>
        <Ctl word={controlWord('screen', Boolean(mesh.screen))}><button type="button" className={`tk-round tk-meet-screen${mesh.screen ? ' on' : ''}`} aria-pressed={Boolean(mesh.screen)} title={screenTitle} aria-label={screenTitle} onClick={() => onShare(mesh)}><Icon name="screen" size={20} /></button></Ctl>
        <Ctl word={controlWord('hand', Boolean(mesh.hand))}><button type="button" className={`tk-round tk-meet-hand${mesh.hand ? ' on' : ''}`} aria-pressed={mesh.hand} title={mesh.hand ? t('talk.meeting.lower-your-hand') : t('talk.meeting.raise-your-hand')} aria-label={mesh.hand ? t('talk.meeting.lower-your-hand') : t('talk.meeting.raise-your-hand')} onClick={() => mesh.setHand(!mesh.hand)}><span aria-hidden="true">{HAND}</span></button></Ctl>
        <Ctl word={t('mail.messages')}><button type="button" className={`tk-round tk-meet-messages${side === 'messages' ? ' on' : ''}`} aria-pressed={side === 'messages'} title={t('mail.messages')} aria-label={t('mail.messages')} onClick={() => setSide(side === 'messages' ? null : 'messages')}><Icon name="talk" size={20} />{room.unseen && side !== 'messages' ? <i className="tk-round-count">{room.unseen > 9 ? '9+' : room.unseen}</i> : null}</button></Ctl>
        <Ctl word={t('common.people')}><button type="button" className={`tk-round tk-meet-people${side === 'people' ? ' on' : ''}`} aria-pressed={side === 'people'} title={t('common.people')} aria-label={t('common.people')} onClick={() => setSide(side === 'people' ? null : 'people')}><Icon name="contacts" size={20} /></button></Ctl>
        <Ctl word={t('talk.meeting.leave')}><button type="button" className="tk-round end tk-meet-leave" data-asks={room.mine ? 'yes' : 'no'} title={t('talk.meeting.leave-the-meeting')} aria-label={t('talk.meeting.leave-the-meeting')} onClick={() => (room.mine ? setLeaving(true) : room.leave())}><Icon name="phone" size={20} /></button></Ctl>
      </div>
      {leaving ? <LeaveAsk onCancel={() => setLeaving(false)} onLeave={() => { setLeaving(false); room.leave(); }} onEnd={async () => { setLeaving(false); refuse(await room.end()); }} /> : null}
    </div>
  );
}
