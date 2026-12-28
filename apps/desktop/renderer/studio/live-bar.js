// The bar at the top of the Live panel (owner, 8 Nov: "the icons on top should
// let user enable the streaming destinations ... the live go or no go should
// be simple"). An icon for each stream, grouped under Wide and Tall, its state
// in a word beneath it; click to turn it on or off at any time; click Wide or
// Tall for the whole group. During a broadcast nothing is turned off without a
// question, and a stream in trouble says what is wrong in the same place, with
// Try again (B152). One button holds the final say: Go live, which
// sends to whatever is on, and End broadcast, which stops everything whatever
// the icons say. Every icon off is offline with the broadcast still open.
//
// Try it first (S47) goes the whole way with nothing sent out: the same session,
// to a receiver on this computer. It is held apart from a broadcast (`trial`,
// never `session`), so nothing that changes streams on air can reach it, and
// while it runs the bar says that nobody can see it, never Live or On air.
//
// Stands alone. The rules are @rutba/stream/bar; the encoders are LiveSession.

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Button, Dialog, Icon, t } from '@rutba/office-ui';
import { barModel, groupStops, pressedSince, pressOf, reconcileOn, toggleGroup, toggleStream, uploadMbps } from '@rutba/stream/bar';
import { LiveNotices, NOTHING } from '@rutba/stream/notices';
import { trialResult } from '@rutba/stream/trial';
import { PictureCount } from '@rutba/stream/pictures';
import { soundTurns } from '@rutba/stream/sound-turns';
import { notSeenLive } from '@rutba/stream/sending';
import { LiveDialog, Logo, livePage, platformName } from '../apps/broadcast/live-dialog.js';
import { LiveSession } from '../apps/broadcast/live-session.js';
import { whyNotLive, SMALLER } from '../apps/broadcast/live.js';
import { makeTallProgram } from './tall-program.js';
import { UnsetWindowAsk } from './unset-window.js';

const clock = (ms) => {
  const s = Math.max(0, Math.floor(ms / 1000));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const ss = String(s % 60).padStart(2, '0');
  return h ? `${h}:${String(m).padStart(2, '0')}:${ss}` : `${m}:${ss}`;
};

/** Pictures given up before they were sent, as the encoders could not keep up. */
const droppedBy = (session) => [...(session?.encoders.values() || [])].reduce((n, e) => n + (e.stats?.dropped || 0), 0);

const NO_NOTICES = { line: null, computer: false, sound: null };

const mbps = (kbps) => (kbps / 1000).toFixed(1);

const ShapeIcon = ({ shape }) => (shape === 'wide'
  ? <svg width="20" height="12" viewBox="0 0 20 12" aria-hidden="true"><rect x="1" y="1" width="18" height="10" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.6" /></svg>
  : <svg width="12" height="20" viewBox="0 0 12 20" aria-hidden="true"><rect x="1" y="1" width="10" height="18" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.6" /></svg>);

/**
 * What went wrong with a stream, in words that say which (S18 point 26): the
 * platform turned the key down (said once, not tried again), the address could
 * not be used, or the server is not answering (tried again). Empty while well.
 * @param {string} name  the stream's name and platform
 * @param {{ state: string }} tile  from barModel
 * @param {{ refused?: boolean }} [said]  what the broadcast says of it
 */
export function streamTrouble(name, tile, said) {
  if (tile.state === 'refused') return said?.refused
    ? t('studio.live-bar.name-platform-turned', { name })
    : t('studio.live-bar.name-server-address', { name });
  if (tile.state === 'retrying') return t('studio.live-bar.name-server-not', { name });
  return '';
}

/**
 * The question a press opens during a broadcast (B152): what is wrong with the
 * stream, in words, with Try again, or that turning it off stops it. Wide and
 * Tall ask for the whole group, by name.
 *
 * @param {object} p
 * @param {object[]} p.tiles  the streams it would turn off, from barModel
 * @param {'wide'|'tall'} [p.shape]  the group pressed, when it was a group
 */
export function PressedDialog({ tiles, shape = null, said, platforms, onRetry, onMend, onOff, onClose }) {
  const tile = tiles[0];
  const trouble = shape ? '' : streamTrouble(`${tile.stream.name}, ${platformName(tile.stream.platform, platforms)}`, tile, said?.get(tile.id));
  const title = trouble ? tile.stream.name : !shape ? t('studio.live-bar.turn-off-name', { name: tile.stream.name }) : shape === 'wide' ? t('studio.live-bar.turn-off-wide') : t('studio.live-bar.turn-off-tall');
  const keyWrong = tile.state === 'refused' && said?.get(tile.id)?.refused;
  return (
    <Dialog title={title} className="lv-ask lv-pressed" onClose={onClose} actions={trouble ? (
      <>
        <Button label={t('common.turn-off')} className="lv-off-now" onClick={onOff} />
        {tile.state === 'refused' ? <Button label={keyWrong ? t('studio.live-bar.paste-new-key') : t('common.my-streams')} className="lv-mend" onClick={onMend} /> : null}
        <Button primary label={t('voices-dialog.try-again')} className="lv-retry" onClick={onRetry} />
      </>
    ) : (
      <>
        <Button label={t('studio.live-bar.keep-going')} className="lv-keep" onClick={onClose} />
        <Button primary label={t('common.turn-off')} className="lv-off-now" onClick={onOff} />
      </>
    )}>
      <p className="lv-lead" role={trouble ? 'alert' : undefined}>{trouble || (shape
        ? t('studio.live-bar.names-stop-broadcast', { names: tiles.map((x) => x.stream.name).join(', ') })
        : t('studio.live-bar.turning-off-stops'))}</p>
    </Dialog>
  );
}

function Tile({ tile, said, platforms, onToggle, onAddKey }) {
  const d = tile.stream;
  // The service takes the pictures: whether viewers see them is the service's to say (S81).
  const word = { off: t('common.off'), on: t('common.on'), live: t('mail.sending'), retrying: t('studio.live-bar.retrying'), nokey: t('studio.live-bar.no-key-yet'), refused: said?.refused ? t('studio.live-bar.new-key') : t('common.check') }[tile.state];
  const name = `${d.name}, ${platformName(d.platform, platforms)}`;
  const label = tile.state === 'nokey' ? t('studio.live-bar.name-needs-key', { name }) : `${name}, ${word}`;
  const tone = tile.state === 'live' ? ' ok' : tile.state === 'retrying' || tile.state === 'refused' ? ' wn' : tile.state === 'on' ? ' b' : '';
  const noKey = tile.state === 'nokey';
  const tip = streamTrouble(name, tile, said) || label;
  return (
    <div className={`lv-tile${tile.on ? ' on' : ''}${noKey ? ' quiet' : ''}`} data-id={d.id} data-state={tile.state} data-on={tile.on ? '1' : '0'}>
      <button type="button" className="lv-tile-go" aria-label={label} title={tip} onClick={() => (noKey ? onAddKey(d.id) : onToggle(d.id))}>
        <Logo platform={d.platform} platforms={platforms} size={20} muted={!tile.on} />
        <span className="lv-name" dir="auto">{d.name}</span>
        {tile.state === 'refused' ? null : <span className={`lv-word${tone}`}>{word}</span>}
      </button>
      {tile.state === 'refused' ? <button type="button" className="lv-word wn lv-tile-key" title={tip} onClick={() => onAddKey(d.id)}>{word}</button> : null}
    </div>
  );
}

// Wide and Tall are named only when there is a tall stream (S59): with wide ones alone there is nothing to tell apart.
function Group({ group, named, label, said, platforms, onToggleGroup, onToggle, onAddKey }) {
  if (!group.tiles.length) return null;
  return (
    <div className="lv-grp" role="group" aria-label={named ? label : t('common.my-streams')}>
      {named ? <button type="button" className={`lv-shape${group.on ? ' on' : ''}`} data-shape={group.shape} aria-pressed={group.on} aria-label={label} title={label} onClick={() => onToggleGroup(group.shape)}>
        <ShapeIcon shape={group.shape} />{group.shape === 'wide' ? t('common.wide') : t('common.tall')}
      </button> : null}
      {group.tiles.map((x) => <Tile key={x.id} tile={x} said={said?.get(x.id)} platforms={platforms} onToggle={onToggle} onAddKey={onAddKey} />)}
    </div>
  );
}

/**
 * The bar. Stands on its own: give it the studio's parts and it does the rest.
 *
 * @param {object} p
 * @param {object} p.shell
 * @param {(text: string, o?: object) => void} p.toast
 * @param {{ current: object }} p.program  ref to the wide On air Program
 * @param {object} p.media  StudioMedia, for the sound
 * @param {number} p.fps
 * @param {number} p.kbps  each picture's bitrate
 * @param {boolean} [p.copy]  whether a copy is being kept, for its words
 * @param {boolean} [p.blocked]  Go live held back (a countdown under way)
 * @param {number} [p.countdown]  seconds counted down after Go live is pressed, with Cancel (S18 point 20); 0 goes at once
 * @param {string[]} [p.on]  which streams are on, when a setup holds that; with `p.onChangeOn`. Left out, they are kept with the streams.
 * @param {(ids: string[]) => void} [p.onChangeOn]
 * @param {(phase: 'off'|'starting'|'live'|'ending', since: number, trial: { result?: object }|null) => void} [p.onPhase]  told as the broadcast opens and ends; `trial` when it is Try it first, with how it went at its end
 * @param {boolean} [p.tryHere]  whether Try it first is offered in the bar: not while the question where to go live offers it
 * @param {number} [p.size]  the studio's output size, 720 or 1080: what the tall picture is made at
 * @param {(() => object|null)} [p.makeTall]  a tall picture's Program, in place of the one made here
 * @param {string} [p.rateText]  said when the picture's bitrate has been lowered
 * @param {number|null} [p.viewers]  how many are watching, when a platform says
 * @param {{ name: string, choose: () => void }} [p.unset]  the scene on air shows a window with none chosen: asked about before going live
 * @param {{ current: object }} [p.control]  filled with { end, setList, ready, add, try, phase, dropped }: the window ends the broadcast when it closes, tells the bar of a change made in My streams from the settings, and asks for a platform's key
 * @param {(o: { count: number, platforms: object|null }) => void} [p.onStreams]  told how many streams there are, once they are read, and the platforms
 * @param {(size: number, fps: number) => number} [p.bitrateFor]  the bitrate of a picture of another size
 * @param {(o: { size: number, fps: number }) => void} [p.onSmaller]  the person took the smaller picture this computer can make
 */
export function LiveBar({ shell, toast, program, media, fps, kbps, copy = false, blocked = false, countdown = 0, on: onProp, onChangeOn, onPhase, size = 1080, makeTall = null, rateText = '', viewers = null, control = null, unset = null, onStreams = null, tryHere = true, bitrateFor = null, onSmaller = null, before = null }) {
  const [streams, setStreams] = useState([]);
  const [platforms, setPlatforms] = useState(null);
  const [onKept, setOnKept] = useState([]);
  const [status, setStatus] = useState({ destinations: [], rates: {} });
  const [phase, setPhaseState] = useState('off');
  const [since, setSince] = useState(0);
  const [dialog, setDialog] = useState(null); // null, or { start } for My streams
  const [asking, setAsking] = useState(false);
  const [unsetAsk, setUnsetAsk] = useState(false);
  const [pressed, setPressed] = useState(null); // null, or { ids, shape } for the question a press opened
  const [count, setCount] = useState(null); // seconds left before going live, while counting down
  const [, setTick] = useState(0);
  const session = useRef(null);
  // Try it first: its session, and whether it is on from the press to its end.
  const trial = useRef(null);
  const [trying, setTrying] = useState(false);
  const tryingRef = useRef(false);
  const memory = useRef({});
  const loaded = useRef(false);
  const phaseRef = useRef(phase);
  phaseRef.current = phase;
  const countRef = useRef(count);
  countRef.current = count;

  const tallFor = useCallback(() => (makeTall ? makeTall() : makeTallProgram({ wide: program.current, media, size })), [makeTall, program, media, size]);
  const on = onProp === undefined ? onKept : onProp;
  // The streams that are on as last chosen (B6): a click is worked out from them, not from the
  // list of the last drawing, which is a step behind while the window is busy.
  const onRef = useRef(on);
  onRef.current = on;
  const streamsRef = useRef(streams);
  streamsRef.current = streams;
  const running = phase !== 'off';
  const open = running && !trying;
  const model = useMemo(() => barModel({ streams, on, status: status.destinations, open }), [streams, on, status, open]);

  const setPhase = useCallback((p, at = 0, pictures = null) => { setPhaseState(p); onPhase?.(p, at, null, pictures); }, [onPhase]);
  const setTrialPhase = useCallback((p, result = null) => {
    tryingRef.current = p !== 'off';
    setTrying(tryingRef.current);
    setPhaseState(p);
    onPhase?.(p, 0, result ? { result } : {});
  }, [onPhase]);
  const said = useMemo(() => new Map(status.destinations.map((x) => [x.id, x])), [status]);

  // A stream that stops for good is said once, with the way to mend it (S18 point 26).
  const told = useRef(new Set());
  useEffect(() => {
    if (!open) { told.current.clear(); return; }
    for (const tile of model.tiles) {
      if (tile.state !== 'refused' || told.current.has(tile.id)) continue;
      told.current.add(tile.id);
      const d = tile.stream;
      const text = streamTrouble(`${d.name}, ${platformName(d.platform, platforms)}`, tile, said.get(tile.id));
      toast(text, { tone: 'bad', ms: 12000, action: said.get(tile.id)?.refused
        ? { label: t('studio.live-bar.paste-new-key'), run: () => setDialog({ start: { id: d.id } }) }
        : { label: t('common.my-streams'), run: () => setDialog({ start: { id: d.id } }) } });
    }
  }, [open, model, said, platforms, toast]);

  // My streams and what can be chosen, kept as they change.
  const setList = useCallback((list) => {
    setStreams(list);
    if (!loaded.current) {
      loaded.current = true;
      // The on flags the streams already carry are the first choices.
      setOnKept(reconcileOn(list.filter((d) => d.on).map((d) => d.id), list));
    }
  }, []);
  useEffect(() => {
    let alive = true;
    shell.live.destinations().then((list) => { if (alive) setList(list); }).catch(() => {});
    shell.live.platforms().then((p) => { if (alive) setPlatforms(p); }).catch(() => {});
    return () => { alive = false; };
  }, [shell, setList]);

  const read = loaded.current;
  useEffect(() => { if (read) onStreams?.({ count: streams.length, platforms }); }, [read, streams.length, platforms, onStreams]);

  useEffect(() => shell.on('live:status', (payload = {}) => {
    if (payload.trying) { trial.current?.onStatus(payload); return; }
    setStatus({ destinations: payload.destinations || [], rates: payload.rates || {} });
    session.current?.onStatus(payload);
  }), [shell]);

  // Gone while live: the broadcast ends with the window.
  // A broadcast still starting is ended too: the window it would run in has gone.
  const starting = useRef(null);
  useEffect(() => () => { (session.current || trial.current || starting.current)?.end().catch(() => {}); session.current = null; trial.current = null; starting.current = null; }, []);

  useEffect(() => {
    if (!running) return undefined;
    const timer = setInterval(() => setTick((n) => n + 1), 1000);
    return () => clearInterval(timer);
  }, [running]);

  // What is said in plain words of the line, this computer and the sound (B196): while live, and of the
  // sound before Go live as well. It stops nothing. The sounds are looked at once the setup is open.
  const [says, setSays] = useState(NO_NOTICES);
  const statusRef = useRef(status);
  statusRef.current = status;
  const canGoRef = useRef(model.canGo);
  canGoRef.current = model.canGo;
  const pictures = useRef(new PictureCount());
  useEffect(() => {
    const notices = new LiveNotices();
    const sounds = new Map();
    const timer = setInterval(() => {
      const live = phaseRef.current === 'live';
      // Counted for the end card beside the pictures dropped (B273): only while a stream of that shape is out.
      const out = new Set((session.current && live ? statusRef.current.destinations : []).filter((d) => d.state === 'live').map((d) => (d.shape === 'tall' ? 'tall' : 'wide')));
      for (const [shape, e] of session.current?.encoders || []) {
        if (out.has(shape)) pictures.current.look(shape, { frames: e.stats?.frames || 0, every: e.every, fps, now: performance.now() });
        else pictures.current.rest(shape);
      }
      // Written down in the live log: which sounds there were, and each one turned on or off (B274).
      if (!live) sounds.clear();
      else {
        const turns = soundTurns(sounds, media.soundsNow());
        if (turns.length) shell.live.send({ kind: 'sounds', turns }).catch(() => {});
      }
      const next = notices.look({
        now: performance.now(), open: live, fps,
        destinations: session.current ? statusRef.current.destinations : [],
        encoders: [...((session.current || trial.current)?.encoders || [])].map(([shape, e]) => ({ shape, frames: e.stats?.frames || 0, every: e.every })),
        // With no stream on, nothing is about to go out: nothing is said of its sound.
        ...(live || canGoRef.current ? { heard: media.heard(), level: media.sentLevel() } : { heard: true }),
      });
      setSays((was) => (JSON.stringify(was) === JSON.stringify(next) ? was : next));
    }, 1000);
    return () => clearInterval(timer);
  }, [shell, media, fps]);

  /** Change which streams are on, and if the broadcast is open, send or stop them now. */
  const choose = useCallback(async (ids, why) => {
    const held = onRef.current;
    onRef.current = ids;
    if (onProp === undefined) {
      setOnKept(ids);
      shell.live.setOn({ ids }).catch(() => {});
    } else {
      onChangeOn?.(ids);
    }
    if (session.current) {
      try {
        await session.current.setOn(ids, streamsRef.current, { why, held });
      } catch (err) {
        toast(err?.message || String(err), { tone: 'bad', ms: 7000 });
      }
    }
  }, [onProp, onChangeOn, shell, toast]);

  // While live, a click is worked out from what the broadcast was last asked to send (B6), so a
  // list here that fell behind or was put back cannot turn another stream off. Nor can a list of
  // streams that came short, or without a key: only the stream pressed changes (B136).
  const onNow = () => session.current?.wanted || onRef.current;
  const turn = useCallback((id) => choose(toggleStream(onNow(), streamsRef.current, id, { open: Boolean(session.current) }), 'stream pressed'), [choose]);
  const turnGroup = useCallback((shape) => {
    const next = toggleGroup(onNow(), streamsRef.current, shape, memory.current, { open: Boolean(session.current) });
    memory.current = next.memory;
    choose(next.on, 'group pressed');
  }, [choose]);
  const now = () => ({ streams: streamsRef.current, on: onNow(), open: phaseRef.current !== 'off' && !tryingRef.current });
  const onToggle = useCallback((id) => { if (pressOf(id, now()) === 'ask') setPressed({ ids: [id], shape: null }); else turn(id); }, [turn]);
  const onToggleGroup = useCallback((shape) => {
    const ids = groupStops(shape, now());
    if (ids.length) setPressed({ ids, shape }); else turnGroup(shape);
  }, [turnGroup]);
  // The question is about streams that are on: with the broadcast ended, or all of them off, it goes.
  const pressedTiles = pressed && open ? model.tiles.filter((x) => pressed.ids.includes(x.id) && x.on) : [];
  useEffect(() => { if (pressed && !pressedTiles.length) setPressed(null); }, [pressed, pressedTiles.length]);
  const retry = useCallback((id) => { session.current?.restart(id).catch((err) => toast(err?.message || String(err), { tone: 'bad', ms: 7000 })); }, [toast]);
  const turnOff = () => {
    const { ids, shape } = pressed;
    setPressed(null);
    // Answered once: one that went off while the question was open is not turned back on.
    const on = onNow();
    if (shape) { if (groupStops(shape, now()).length) turnGroup(shape); } else if (on.includes(ids[0])) turn(ids[0]);
  };

  const goLive = useCallback(async () => {
    if (phase !== 'off' || !model.canGo || !program.current) return;
    setPhase('starting');
    pictures.current = new PictureCount();
    const s = new LiveSession({ shell, media, program: program.current, fps, kbps, makeTall: tallFor });
    starting.current = s;
    const before = onRef.current;
    try {
      const r = await s.open({ ids: model.onIds, streams });
      if (starting.current !== s) return;
      starting.current = null;
      if (r?.skipped?.length) toast(t('studio.live-bar.not-streamed-names', { names: r.skipped.map((x) => x.name).join(', ') }), { ms: 6000 });
      session.current = s;
      const at = Date.now();
      setSince(at);
      setPhase('live', at);
      // Turned on or off while it was starting: sent now, as it was last asked.
      const asked = pressedSince(s.wanted, before, onRef.current, streamsRef.current);
      if (asked.join() !== s.wanted.join()) await s.setOn(asked, streamsRef.current, { why: 'pressed while starting', held: onRef.current }).catch((err) => toast(err?.message || String(err), { tone: 'bad', ms: 7000 }));
    } catch (err) {
      if (starting.current === s) starting.current = null;
      await s.end().catch(() => {});
      setPhase('off');
      toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
    }
  }, [phase, model, program, shell, media, fps, kbps, streams, tallFor, setPhase, toast]);

  // Whether this computer can make a live stream is asked when one is added, and said with what to do (S48).
  const [cannot, setCannot] = useState(null);
  const canStream = useCallback(async () => {
    const why = await whyNotLive({ width: Math.round((size * 16) / 9), height: size, fps, kbps }, { kbps: bitrateFor?.(SMALLER.size, SMALLER.fps) || kbps }).catch(() => null);
    setCannot(why);
    return !why;
  }, [size, fps, kbps, bitrateFor]);
  /** Streams that can go out from now are on straight away. Not while a broadcast is open: nothing goes out that was not turned on. */
  const ready = useCallback((ids) => {
    if (session.current || (phaseRef.current !== 'off' && !tryingRef.current)) return;
    const fresh = ids.filter((id) => !onRef.current.includes(id));
    if (fresh.length) choose([...onRef.current, ...fresh], 'stream added');
    if (!tryingRef.current) canStream();
  }, [choose, canStream]);

  // Try it first: asked whether this computer can, then the same way out as Go live, to this computer alone.
  const checking = useRef(false);
  const heardIn = useRef(false);
  const tryIt = useCallback(async () => {
    const free = () => phaseRef.current === 'off' && countRef.current == null && program.current;
    if (checking.current || !free()) return;
    checking.current = true;
    const can = await canStream();
    checking.current = false;
    if (!can || !free()) return;
    heardIn.current = false;
    setSince(0);
    setTrialPhase('starting');
    const s = new LiveSession({ shell, media, program: program.current, fps, kbps });
    starting.current = s;
    try {
      await s.open({ trying: true });
      if (starting.current !== s) return;
      starting.current = null;
      trial.current = s;
      setSince(Date.now());
      setTrialPhase('live');
    } catch (err) {
      if (starting.current === s) starting.current = null;
      await s.end().catch(() => {});
      setTrialPhase('off');
      toast(err?.message || String(err), { tone: 'bad', ms: 8000 });
    }
  }, [canStream, program, shell, media, fps, kbps, setTrialPhase, toast]);

  // Whether anything is heard in what is sent, looked at often enough that a word is not missed.
  useEffect(() => {
    if (!trying || phase !== 'live') return undefined;
    const timer = setInterval(() => { if (media.sentLevel() > NOTHING) heardIn.current = true; }, 40);
    return () => clearInterval(timer);
  }, [trying, phase, media]);

  // Go live comes where Stop trying was, so it waits a moment after a trial: a second press meant for Stop never starts a broadcast (B233).
  const [settling, setSettling] = useState(false);
  useEffect(() => {
    if (!settling || trying) return undefined;
    const timer = setTimeout(() => setSettling(false), 2000);
    return () => clearTimeout(timer);
  }, [settling, trying]);

  const endTrial = useCallback(async () => {
    const s = trial.current;
    if (!s) return;
    setSettling(true);
    trial.current = null;
    const until = performance.now() - s.t0;
    setTrialPhase('ending');
    const dropped = droppedBy(s);
    const end = await s.end().catch(() => null);
    setTrialPhase('off', end?.tried ? trialResult({ fps, seen: end.tried.seen, until, dropped: dropped + end.tried.dropped, droppedSound: end.tried.droppedSound, heard: heardIn.current }) : null);
  }, [fps, setTrialPhase]);

  // Go live counts down first, as Record does, so a click can still be taken back (S18 point 20).
  const goRef = useRef(goLive);
  goRef.current = goLive;
  const go = () => { if (countdown > 0) setCount(countdown); else goRef.current(); };
  // The window may ask something first (before-live.js), and goes on from there.
  const ask = () => { setUnsetAsk(false); if (!before?.(go)) go(); };
  // A window with none chosen is black to the audience: said before anything goes out (S69).
  const press = () => { if (unset) setUnsetAsk(true); else ask(); };
  useEffect(() => {
    if (count == null) return undefined;
    if (count <= 0) { setCount(null); goRef.current(); return undefined; }
    const timer = setTimeout(() => setCount((n) => (n == null ? n : n - 1)), 1000);
    return () => clearTimeout(timer);
  }, [count]);
  // Nothing left to go to: the countdown stops.
  useEffect(() => { if (count != null && (!model.canGo || blocked)) setCount(null); }, [count, model.canGo, blocked]);

  const endBroadcast = useCallback(async () => {
    setAsking(false);
    if (trial.current) { await endTrial(); return; }
    const s = session.current;
    if (!s) return;
    setPhase('ending');
    session.current = null;
    const worst = pictures.current.worst();
    const given = droppedBy(s);
    const end = await s.end().catch(() => null);
    setPhase('off', 0, worst && { ...worst, dropped: given + (end?.destinations || []).reduce((n, d) => n + (d.dropped || 0), 0) });
    setStatus({ destinations: [], rates: {} });
    toast(t('studio.live-bar.stream-ended'), { ms: 4000 });
  }, [setPhase, toast, endTrial]);

  useEffect(() => {
    if (!control) return undefined;
    // phase and dropped are for the AI tools: a countdown is as good as on air, and pictures are
    // dropped here before sending when the encoder cannot keep up.
    control.current = {
      end: endBroadcast,
      setList,
      ready,
      add: (platform) => setDialog({ start: { add: true, platform } }),
      try: tryIt,
      phase: () => (countRef.current != null ? 'counting' : tryingRef.current ? 'trying' : phaseRef.current),
      dropped: () => droppedBy(session.current || trial.current),
    };
    return () => { control.current = null; };
  }, [control, endBroadcast, setList, ready, tryIt]);

  const rate = (shape) => status.rates?.[shape]?.kbps || kbps;
  const upload = uploadMbps(model.tiles, { wide: kbps, tall: kbps });
  const copyWord = copy ? ` · ${t('studio.live-bar.keeping-a-copy')}` : '';
  const elapsed = running && since ? clock(Date.now() - since) : '';
  let note;
  if (trying) note = elapsed;
  else if (!open) note = model.canGo ? t('studio.live-bar.goes-count-about', { count: model.count, mbps: upload.toFixed(1) }) : t('studio.live-bar.turn-stream-go');
  else if (model.air === 'offline') note = `${t('studio.live-bar.nothing-going-out')}${copyWord}`;
  else {
    const parts = [];
    if (model.wide.on) parts.push(t('studio.live-bar.wide-mbps-mb', { mbps: mbps(rate('wide')) }));
    if (model.tall.on) parts.push(t('studio.live-bar.tall-mbps-mb', { mbps: mbps(rate('tall')) }));
    note = `${parts.join(' · ')}${copyWord}`;
  }
  const airWord = trying ? t('studio.trying-nobody-see') : { ready: t('common.ready'), live: `${t('studio.live')} ${elapsed}`, offline: `${t('studio.live-bar.offline')} ${elapsed}`, connecting: t('common.connecting') }[model.air];

  // Said until the person has seen it live or closes it: an old key looks well here for as long as it is sent to (S81).
  const answered = useRef(new Set());
  const [, setAnswers] = useState(0);
  const fresh = notSeenLive(answered.current, { tiles: model.tiles, open }).map((id) => streams.find((d) => d.id === id)).filter(Boolean);
  const pages = [...new Set(fresh.map((d) => d.platform))].map((id) => livePage(id)).filter(Boolean);

  const answer = () => { for (const d of fresh) answered.current.add(d.id); setAnswers((n) => n + 1); };

  const names = says.line ? says.line.ids.map((id) => streams.find((d) => d.id === id)?.name).filter(Boolean).join(', ') : '';
  const words = [
    says.line?.how === 'stopped' && { of: 'line', text: t('studio.live-bar.nothing-reaching-names', { names }) },
    says.line?.how === 'behind' && { of: 'line', text: t('studio.live-bar.internet-line-too', { names }) },
    says.computer && { of: 'computer', text: t('studio.live-bar.computer-cannot-keep') },
    says.sound === 'none' && { of: 'sound', text: t('studio.live-bar.broadcast-no-sound') },
    says.sound === 'quiet' && { of: 'sound', text: t('studio.live-bar.nothing-heard-broadcast') },
    fresh.length && { of: 'sending', text: `${t('studio.live-bar.sending-check-there', { names: fresh.map((d) => d.name).join(', ') })} ${t('studio.live-bar.nothing-stream-key')}`, pages, answer },
  ].filter(Boolean);

  return (
    <>
    <div className="lv-bar" role="group" aria-label={t('studio.live-bar.where-it-goes')} data-air={trying ? 'trying' : model.air}>
      <span className={`lv-air ${trying ? 'trying' : model.air}`} role={trying ? 'status' : undefined} title={model.air === 'live' ? t('studio.live-bar.office-is-sending') : undefined}>{model.air === 'live' ? <i /> : null}{airWord}</span>
      <div className="lv-bar-streams">
        <Group group={model.wide} named={model.tall.tiles.length > 0} label={t('studio.live-bar.wide-streams')} said={said} platforms={platforms} onToggleGroup={onToggleGroup} onToggle={onToggle} onAddKey={(id) => setDialog({ start: { id } })} />
        {model.wide.tiles.length && model.tall.tiles.length ? <span className="lv-sep" aria-hidden="true" /> : null}
        <Group group={model.tall} named label={t('studio.live-bar.tall-streams')} said={said} platforms={platforms} onToggleGroup={onToggleGroup} onToggle={onToggle} onAddKey={(id) => setDialog({ start: { id } })} />
      </div>
      <button type="button" className="lv-cfg" onClick={() => setDialog({ start: null })} title={t('common.my-streams')}>
        <Icon name="plus" size={18} />{t('common.my-streams')}
      </button>
      <span className="lv-note">{note}</span>
      {tryHere && phase === 'off' && count == null ? (
        <button type="button" className="lv-try" disabled={blocked} title={t('broadcast.live-dialog.same-going-live')} onClick={tryIt}><Icon name="play" size={16} />{t('broadcast.live-dialog.try-it-first')}</button>
      ) : null}
      {rateText && model.air !== 'offline' ? <span className="st-live-rate">{rateText}</span> : null}
      {open && viewers != null ? <span className="st-viewers" data-tip={t('studio.live-bar.watching-now')}><Icon name="eye" size={13} />{viewers}</span> : null}
      {trying ? (
        <button type="button" className="lv-stop-try" disabled={phase !== 'live'} onClick={endTrial}>{t('studio.live-bar.stop-trying')}</button>
      ) : count != null && phase === 'off' ? (
        <>
          <button type="button" className="lv-cancel" onClick={() => setCount(null)}>{t('common.cancel')}</button>
          <button type="button" className="lv-go counting" disabled aria-live="assertive" data-count={count}>
            <i />{t('studio.live-bar.live-in-count', { count })}
          </button>
        </>
      ) : phase === 'off' || phase === 'starting' ? (
        <button type="button" className={`lv-go${model.canGo ? '' : ' no'}`} disabled={phase === 'starting' || !model.canGo || blocked || settling} title={model.canGo ? `${t('common.go-live')}. ${t('studio.live-bar.computer-stays-awake')}` : t('studio.live-bar.turn-stream-go')} onClick={press}>
          <i />{phase === 'starting' ? t('studio.live-bar.starting') : t('common.go-live')}
        </button>
      ) : (
        <button type="button" className="lv-end" disabled={phase === 'ending'} title={t('studio.live-bar.end')} onClick={() => setAsking(true)}>{phase === 'ending' ? t('studio.live-bar.ending') : t('studio.live-bar.end-broadcast')}</button>
      )}
      {dialog ? (
        <LiveDialog shell={shell} toast={toast} start={dialog.start} onChanged={setList} onReady={ready} onClose={() => setDialog(null)}
          onRemoved={(id) => { if (onNow().includes(id)) choose(onNow().filter((x) => x !== id), 'stream removed'); }}
          onKeyChanged={(id) => { answered.current.delete(id); if (session.current && on.includes(id)) session.current.restart(id).catch(() => {}); }} />
      ) : null}
      {cannot ? (
        <Dialog title={t('studio.live-bar.computer-cannot-go')} className="lv-ask lv-cannot" onClose={() => setCannot(null)} actions={cannot.smaller && onSmaller ? (
          <>
            <Button label={t('common.close')} onClick={() => setCannot(null)} />
            <Button primary label={t('studio.live-bar.use-1280-720')} className="lv-smaller" onClick={() => { setCannot(null); onSmaller(SMALLER); }} />
          </>
        ) : <Button primary label={t('common.close')} onClick={() => setCannot(null)} />}>
          <p className="lv-lead" role="alert">{cannot.text}</p>
        </Dialog>
      ) : null}
      {pressedTiles.length ? (
        <PressedDialog tiles={pressedTiles} shape={pressed.shape} said={said} platforms={platforms}
          onRetry={() => { const id = pressedTiles[0].id; setPressed(null); retry(id); }}
          onMend={() => { const id = pressedTiles[0].id; setPressed(null); setDialog({ start: { id } }); }}
          onOff={turnOff} onClose={() => setPressed(null)} />
      ) : null}
      {unsetAsk && unset ? <UnsetWindowAsk name={unset.name} onGo={ask} onChoose={() => { setUnsetAsk(false); unset.choose(); }} onClose={() => setUnsetAsk(false)} /> : null}
      {asking ? (
        <Dialog title={t('studio.live-bar.end-the-broadcast')} className="lv-ask" onClose={() => setAsking(false)} actions={(
          <>
            <Button label={t('studio.live-bar.keep-going')} className="lv-keep" onClick={() => setAsking(false)} />
            <Button primary label={t('studio.live-bar.end')} className="lv-end-now" onClick={endBroadcast} />
          </>
        )}>
          <p className="lv-lead">{t('studio.live-bar.every-stream-stops')}</p>
        </Dialog>
      ) : null}
    </div>
    <div className="lv-says" role="status">{words.map((w) => <span key={w.of} data-of={w.of}><Icon name="info" size={14} />{w.text}{(w.pages || []).map((x) => <button key={x.url} type="button" onClick={() => shell.shell.openExternal({ url: x.url }).catch(() => {})}>{x.link}</button>)}{w.answer ? (
      <>
        <button type="button" className="lv-seen" onClick={w.answer}>{t('studio.live-bar.seen-live')}</button>
        <button type="button" className="lv-seen-close" aria-label={t('common.close')} title={t('common.close')} onClick={w.answer}><Icon name="close" size={14} /></button>
      </>
    ) : null}</span>)}</div>
    </>
  );
}

export const LIVE_BAR_CSS = `
.lv-bar { flex: none; display: flex; align-items: center; gap: 12px; min-height: 72px; padding: 0 16px; background: var(--surface); }
.lv-says { flex: none; display: flex; flex-wrap: wrap; gap: 4px 20px; padding: 0 16px 8px; background: var(--surface); font-size: 13px; color: #8a4b05; }
.lv-says:empty { padding: 0; }
.lv-says [data-of="sending"] { color: var(--ink-2); }
.lv-says button { border: 0; padding: 0 2px; background: transparent; color: var(--accent); font: inherit; text-decoration: underline; cursor: pointer; }
.lv-says .lv-seen-close { display: inline-flex; color: var(--ink-2); }
.lv-says span { display: inline-flex; align-items: center; gap: 6px; }
.lv-air { flex: none; display: inline-flex; align-items: center; gap: 7px; height: 28px; padding: 0 11px; border-radius: 14px; font-size: 13px; font-weight: 700; letter-spacing: 0.04em; font-variant-numeric: tabular-nums; white-space: nowrap; }
.lv-air i { width: 9px; height: 9px; border-radius: 50%; background: #fff; display: block; }
.lv-air.ready { background: var(--n-10, #eceef1); color: var(--ink-2); }
.lv-air.trying { background: var(--accent-fill, #dbe7ff); color: var(--ink); letter-spacing: 0; }
.lv-air.connecting { background: var(--n-10, #eceef1); color: #8a4b05; }
.lv-air.live { background: #c42b31; color: #fff; }
.lv-air.offline { background: #454b55; color: #fff; }
.lv-bar-streams { flex: 0 1 auto; min-width: 0; display: flex; align-items: center; gap: 12px; overflow-x: auto; padding: 2px 0; scrollbar-width: thin; }
.lv-grp { flex: none; display: flex; align-items: center; gap: 4px; }
.lv-sep { flex: none; width: 1px; height: 44px; background: var(--line-soft); margin: 0 4px; }
.lv-shape { flex: none; width: 48px; height: 56px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 5px; border: 0; border-radius: 8px; background: transparent; color: var(--ink-3); font: inherit; font-size: 11.5px; cursor: pointer; padding: 0; }
.lv-shape:hover { background: var(--hover, rgba(0,0,0,.05)); }
.lv-shape.on { color: var(--ink); font-weight: 700; }
.lv-tile { flex: none; width: 84px; height: 56px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px; border: 1px solid var(--line-soft); border-radius: 9px; background: var(--surface); box-sizing: border-box; }
.lv-tile.quiet { border-style: dashed; background: transparent; }
.lv-tile.quiet .lv-name { color: var(--ink-2); }
.lv-tile.on { border: 2px solid var(--accent); background: color-mix(in srgb, var(--accent) 12%, var(--surface)); }
.lv-tile-go { width: 100%; flex: 1; min-height: 0; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 1px; border: 0; background: transparent; padding: 0; cursor: pointer; font: inherit; color: inherit; }
.lv-name { max-width: 100%; padding: 0 5px; box-sizing: border-box; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 11px; line-height: 1.2; color: var(--ink); }
.lv-word { font-size: 11px; color: var(--ink-2); line-height: 1.2; white-space: nowrap; }
.lv-word.ok { color: #0b7a44; font-weight: 600; }
.lv-word.wn { color: #8a4b05; font-weight: 600; }
.lv-word.b { color: var(--accent); font-weight: 600; }
.lv-tile-key { border: 0; background: transparent; padding: 0 0 3px; cursor: pointer; font: inherit; font-size: 11px; font-weight: 600; color: #8a4b05; text-decoration: underline; }
.lv-tile .lv-logo { border-radius: 7px; }
.lv-cfg { flex: none; width: 72px; height: 56px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 4px; border: 0; border-radius: 8px; background: transparent; color: var(--accent); font: inherit; font-size: 11.5px; cursor: pointer; padding: 0; }
.lv-cfg:hover { background: var(--hover, rgba(0,0,0,.05)); }
.lv-note { flex: 1; min-width: 0; font-size: 12.5px; color: var(--ink-2); text-align: end; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.lv-go { flex: none; display: inline-flex; align-items: center; justify-content: center; gap: 9px; height: 44px; min-width: 118px; padding: 0 20px; border-radius: 22px; border: 0; background: #d93a40; color: #fff; font: inherit; font-size: 15px; font-weight: 700; white-space: nowrap; cursor: pointer; }
.lv-go i { width: 11px; height: 11px; border-radius: 50%; background: #fff; display: block; }
.lv-go.no { background: var(--n-20, #e1e4e9); color: var(--ink-3); cursor: default; }
.lv-go.counting { cursor: default; font-variant-numeric: tabular-nums; }
.lv-go.counting i { animation: rec-blink 1s infinite; }
.lv-try, .lv-stop-try { flex: none; display: inline-flex; align-items: center; gap: 7px; height: 44px; padding: 0 14px; border-radius: 8px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); font: inherit; font-size: 14px; font-weight: 600; cursor: pointer; }
.lv-try:hover, .lv-stop-try:hover { background: var(--hover, rgba(0,0,0,.05)); }
.lv-try:disabled, .lv-stop-try:disabled { opacity: 0.55; cursor: default; }
.lv-cancel { flex: none; height: 44px; padding: 0 16px; border-radius: 8px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); font: inherit; font-size: 14px; font-weight: 600; cursor: pointer; }
.lv-go.no i { background: var(--n-40, #8d949f); }
.lv-end { flex: none; display: inline-flex; align-items: center; height: 44px; padding: 0 16px; border-radius: 8px; border: 1px solid #d93a40; background: var(--surface); color: #b42329; font: inherit; font-size: 14px; font-weight: 700; white-space: nowrap; cursor: pointer; }
.lv-ask .lv-lead { margin: 0; }
`;
