// The properties pane: what is picked, and every setting it has.
//
// With nothing picked it is the project's own settings (the frame's shape,
// how long a still lasts, ripple and snapping), its markers with their
// names, and its sources. With a clip picked: where it sits and how long it
// runs; for a picture its fit, turn, flips and crop; for a clip with sound
// its volume and fades; the transition into it; for a title its words,
// size and colour. Every kind of layer that is seen has its animation in and
// out, and its movement over time: the points it travels between, set at the
// playhead (D-2026-11-22-14). The other kinds of layer each
// have what they are made of: a paragraph its words, list and alignment, a
// chart its kind and numbers, a colour look its sliders, a QR code what it
// holds, an outro card its words, the fade at the two ends its length.

import React from 'react';
import { Button, Icon, Select, labelFirstControl, t, tn } from '@rutba/office-ui';
import { MAX_GAIN, gainToDb, dbToGain, soundFades } from '@rutba/studio';
import { timecode } from '@rutba/media/timeline';
import {
  clipById, partnersOf, previousOnLane, lengthOf, animationName, TRANSITIONS, setTransition, trimEnd, moveClip, updateMarker, removeMarker, SPEEDS, speedOf, setSpeed,
  animationsFor, animationEnvelope, animationMost, animationLasting, transitionAfter, motionProps, motionTimes, motionPointAt, motionEase, setMotionEase, clipAtTime, changeAtTime,
  addMotionPoint, removeMotionPoint, clearMotion, MOTION_EASES, MOTION_SNAP,
  CAPTION_REVEALS, CAPTION_POSITIONS, CAPTION_STYLES, CAPTION_COLOURS, CAPTION_SPEED, captionSpeed, setCaptionSpeed, setCaptionText, toggleMark, splitCaption, captionSegments,
} from '@rutba/studio/project';
import { PITCH_STEPS } from '@rutba/studio/stretch';
import { WORDART_PRESETS, CHART_KINDS, ADJUST_PRESETS } from '@rutba/studio/host';
import { dataToText, textToData } from '@rutba/studio/chart-data';
import { WORDART_NAMES } from './library-words.js';
import { lookInBox } from './stage-pick.js';
import { KIND_ICONS, BOXED_KINDS, OVERLAY_KINDS, CHART_NAMES, ADJUST_NAMES, LIST_NAMES, HIGHLIGHT_NAMES, HIGHLIGHT_DRAW_NAMES, layerLabel } from './layer-names.js';
import { insetRect, cornerOf } from '@rutba/studio/recorder';
import { pointerOf, applyAutoZoom, updateZoom, setZooms } from '@rutba/studio/pointer';
import { pictureUnder, zoomOnHighlight, addRegionZoom, HIGHLIGHT_KINDS, HIGHLIGHT_DRAWS } from '@rutba/studio/highlight';
import { composeIntro } from '@rutba/studio/intro';
import { fillsWhole, focusFromPointer } from '@rutba/studio/reshape';
import { transitionName } from './timeline.js';
import { hasSpokenLines } from './spoken.js';
import { actionLines, actionsText } from './actions-log.js';
import { voiceTracks, setVoice, soundOnLane } from './cuts.js';
import { TEXT_FONTS, fontHere, onFacesChanged, canvasMeasure } from './fonts.js';

const COLOURS = ['#ffffff', '#111111', '#ffc107', '#e2445c', '#2bb673', '#3b82f6', '#c2408f'];

const round = (n, k = 100) => Math.round(n * k) / k;

/** A number box with its unit written after it (B11: numbers had none). */
function Unit({ unit, children }) {
  return (
    <span className="vd-num-unit">
      {children}
      <span className="vd-unit" aria-hidden="true">{unit}</span>
    </span>
  );
}

/** A number box in seconds, held between its least and its most. */
function Seconds({ value, onChange, min = 0, max, step = 0.1, className }) {
  return (
    <Unit unit={t('common.seconds')}>
      <input
        className={`rw-input vd-num${className ? ` ${className}` : ''}`}
        type="number"
        min={min}
        max={max}
        step={step}
        value={round(value)}
        onChange={(e) => {
          const v = Number(e.target.value);
          if (Number.isFinite(v)) onChange(Math.max(min, max === undefined ? v : Math.min(max, v)));
        }}
      />
    </Unit>
  );
}

/** A fraction of the frame shown and typed as a percentage. */
function Percent({ value, onChange, min = -100, max = 200, className }) {
  return (
    <Unit unit="%">
      <input
        className={`rw-input vd-num${className ? ` ${className}` : ''}`}
        type="number"
        min={min}
        max={max}
        step={0.5}
        value={Math.round((value ?? 0) * 1000) / 10}
        onChange={(e) => {
          const v = Number(e.target.value);
          if (Number.isFinite(v)) onChange(Math.max(min, Math.min(max, v)) / 100);
        }}
      />
    </Unit>
  );
}

/** A colour slider's value as a change: signed, a percentage, exposure in stops (EV). */
export function adjustValue(key, x) {
  const n = Number(x) || 0;
  const sign = n > 0 ? '+' : n < 0 ? '-' : '';
  // words-ok: EV is the unit of exposure
  if (key === 'exposure') return `${sign}${Math.abs(n).toFixed(2)} EV`;
  return `${sign}${Math.round(Math.abs(n) * 100)}%`;
}

const BLEND_MODES = () => [
  ['', t('common.normal')],
  ['multiply', t('common.multiply')],
  ['screen', t('common.screen')],
  ['overlay', t('common.overlay')],
  ['darken', t('common.darken')],
  ['lighten', t('common.lighten')],
  ['difference', t('common.difference')],
];

/**
 * Where a clip stands on the frame and how: its place, size and angle as
 * numbers (what the grips on the preview change), its opacity and blend, a
 * clip or still that fills the frame made a picture in picture, and back.
 */
function PlacementProps({ clip, set, aspect }) {
  const fills = (clip.type === 'video' && !clip.fw) || (clip.type === 'image' && Boolean(clip.fit));
  const boxed = clip.type === 'image' || clip.type === 'video' || clip.type === 'shape' || clip.type === 'icon' || BOXED_KINDS.includes(clip.type);
  const toInset = () => {
    if (clip.type === 'video') {
      const r = insetRect({ corner: 'br', size: 0.35, shape: 'rounded', W: 1920, H: 1080, aspect });
      set(t('video.inspector.picture-in-picture'), { fx: r.fx, fy: r.fy, fw: r.fw, fh: r.fh, insetShape: 'rounded' });
    } else set(t('video.inspector.picture-in-picture'), { fit: undefined, fx: 0.3, fy: 0.25, fw: 0.4, rot: 0 });
  };
  return (
    <section className="vd-insp-section vd-place-props">
      <h3>{t('video.inspector.position-and-size')}</h3>
      {fills ? (
        <>
          <div className="vd-prop-note">{t('video.inspector.clip-fills-frame')}</div>
          <Button icon="window" label={t('video.inspector.picture-in-picture')} className="vd-to-inset" onClick={toInset} />
        </>
      ) : (
        <>
          <Row label={t('video.inspector.across')}>
            <Percent className="vd-fx" value={clip.fx ?? 0.5} onChange={(v) => set(t('common.move'), { fx: v }, `fx-${clip.id}`)} />
          </Row>
          <Row label={t('common.down')}>
            <Percent className="vd-fy" value={clip.fy ?? 0.5} onChange={(v) => set(t('common.move'), { fy: v }, `fy-${clip.id}`)} />
          </Row>
          {boxed ? (
            <Row label={t('common.width')}>
              <Percent className="vd-fw" min={2} max={200} value={clip.fw ?? 0.16} onChange={(v) => set(t('common.resize'), clip.fh && clip.fw ? { fw: v, fh: +(clip.fh * (v / clip.fw)).toFixed(4) } : { fw: v }, `fw-${clip.id}`)} />
            </Row>
          ) : null}
          {boxed && clip.fh ? (
            <Row label={t('common.height')}>
              <Percent className="vd-fh" min={2} max={200} value={clip.fh} onChange={(v) => set(t('common.resize'), { fh: v }, `fh-${clip.id}`)} />
            </Row>
          ) : null}
          {clip.type === 'qr' || clip.type === 'highlight' || clip.type === 'adjust' ? null : <Row label={t('common.angle')}>
            <Unit unit="°">
              <input
                className="rw-input vd-num vd-rot"
                type="number"
                min={-180}
                max={180}
                step={1}
                value={Math.round((clip.rot || 0) * 10) / 10}
                onChange={(e) => {
                  const v = Number(e.target.value);
                  if (Number.isFinite(v)) set(t('common.rotate'), { rot: (((v % 360) + 540) % 360) - 180 }, `rot-${clip.id}`);
                }}
              />
            </Unit>
          </Row>}
          {clip.type === 'image' ? (
            <Button icon="maximize" label={t('video.inspector.fill-whole')} className="vd-still-full" onClick={() => set(t('video.inspector.fill-whole'), { fit: 'cover', fx: undefined, fy: undefined, fw: undefined, rot: 0 })} />
          ) : null}
        </>
      )}
      <Row label={t('common.opacity')}>
        <Slider value={clip.opacity ?? 1} min={0} max={1} step={0.05} onChange={(x) => set(t('common.opacity'), { opacity: x }, `op-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
      </Row>
      <Row label={t('common.blend')}>
        <Select className="vd-blend" value={clip.blend || ''} onChange={(e) => set(t('common.blend'), { blend: e.target.value || undefined })}>
          {BLEND_MODES().map(([k, l]) => <option key={k} value={k}>{l}</option>)}
        </Select>
      </Row>
    </section>
  );
}

/**
 * Where a picture that fills the frame is cropped round when a frame of
 * another shape cuts it (S5): the tall version of a wide film. Across and
 * down, as fractions of the picture; set from the recording's clicks, or
 * put back in the middle. Keyed like any movement, a focus can travel.
 */
function FocusProps({ doc, clip, set }) {
  const fromClicks = clip.type === 'video' ? focusFromPointer(doc, clip) : null;
  const pct = (x) => `${Math.round(x * 100)}%`;
  return (
    <>
      <Row label={t('video.inspector.focus-across')}>
        <Slider className="vd-focus-x" value={clip.focusX ?? 0.5} min={0} max={1} step={0.01} onChange={(x) => set(t('word.ribbon.focus'), { focusX: x }, `focus-x-${clip.id}`)} format={pct} />
      </Row>
      <Row label={t('video.inspector.focus-down')}>
        <Slider className="vd-focus-y" value={clip.focusY ?? 0.5} min={0} max={1} step={0.01} onChange={(x) => set(t('word.ribbon.focus'), { focusY: x }, `focus-y-${clip.id}`)} format={pct} />
      </Row>
      <Row label="">
        {fromClicks ? <Button className="vd-focus-clicks" label={t('video.inspector.from-the-clicks')} title={t('video.inspector.pointer-clicked-most')} onClick={() => set(t('word.ribbon.focus'), { focusX: fromClicks.x, focusY: fromClicks.y })} /> : null}
        <Button className="vd-focus-middle" label={t('common.middle')} disabled={clip.focusX == null && clip.focusY == null} onClick={() => set(t('word.ribbon.focus'), { focusX: undefined, focusY: undefined })} />
      </Row>
      <div className="vd-prop-note">{t('video.inspector.part-kept-view')}</div>
    </>
  );
}

function Row({ label, children }) {
  const ref = React.useRef(null);
  const id = React.useId();
  // The row's name is its field's name to a screen reader.
  React.useLayoutEffect(() => labelFirstControl(ref.current, `${id}label`));
  return (
    <div className="vd-prop" ref={ref}>
      <span className="vd-prop-label" id={`${id}label`}>{label}</span>
      <span className="vd-prop-value">{children}</span>
    </div>
  );
}

function Slider({ value, min, max, step, onChange, format, className }) {
  return (
    <span className={`vd-slider${className ? ` ${className}` : ''}`}>
      <input type="range" min={min} max={max} step={step} value={value} onChange={(e) => onChange(Number(e.target.value))} />
      <span className="vd-slider-value">{format ? format(value) : value}</span>
    </span>
  );
}

/** The sliders of a colour look: [key, name, least, most, step]. */
const ADJUST_SLIDERS = () => [
  ['exposure', t('common.exposure'), -2, 2, 0.05],
  ['brightness', t('image.brightness'), -1, 1, 0.02],
  ['contrast', t('image.contrast'), -1, 1, 0.02],
  ['saturation', t('image.saturation'), -1, 1, 0.02],
  ['vibrance', t('image.layers-panel.vibrance'), -1, 1, 0.02],
  ['temperature', t('image.temperature'), -1, 1, 0.02],
  ['tint', t('image.tint'), -1, 1, 0.02],
  ['vignette', t('image.vignette'), -1, 1, 0.02],
  ['sharpen', t('image.sharpen'), 0, 1, 0.02],
];

/**
 * A chart's numbers, typed a line each ("Mon, 12"). What is typed is kept as
 * typed while the box has the caret, so a half-written line is not rewritten
 * under the hand; the chart follows every line that reads as a name and a number.
 */
function ChartNumbers({ clip, set }) {
  const [draft, setDraft] = React.useState(null);
  const shown = draft ?? dataToText(clip);
  return (
    <>
      <textarea
        className="rw-input vd-text vd-chart-numbers"
        dir="auto"
        rows={5}
        aria-label={t('image.layers-panel.numbers')}
        value={shown}
        onChange={(e) => {
          setDraft(e.target.value);
          const data = textToData(e.target.value);
          if (data.values.length) set(t('image.layers-panel.numbers'), { labels: data.labels, values: data.values, series: undefined }, `chart-${clip.id}`);
        }}
        onBlur={() => setDraft(null)}
      />
      <div className="vd-prop-note">{t('image.layers-panel.one-name-one')}</div>
    </>
  );
}

/** An animation's name at one end of a layer. One that grows on its way in shrinks on its way out. */
const animationWords = (edge) => ({
  none: t('common.none'),
  fade: t('common.fade'),
  rise: t('video.rise'),
  drop: t('video.inspector.fall'),
  type: t('video.inspector.type-on'),
  pop: t('video.pop'),
  grow: edge === 'out' ? t('image.tools.shrink') : t('image.tools.grow'),
  spin: t('slides.animate.spin'),
  left: t('video.inspector.slide-left'),
  right: t('video.slide-right'),
  up: t('video.slide-up'),
  down: t('video.slide-down'),
  wipe: t('common.wipe'),
  iris: t('video.iris'),
  blur: t('image.blur'),
});

/**
 * How a layer comes in and how it goes out (D-2026-11-22-14): every kind of
 * layer that is seen, not titles alone. Each end has a kind and how long it
 * lasts; a length typed where there is no kind makes it a fade, as a
 * picture's fade from black always was. A length is held to half the clip,
 * typed or chosen, so the way in and the way out never meet; a length at
 * that limit says so. Where a transition joins the clip
 * to the one beside it, the transition is that end's way in or out and is
 * changed as a transition, so the two never pull against each other.
 */
function AnimationProps({ doc, clip, set }) {
  const ins = animationsFor(clip, 'in');
  if (!ins.length || clip.caption) return null;
  const outs = animationsFor(clip, 'out');
  const picture = clip.type === 'video' || clip.type === 'image';
  const end = (edge, names) => {
    const field = edge === 'in' ? 'enter' : 'exit';
    const env = clip[field];
    const name = animationName(env);
    const words = animationWords(edge);
    const lasts = name === 'none' || name === 'type' ? null : env?.seconds;
    const most = animationMost(clip);
    return (
      <>
        <Row label={edge === 'in' ? t('video.inspector.animation-in') : t('video.inspector.animation-out')}>
          <Select className={`vd-anim-${edge}`} value={name} onChange={(e) => set(t('common.animation'), { [field]: animationEnvelope(e.target.value, lasts, clip) })}>
            {names.map((k) => <option key={k} value={k}>{words[k]}</option>)}
          </Select>
        </Row>
        {name === 'type' ? null : (
          <Row label={t('video.inspector.lasts')}>
            <Seconds
              className={`vd-anim-${edge}-seconds`}
              value={lasts || 0}
              max={Math.ceil(most * 100) / 100}
              onChange={(v) => set(t('common.animation'), { [field]: animationLasting(clip, edge, v) }, `an-${edge}-${clip.id}`)}
            />
          </Row>
        )}
        {name !== 'type' && lasts && lasts >= most - 0.0005 ? <div className={`vd-prop-note vd-anim-${edge}-most`}>{t('video.inspector.most-n-s', { n: round(most) })}</div> : null}
      </>
    );
  };
  return (
    <section className={`vd-insp-section vd-animation${picture ? ' vd-picture-fades' : ''}`}>
      <h3>{t('common.animation')}</h3>
      {clip.transition ? <div className="vd-prop-note vd-anim-in-owned">{t('video.inspector.transition-clip-way')}</div> : end('in', ins)}
      {transitionAfter(doc, clip.id) ? <div className="vd-prop-note vd-anim-out-owned">{t('video.inspector.transition-next-clip')}</div> : end('out', outs)}
    </section>
  );
}

/** How a layer arrives at a point of its movement. */
const easeWords = () => ({ '': t('video.inspector.evenly'), in: t('video.inspector.slowly-at-first'), out: t('video.inspector.slowing-stop'), 'in-out': t('video.inspector.slowly-both-ends') });

/**
 * A layer's movement over time (D-2026-11-22-14). A point is set at the
 * playhead and holds the layer as it is there: its place, size, angle and
 * opacity, or for a clip that fills the frame how far it is zoomed in and
 * where. Once it has a point, a change made at another time sets the next
 * one, and it travels between them. The points are the diamonds along the
 * clip on the timeline; here they are stepped through, eased and removed.
 * `stored` is the clip as the project keeps it, `clip` as it is at the playhead.
 */
function MotionProps({ stored, clip, time, local, set, edit, onSeek }) {
  const props = motionProps(stored);
  if (!props.length) return null;
  const times = motionTimes(stored);
  const inside = time >= stored.timing.start - 1e-6 && time <= stored.timing.end + 1e-6;
  const at = inside ? motionPointAt(stored, local) : null;
  // The point at the playhead is one of the clip's own times, as kept.
  const index = at === null ? -1 : times.indexOf(at);
  const before = [...times].reverse().find((x) => x < local - MOTION_SNAP);
  const after = times.find((x) => x > local + MOTION_SNAP);
  const words = easeWords();
  return (
    <section className="vd-insp-section vd-motion" data-points={times.length}>
      <h3>{t('video.inspector.movement')}</h3>
      {times.length ? (
        <>
          <div className="vd-motion-points">
            <Button icon="chevronLeft" title={t('video.inspector.previous-movement')} className="vd-motion-prev" disabled={before === undefined} onClick={() => onSeek(stored.timing.start + before)} />
            <span className="vd-motion-count">{index >= 0 ? t('video.inspector.movement-point-n', { n: index + 1, count: times.length }) : tn(times.length, 'video.inspector.count-point', { count: times.length })}</span>
            <Button icon="chevronRight" title={t('video.inspector.next-movement-point')} className="vd-motion-next" disabled={after === undefined} onClick={() => onSeek(stored.timing.start + after)} />
          </div>
          {/* Each point's time on the timeline, as the diamonds there stand (B11): a press goes to it. */}
          <div className="vd-motion-times" role="group" aria-label={t('video.inspector.times-movement-points')}>
            {times.map((x, i) => (
              <button
                key={x}
                type="button"
                className={`vd-marker-time vd-motion-time${i === index ? ' on' : ''}`}
                aria-pressed={i === index}
                title={t('video.inspector.go-movement-point')}
                onClick={() => onSeek(stored.timing.start + x)}
              >
                {timecode(stored.timing.start + x)}
              </button>
            ))}
          </div>
          {props.includes('zoom') ? (
            <>
              <Row label={t('common.zoom')}>
                <Slider className="vd-motion-zoom" value={round(clip.zoom ?? 1)} min={1} max={4} step={0.05} onChange={(x) => set(t('common.zoom'), { zoom: x }, `mz-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
              </Row>
              <Row label={t('video.inspector.across')}>
                <Slider className="vd-motion-pan-x" value={round(clip.panX ?? 0.5)} min={0} max={1} step={0.01} onChange={(x) => set(t('common.move'), { panX: x }, `mx-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
              </Row>
              <Row label={t('common.down')}>
                <Slider className="vd-motion-pan-y" value={round(clip.panY ?? 0.5)} min={0} max={1} step={0.01} onChange={(x) => set(t('common.move'), { panY: x }, `my-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
              </Row>
            </>
          ) : null}
          {index > 0 ? (
            <Row label={t('video.inspector.how-gets')}>
              <Select className="vd-motion-ease" value={motionEase(stored, at)} onChange={(e) => edit(t('video.inspector.movement'), (d) => setMotionEase(d, stored.id, at, e.target.value))}>
                {MOTION_EASES.map((k) => <option key={k} value={k}>{words[k]}</option>)}
              </Select>
            </Row>
          ) : null}
          <div className="vd-prop-note">{t('video.inspector.change-another-time-movement')}</div>
        </>
      ) : (
        <div className="vd-prop-note">{t('video.inspector.set-movement-point')}</div>
      )}
      {!inside ? <div className="vd-prop-note vd-motion-outside">{t('video.inspector.put-playhead-clip-set')}</div> : null}
      {inside && at === null ? <Button icon="plus" label={t('video.set-a-movement-point-here')} className="vd-motion-add" onClick={() => edit(t('video.set-movement-point'), (d) => addMotionPoint(d, stored.id, time))} /> : null}
      {at !== null ? <Button icon="trash" label={t('video.remove-this-movement-point')} className="vd-motion-remove" onClick={() => edit(t('video.remove-movement-point'), (d) => removeMotionPoint(d, stored.id, at))} /> : null}
      {times.length ? <Button icon="close" label={t('video.inspector.remove-all-movement')} className="vd-motion-clear" onClick={() => edit(t('video.inspector.remove-all-movement'), (d) => clearMotion(d, stored.id, time))} /> : null}
    </section>
  );
}

/**
 * A clip drawn as an inset over the others (the camera of a recording): how
 * big, which corner, what shape, mirrored or not, or back to the whole frame.
 */
function InsetProps({ clip, set, aspect = 9 / 16 }) {
  const shape = clip.insetShape || 'rounded';
  const corner = cornerOf(clip);
  const place = (patch) => {
    const next = { corner, size: clip.fw, shape, ...patch };
    const r = insetRect({ corner: next.corner, size: next.size, shape: next.shape, W: 1920, H: 1080, aspect });
    return { fx: r.fx, fy: r.fy, fw: r.fw, fh: r.fh };
  };
  const corners = [['tl', t('common.top-left')], ['tr', t('common.top-right')], ['bl', t('common.bottom-left')], ['br', t('common.bottom-right')]];
  return (
    <section className="vd-insp-section vd-inset-props">
      <h3>{t('video.inspector.picture-in-picture')}</h3>
      <Row label={t('common.size')}>
        <Slider value={round(clip.fw, 1000)} min={0.1} max={0.6} step={0.01} onChange={(x) => set(t('video.inspector.inset-size'), place({ size: x }), `inset-size-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
      </Row>
      <Row label={t('video.inspector.corner')}>
        <span className="vd-corners">
          {corners.map(([k, label]) => (
            <button key={k} type="button" className={`vd-corner c-${k}${corner === k ? ' on' : ''}`} data-corner={k} data-tip={label} aria-label={label} onClick={() => set(t('video.inspector.inset-corner'), place({ corner: k }))}><i /></button>
          ))}
        </span>
      </Row>
      <Row label={t('common.shape')}>
        <Select value={shape} onChange={(e) => set(t('video.inspector.inset-shape'), { insetShape: e.target.value, ...place({ shape: e.target.value }) })}>
          <option value="circle">{t('common.circle')}</option>
          <option value="rounded">{t('common.rounded')}</option>
          <option value="rect">{t('common.rectangle')}</option>
        </Select>
      </Row>
      <Row label={t('common.mirror')}>
        <input type="checkbox" checked={!!clip.flipX} onChange={(e) => set(t('common.mirror'), { flipX: e.target.checked })} />
      </Row>
      <Button icon="maximize" label={t('video.inspector.fill-whole')} className="vd-inset-full" onClick={() => set(t('video.inspector.fill-whole'), { fx: undefined, fy: undefined, fw: undefined, fh: undefined, insetShape: undefined, flipX: false })} />
    </section>
  );
}

/**
 * Where a look colours (S14): everything under it, inside a box of its own,
 * or one clip alone, chosen from the pictures that show while it runs.
 */
function LookPlace({ doc, clip, set }) {
  const { start, end } = clip.timing || { start: 0, end: Infinity };
  const pictures = doc.patches.filter((p) => (p.type === 'video' || p.type === 'image') && p.timing && p.timing.start < end && p.timing.end > start);
  const gone = clip.on && !pictures.some((p) => p.id === clip.on);
  const value = clip.on ? `on:${clip.on}` : lookInBox(clip) ? 'box' : 'all';
  const choose = (v) => {
    if (v === 'all') set(t('video.inspector.where-it-colours'), { on: undefined, fx: undefined, fy: undefined, fw: undefined, fh: undefined });
    else if (v === 'box') set(t('video.inspector.where-it-colours'), { on: undefined, fx: 0.5, fy: 0.5, fw: 0.5, fh: 0.5 });
    else set(t('video.inspector.where-it-colours'), { on: v.slice(3), fx: undefined, fy: undefined, fw: undefined, fh: undefined });
  };
  return (
    <>
      <Row label={t('video.inspector.where-it-colours')}>
        <Select value={value} className="vd-look-place" onChange={(e) => choose(e.target.value)}>
          <option value="all">{t('video.inspector.everything-under-it')}</option>
          <option value="box">{t('video.inspector.inside-a-box')}</option>
          {pictures.map((p) => <option key={p.id} value={`on:${p.id}`}>{t('video.inspector.only-name', { name: p.name || layerLabel(p) || String(p.url || '').split(/[\\/]/).pop() || p.id })}</option>)}
          {gone ? <option value={value}>{t('video.inspector.clip-no-longer')}</option> : null}
        </Select>
      </Row>
      {gone ? <div className="vd-warn">{t('video.inspector.clip-look-does')}</div> : null}
    </>
  );
}

const POINTER_COLOURS = ['#ffd54a', '#ff5c8a', '#4cc9f0', '#7ee081', '#ffffff'];

/** The log of what was done while the screen was recorded (S31): each click with what it hit, each shortcut, a line each. */
function ActionsLog({ pointer, onSeek, textOut }) {
  const lines = actionLines(pointer);
  const name = `${String(pointer.name || pointer.screenUrl || '').split(/[\\/]/).pop().replace(/\.[^.]+$/, '') || t('video.video-clip')} ${t('video.inspector.what-was-done-2')}.txt`;
  return (
    <section className="vd-insp-section vd-actions-log">
      <h3>{t('video.inspector.what-was-done')}</h3>
      {lines.length ? (
        <>
          <ol className="vd-actions-lines">
            {lines.map((a, i) => (
              <li key={i}>
                <button type="button" className="vd-marker-time" onClick={() => onSeek(a.at)}>{timecode(a.at)}</button>
                <span>{a.line}</span>
              </li>
            ))}
          </ol>
          {textOut ? (
            <span className="vd-actions-out">
              <Button icon="copy" label={t('video.inspector.copy-as-text')} className="vd-actions-copy" onClick={() => textOut.copy(actionsText(pointer))} />
              <Button icon="save" label={t('video.save-as-text')} className="vd-actions-save" onClick={() => textOut.save(actionsText(pointer), name)} />
            </span>
          ) : null}
        </>
      ) : <div className="vd-prop-note">{t('video.inspector.no-clicks-shortcuts')}</div>}
    </section>
  );
}

/**
 * A screen recording's pointer (R7) and its automatic zoom (X5): the look of
 * the highlight and the rings, and the zooms found from the clicks, each
 * made stronger, weaker or taken away. With them the keys pressed, shown as
 * a badge or not, and the log of what was done (S31), copied or saved as
 * text.
 */
function PointerProps({ doc, screen, pointer, edit, onSeek, textOut = null }) {
  const setPointer = (label, change, group) => edit(label, (d) => ({ ...d, patches: d.patches.map((p) => (p.id === pointer.id ? { ...p, ...change } : p)) }), group);
  const zooms = screen?.autoZoom || [];
  const levels = [1.4, 1.8, 2.2, 2.6];
  return (
    <>
      <section className="vd-insp-section vd-pointer-props">
        <h3>{t('video.pointer')}</h3>
        <Row label={t('common.highlight')}>
          <input type="checkbox" className="vd-pointer-highlight" checked={pointer.highlight !== false} onChange={(e) => setPointer(t('common.highlight'), { highlight: e.target.checked })} />
        </Row>
        <Row label={t('video.inspector.click-rings')}>
          <input type="checkbox" className="vd-pointer-rings" checked={pointer.rings !== false} onChange={(e) => setPointer(t('video.inspector.click-rings'), { rings: e.target.checked })} />
        </Row>
        <Row label={t('video.inspector.larger-pointer')}>
          <input type="checkbox" checked={Boolean(pointer.arrow)} onChange={(e) => setPointer(t('video.inspector.larger-pointer'), { arrow: e.target.checked })} />
        </Row>
        <Row label={t('video.inspector.keys-pressed')}>
          <input type="checkbox" className="vd-pointer-badges" checked={pointer.badges !== false} onChange={(e) => setPointer(t('video.inspector.keys-pressed'), { badges: e.target.checked })} />
        </Row>
        <Row label={t('common.size')}>
          <Slider value={pointer.size || 1} min={0.5} max={2.5} step={0.1} onChange={(x) => setPointer(t('common.size'), { size: x }, `ptr-size-${pointer.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
        </Row>
        <Row label={t('common.colour')}>
          <span className="vd-swatches">
            {POINTER_COLOURS.map((c) => (
              <button key={c} type="button" className={`vd-swatch${String(pointer.color).toLowerCase() === c ? ' on' : ''}`} style={{ background: c }} aria-label={c} onClick={() => setPointer(t('common.colour'), { color: c })} />
            ))}
          </span>
        </Row>
        <div className="vd-prop-note">{tn((pointer.clicks || []).length, 'video.inspector.count-click-recorded')}</div>
      </section>
      <ActionsLog pointer={pointer} onSeek={onSeek} textOut={textOut} />
      {screen ? (
        <section className="vd-insp-section vd-zoom-props">
          <h3>{t('video.inspector.automatic-zoom')}</h3>
          {zooms.length ? (
            <>
              {zooms.map((z, i) => (
                <div key={`${z.start}-${i}`} className="vd-zoom-row" data-level={z.level}>
                  <button type="button" className="vd-marker-time" onClick={() => onSeek(screen.timing.start + z.start)}>{timecode(screen.timing.start + z.start)}</button>
                  <span className="vd-zoom-len">{t('video.inspector.for-seconds-s', { seconds: Math.round((z.end - z.start) * 10) / 10 })}</span>
                  <Select value={String(z.level)} aria-label={t('video.inspector.how-close')} onChange={(e) => edit(t('common.zoom'), (d) => updateZoom(d, screen.id, i, { level: Number(e.target.value) }))}>
                    {[...new Set([...levels, z.level])].sort((a, b) => a - b).map((l) => <option key={l} value={String(l)}>{t('video.inspector.level-times', { level: l })}</option>)}
                  </Select>
                  <Button icon="trash" title={t('video.inspector.remove-this-zoom')} onClick={() => edit(t('video.inspector.remove-zoom'), (d) => updateZoom(d, screen.id, i, null))} />
                </div>
              ))}
              <Button icon="close" label={t('video.inspector.take-zoom')} className="vd-zoom-off" onClick={() => edit(t('video.inspector.take-zoom'), (d) => setZooms(d, screen.id, []))} />
            </>
          ) : (
            <>
              <div className="vd-prop-note">{(pointer.clicks || []).length ? t('video.inspector.zoom-clicks-follow') : t('video.inspector.no-clicks-recorded')}</div>
              <Button icon="zoomIn" label={t('video.zoom-on-clicks')} className="vd-zoom-on" disabled={!(pointer.clicks || []).length} onClick={() => edit(t('video.zoom-on-clicks'), (d) => applyAutoZoom(d, screen.id))} />
            </>
          )}
        </section>
      ) : null}
    </>
  );
}

const HIGHLIGHT_COLOURS = ['#ffd54a', '#e2445c', '#3b82f6', '#2bb673', '#ffffff', '#111111'];

/**
 * A ring or box that points at a part of the picture (S41): what it is
 * drawn as, its colour and line, how much of the rest of the frame it
 * darkens and how it comes in, and the zoom of the picture under it to it.
 * Once zoomed it is pinned to that picture, and stays on its part as the
 * picture zooms.
 */
function HighlightProps({ doc, clip, set, edit, toSource }) {
  const picture = pictureUnder(doc, clip.id);
  const pinned = clip.on ? clipById(doc, clip.on) : null;
  const kinds = HIGHLIGHT_NAMES();
  const draws = HIGHLIGHT_DRAW_NAMES();
  return (
    <section className="vd-insp-section vd-highlight-props">
      <h3>{t('video.inspector.pointing-part')}</h3>
      <Row label={t('common.shape')}>
        <Select className="vd-highlight-kind" value={clip.kind || 'ring'} onChange={(e) => set(t('common.shape'), { kind: e.target.value })}>
          {HIGHLIGHT_KINDS.map((k) => <option key={k} value={k}>{kinds[k] || k}</option>)}
        </Select>
      </Row>
      <Row label={t('common.colour')}>
        <span className="vd-swatches">
          {HIGHLIGHT_COLOURS.map((c) => (
            <button key={c} type="button" className={`vd-swatch${String(clip.color || '#ffd54a').toLowerCase() === c ? ' on' : ''}`} style={{ background: c }} aria-label={c} onClick={() => set(t('common.colour'), { color: c })} />
          ))}
        </span>
      </Row>
      <Row label={t('common.line')}>
        <Slider className="vd-highlight-line" value={clip.thickness ?? 0.006} min={0.002} max={0.02} step={0.001} onChange={(x) => set(t('common.line'), { thickness: x }, `hl-line-${clip.id}`)} format={(x) => `${Math.round(x * 1000) / 10}%`} />
      </Row>
      <Row label={t('video.inspector.darken-the-rest')}>
        <Slider className="vd-highlight-dim" value={clip.dim ?? 0} min={0} max={0.8} step={0.05} onChange={(x) => set(t('video.inspector.darken-the-rest'), { dim: x }, `hl-dim-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
      </Row>
      <Row label={t('video.inspector.comes-in')}>
        <Select className="vd-highlight-draw" value={clip.draw || 'draw'} onChange={(e) => set(t('video.inspector.comes-in'), { draw: e.target.value })}>
          {HIGHLIGHT_DRAWS.map((k) => <option key={k} value={k}>{draws[k] || k}</option>)}
        </Select>
      </Row>
      <Button icon="zoomIn" label={t('video.inspector.zoom-to-this')} className="vd-highlight-zoom" disabled={!picture || !toSource} onClick={() => edit(t('video.inspector.zoom-to-this'), (d) => zoomOnHighlight(d, clip.id, toSource))} />
      {picture ? null : <div className="vd-prop-note">{t('video.inspector.no-video-clip')}</div>}
      {pinned ? (
        <>
          <div className="vd-prop-note">{t('video.inspector.stays-part-picture')}</div>
          <Button icon="close" label={t('video.inspector.stop-following-picture')} className="vd-highlight-free" onClick={() => set(t('video.inspector.stop-following-picture'), { on: undefined })} />
        </>
      ) : null}
    </section>
  );
}

/**
 * Zooms to parts of a video clip or a still (S41), each with its time: when
 * it starts and how long it lasts, how close it goes, and where across and
 * down the picture it goes to. A ring or box over the picture adds one aimed
 * at itself; one is added here on the middle at the playhead.
 */
function RegionZoomProps({ clip, edit, onSeek, local }) {
  const zooms = clip.autoZoom || [];
  const length = lengthOf(clip);
  const levels = [1.4, 1.8, 2.2, 2.6, 3];
  const change = (i, c, group) => edit(t('common.zoom'), (d) => updateZoom(d, clip.id, i, c), group);
  return (
    <section className="vd-insp-section vd-region-zoom">
      <h3>{t('video.inspector.zoom-part')}</h3>
      {zooms.map((z, i) => (
        <div key={i} className="vd-region-zoom-row" data-level={z.level}>
          <Row label={t('video.inspector.starts-at')}>
            <button type="button" className="vd-marker-time" onClick={() => onSeek(clip.timing.start + z.start)}>{timecode(clip.timing.start + z.start)}</button>
            <Seconds className="vd-zoom-start" value={z.start} max={Math.max(0, length - 0.4)} onChange={(v) => change(i, { start: v, end: Math.min(length, v + (z.end - z.start)) }, `zs-${clip.id}-${i}`)} />
          </Row>
          <Row label={t('common.length')}>
            <Seconds className="vd-zoom-length" value={z.end - z.start} min={0.4} max={Math.max(0.4, length - z.start)} onChange={(v) => change(i, { end: Math.min(length, z.start + v) }, `zl-${clip.id}-${i}`)} />
          </Row>
          <Row label={t('video.inspector.how-close')}>
            <Select className="vd-zoom-level" value={String(z.level)} aria-label={t('video.inspector.how-close')} onChange={(e) => change(i, { level: Number(e.target.value) })}>
              {[...new Set([...levels, z.level])].sort((a, b) => a - b).map((l) => <option key={l} value={String(l)}>{t('video.inspector.level-times', { level: l })}</option>)}
            </Select>
          </Row>
          <Row label={t('video.inspector.across')}>
            <Percent className="vd-zoom-x" min={0} max={100} value={z.x} onChange={(v) => change(i, { x: v }, `zx-${clip.id}-${i}`)} />
          </Row>
          <Row label={t('common.down')}>
            <Percent className="vd-zoom-y" min={0} max={100} value={z.y} onChange={(v) => change(i, { y: v }, `zy-${clip.id}-${i}`)} />
          </Row>
          <Button icon="trash" label={t('video.inspector.remove-zoom')} className="vd-zoom-remove" onClick={() => edit(t('video.inspector.remove-zoom'), (d) => updateZoom(d, clip.id, i, null))} />
        </div>
      ))}
      <Button icon="zoomIn" label={t('video.inspector.add-zoom')} className="vd-region-zoom-add" disabled={local > length - 0.5} onClick={() => edit(t('video.inspector.add-zoom'), (d) => addRegionZoom(d, clip.id, local))} />
      <div className="vd-prop-note">{t('video.inspector.across-down-picture')}</div>
    </section>
  );
}

export default function Inspector({ doc, selected, edit, onSeek, missing, kindName, renderSpoken = null, time = 0, pickPicture = null, brandLogo = null, toSource = null, textOut = null }) {
  const stored = selected.length ? clipById(doc, selected[0]) : null;
  if (!stored) return <ProjectProps doc={doc} edit={edit} onSeek={onSeek} missing={missing} />;

  // A clip that moves over time is shown as it is at the playhead (held to
  // the clip's own stretch), and a change to what moves goes into its point
  // there; a clip that stands still is shown and changed as it is.
  const local = Math.max(0, Math.min(lengthOf(stored), time - stored.timing.start));
  const clip = clipAtTime(stored, local);
  const set = (label, change, group) => edit(label, (d) => ({ ...d, patches: d.patches.map((p) => (p.id === clip.id ? changeAtTime(p, local, change) : p)) }), group);
  const sound = clip.type === 'sound' ? clip : partnersOf(doc, clip.id).find((p) => p.type === 'sound');
  const setSound = (label, change, group) => edit(label, (d) => ({ ...d, patches: d.patches.map((p) => (p.id === sound.id ? { ...p, ...change } : p)) }), group);
  const isPicture = clip.type === 'video' || clip.type === 'image';
  // A sound of its own crossfades from the sound before it on its track; a picture's sound goes with its picture.
  const soundBefore = clip.type === 'sound' && !clip.group ? previousOnLane(doc, clip.id) : null;
  const before = isPicture ? previousOnLane(doc, clip.id) : soundBefore?.type === 'sound' && !soundBefore.group ? soundBefore : null;
  const crop = clip.crop || { x: 0, y: 0, w: 1, h: 1 };
  const setCrop = (side, v) => {
    const c = { left: crop.x, top: crop.y, right: 1 - crop.x - crop.w, bottom: 1 - crop.y - crop.h, [side]: v };
    const next = { x: c.left, y: c.top, w: Math.max(0.05, 1 - c.left - c.right), h: Math.max(0.05, 1 - c.top - c.bottom) };
    set(t('common.crop'), { crop: next.x === 0 && next.y === 0 && next.w === 1 && next.h === 1 ? null : next }, `crop-${clip.id}`);
  };

  return (
    <div className="vd-inspector">
      <div className="vd-insp-head">
        <span className={`vd-insp-kind k-${clip.type}`}><Icon name={clip.caption ? 'captions' : KIND_ICONS[clip.type] || 'file'} size={14} /></span>
        <div className="vd-insp-title">
          <strong>{clip.type === 'text' || clip.type === 'wordart' ? clip.text || kindName(clip.type) : clip.type === 'shape' && clip.preset ? t('video.title-background') : clip.type === 'icon' ? clip.label || kindName('icon') : layerLabel(clip) || clip.name || kindName(clip.type)}</strong>
          <small>{kindName(clip.caption ? 'caption' : clip.type)}{selected.length > 1 ? `, ${t('video.inspector.count-picked', { count: selected.length })}` : ''}</small>
        </div>
      </div>

      {clip.type === 'text' ? (
        <section className="vd-insp-section">
          <h3>{t('common.words')}</h3>
          <textarea className="rw-input vd-text" dir="auto" rows={3} value={clip.text || ''} onChange={(e) => set(t('video.inspector.typing'), { text: e.target.value }, `text-${clip.id}`)} />
          <FontRow clip={clip} set={set} />
          <Row label={t('common.size')}>
            <Slider value={clip.sizeFrac || 0.04} min={0.015} max={0.14} step={0.002} onChange={(x) => set(t('common.size'), { sizeFrac: x }, `size-${clip.id}`)} format={(x) => `${Math.round(x * 1000) / 10}%`} />
          </Row>
          <Row label={t('common.bold')}>
            <input type="checkbox" checked={(clip.weight || 600) >= 700} onChange={(e) => set(t('common.bold'), { weight: e.target.checked ? 800 : 500 })} />
          </Row>
          <Row label={t('common.strikethrough')}>
            <input type="checkbox" className="vd-text-strike" checked={clip.strike === true} onChange={(e) => set(t('common.strikethrough'), { strike: e.target.checked ? true : undefined })} />
          </Row>
          <Row label={t('video.inspector.shrink-to-fit')}>
            <input type="checkbox" className="vd-text-fit" checked={clip.fit === true} onChange={(e) => set(t('video.inspector.shrink-to-fit'), { fit: e.target.checked ? true : undefined })} />
          </Row>
          <Row label={t('common.colour')}>
            <Swatches value={clip.color} onPick={(c) => set(t('common.colour'), { color: c })} />
          </Row>
        </section>
      ) : null}

      {clip.type === 'caption' ? <CaptionProps doc={doc} clip={clip} set={set} edit={edit} /> : null}

      {/* Spoken lines (D-2026-11-13-31; spoken.js): a title's or a caption's lines read aloud onto the timeline. */}
      {renderSpoken && hasSpokenLines(clip) ? renderSpoken(clip, Row) : null}

      {clip.type === 'wordart' ? (
        <section className="vd-insp-section vd-wordart-props">
          <h3>{t('common.words')}</h3>
          <textarea className="rw-input vd-text" dir="auto" rows={2} value={clip.text || ''} onChange={(e) => set(t('video.inspector.typing'), { text: e.target.value }, `text-${clip.id}`)} />
          <Row label={t('common.size')}>
            <Slider value={clip.sizeFrac || 0.09} min={0.03} max={0.3} step={0.005} onChange={(x) => set(t('common.size'), { sizeFrac: x }, `size-${clip.id}`)} format={(x) => `${Math.round(x * 1000) / 10}%`} />
          </Row>
          <Row label={t('common.style')}>
            <Select value={clip.preset || 'plain'} className="vd-wordart-style" onChange={(e) => set(t('common.style'), { preset: e.target.value })}>
              {Object.keys(WORDART_PRESETS).map((k) => <option key={k} value={k}>{WORDART_NAMES()[k] || k}</option>)}
            </Select>
          </Row>
        </section>
      ) : null}

      {clip.type === 'textblock' ? (
        <section className="vd-insp-section vd-textblock-props">
          <h3>{t('common.words')}</h3>
          <MarkedText clip={clip} set={set} />
          <Row label={t('common.list')}>
            <Select value={clip.list || 'none'} className="vd-list-kind" onChange={(e) => set(t('common.list'), { list: e.target.value })}>
              {Object.entries(LIST_NAMES()).map(([k, l]) => <option key={k} value={k}>{l}</option>)}
            </Select>
          </Row>
          <Row label={t('video.inspector.lines-one-time')}>
            <Slider value={clip.lineIn || 0} min={0} max={4} step={0.1} className="vd-line-in" onChange={(x) => set(t('video.inspector.lines-one-time'), { lineIn: x > 0 ? Math.round(x * 10) / 10 : undefined }, `linein-${clip.id}`)} format={(x) => (x > 0 ? t('video.inspector.seconds-s-apart', { seconds: Math.round(x * 10) / 10 }) : t('video.inspector.all-at-once'))} />
          </Row>
          <Row label={t('common.size')}>
            <Slider value={clip.sizeFrac || 0.035} min={0.015} max={0.14} step={0.002} onChange={(x) => set(t('common.size'), { sizeFrac: x }, `size-${clip.id}`)} format={(x) => `${Math.round(x * 1000) / 10}%`} />
          </Row>
          <Row label={t('common.align')}>
            <Select value={clip.align || 'left'} className="vd-align" onChange={(e) => set(t('common.align'), { align: e.target.value })}>
              <option value="left">{t('common.left')}</option>
              <option value="center">{t('common.centre')}</option>
              <option value="right">{t('common.right')}</option>
            </Select>
          </Row>
          <Row label={t('common.bold')}>
            <input type="checkbox" checked={(clip.weight || 500) >= 700} onChange={(e) => set(t('common.bold'), { weight: e.target.checked ? 800 : 500 })} />
          </Row>
          <Row label={t('common.italic')}>
            <input type="checkbox" checked={!!clip.italic} onChange={(e) => set(t('common.italic'), { italic: e.target.checked })} />
          </Row>
          <Row label={t('common.colour')}>
            <Swatches value={clip.fill?.color || clip.color} onPick={(c) => set(t('common.colour'), { color: c, fill: undefined })} />
          </Row>
        </section>
      ) : null}

      {clip.type === 'chart' ? (
        <section className="vd-insp-section vd-chart-props">
          <h3>{t('common.chart')}</h3>
          <Row label={t('common.kind')}>
            <Select value={clip.chart || 'bar'} className="vd-chart-kind" onChange={(e) => set(t('common.chart'), { chart: e.target.value })}>
              {CHART_KINDS.map((k) => <option key={k} value={k}>{CHART_NAMES()[k] || k}</option>)}
            </Select>
          </Row>
          <ChartNumbers key={clip.id} clip={clip} set={set} />
          {(() => {
            // What each kind of chart can show; a line's values are off until asked for, as the engine has it.
            const round = clip.chart === 'pie' || clip.chart === 'donut';
            const lined = clip.chart === 'line' || clip.chart === 'area';
            const shows = round ? [['showLegend', t('video.inspector.legend')], ['showValues', t('common.values')]] : [['showLabels', t('common.labels')], ['showValues', t('common.values')], ['showGrid', t('common.gridlines')]];
            return shows.map(([key, label]) => (
              <Row key={key} label={label}>
                <input type="checkbox" className={`vd-chart-${key}`} checked={key === 'showValues' && lined ? clip[key] === true : clip[key] !== false} onChange={(e) => set(label, { [key]: e.target.checked })} />
              </Row>
            ));
          })()}
        </section>
      ) : null}

      {clip.type === 'qr' ? (
        <section className="vd-insp-section vd-qr-props">
          <h3>{t('common.qr-code')}</h3>
          <Row label={t('qrcode.text-web-address')}>
            <input className="rw-input vd-qr-data" dir="auto" placeholder={t('video.type-web-address')} value={clip.data || ''} onChange={(e) => set(t('common.qr-code'), { data: e.target.value }, `qr-${clip.id}`)} />
          </Row>
        </section>
      ) : null}

      {OVERLAY_KINDS.includes(clip.type) ? (
        <section className="vd-insp-section vd-overlay-props">
          <h3>{kindName(clip.type)}</h3>
          {clip.type === 'adjust' ? (
            <>
              <Row label={t('image.layers-panel.look')}>
                <Select value={clip.preset || 'none'} className="vd-look" onChange={(e) => set(t('image.layers-panel.look'), { preset: e.target.value, adjust: undefined })}>
                  {Object.keys(ADJUST_PRESETS).map((k) => <option key={k} value={k}>{ADJUST_NAMES()[k] || k}</option>)}
                </Select>
              </Row>
              <LookPlace doc={doc} clip={clip} set={set} />
              {ADJUST_SLIDERS().map(([key, label, min, max, step]) => {
                const base = ADJUST_PRESETS[clip.preset]?.adjust?.[key] ?? 0;
                return (
                  <Row key={key} label={label}>
                    <Slider className={`vd-adjust-${key}`} value={clip.adjust?.[key] ?? base} min={min} max={max} step={step} onChange={(x) => set(label, { adjust: { ...(clip.adjust || {}), [key]: x } }, `adjust-${key}-${clip.id}`)} format={(x) => adjustValue(key, x)} />
                  </Row>
                );
              })}
              <div className="vd-prop-note">{clip.on ? t('video.inspector.look-one-clip') : lookInBox(clip) ? t('video.inspector.look-box-changes') : t('video.look-changes-colour')}</div>
            </>
          ) : null}
          {clip.type === 'outro' ? <OutroProps clip={clip} set={set} pickPicture={pickPicture} brandLogo={brandLogo} /> : null}
          {clip.type === 'edges' ? (
            <>
              <Row label={t('video.inspector.fade-length')}>
                <Seconds className="vd-edge-seconds" value={clip.seconds ?? 0.45} min={0.1} onChange={(v) => set(t('video.inspector.fade-length'), { seconds: Math.max(0.1, v) }, `edge-${clip.id}`)} />
              </Row>
              <div className="vd-prop-note">{t('video.inspector.picture-comes-black')}</div>
            </>
          ) : null}
          {clip.type === 'progress' ? <ProgressProps clip={clip} set={set} /> : null}
          <Row label={t('common.opacity')}>
            <Slider value={clip.opacity ?? 1} min={0} max={1} step={0.05} onChange={(x) => set(t('common.opacity'), { opacity: x }, `op-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
          </Row>
        </section>
      ) : null}

      {clip.type === 'shape' || clip.type === 'icon' ? (
        <section className="vd-insp-section vd-graphic-colour">
          <h3>{clip.type === 'shape' && clip.preset ? t('common.background') : t('common.colour')}</h3>
          <Row label={t('common.colour')}>
            <Swatches value={clip.color} onPick={(c) => set(t('common.colour'), { color: c })} />
          </Row>
        </section>
      ) : null}

      {isPicture ? (
        <section className="vd-insp-section">
          <h3>{t('common.picture')}</h3>
          <Row label={t('common.fit')}>
            <Select value={clip.fit || 'cover'} onChange={(e) => set(t('common.fit'), { fit: e.target.value })}>
              <option value="cover">{t('video.inspector.fill-the-frame')}</option>
              <option value="contain">{t('video.inspector.fit-inside-black')}</option>
              <option value="blur">{t('video.inspector.fit-inside-blurred')}</option>
            </Select>
          </Row>
          {fillsWhole(clip) ? <FocusProps doc={doc} clip={clip} set={set} /> : null}
          <Row label={t('common.rotate')}>
            <Button icon="rotate" title={t('common.rotate-left-2')} className="flip-x" onClick={() => set(t('common.rotate'), { turn: (((clip.turn || 0) - 90) % 360 + 360) % 360 })} />
            <Button icon="rotate" title={t('common.rotate-right-2')} onClick={() => set(t('common.rotate'), { turn: ((clip.turn || 0) + 90) % 360 })} />
            <Button icon="flip" title={t('common.flip-horizontal-2')} pressed={!!clip.flipX} onClick={() => set(t('video.flip'), { flipX: !clip.flipX })} />
            <Button icon="flip" title={t('common.flip-vertical')} className="turn-90" pressed={!!clip.flipY} onClick={() => set(t('video.flip'), { flipY: !clip.flipY })} />
          </Row>
          {[['left', t('video.inspector.crop-left')], ['right', t('video.inspector.crop-right')], ['top', t('video.inspector.crop-top')], ['bottom', t('video.inspector.crop-bottom')]].map(([side, label]) => {
            const v = side === 'left' ? crop.x : side === 'top' ? crop.y : side === 'right' ? 1 - crop.x - crop.w : 1 - crop.y - crop.h;
            return (
              <Row key={side} label={label}>
                <Slider value={round(Math.max(0, v), 1000)} min={0} max={0.45} step={0.01} onChange={(x) => setCrop(side, x)} format={(x) => `${Math.round(x * 100)}%`} />
              </Row>
            );
          })}
        </section>
      ) : null}

      <section className="vd-insp-section">
        <h3>{t('common.timing')}</h3>
        <Row label={t('video.inspector.starts-at')}>
          <Seconds value={clip.timing.start} onChange={(v) => edit(t('video.move-clip'), (d) => moveClip(d, clip.id, { start: v }), `start-${clip.id}`)} />
        </Row>
        <Row label={t('common.length')}>
          <Seconds value={lengthOf(clip)} min={0.1} onChange={(v) => edit(t('video.trim-clip'), (d) => trimEnd(d, clip.id, clip.timing.start + v, { ripple: d.settings?.ripple !== false }), `len-${clip.id}`)} />
        </Row>
        {clip.type === 'video' || clip.type === 'sound' ? (
          <Row label={t('video.inspector.from-the-source')}>
            <span className="vd-prop-note">{t('common.from-to-to', { from: timecode(clip.offset || 0), to: timecode((clip.offset || 0) + lengthOf(clip) * speedOf(clip)) })}</span>
          </Row>
        ) : null}
        {missing?.has?.(clip.url) ? <div className="vd-warn">{t('video.inspector.clips-file-cannot', { path: clip.url })}</div> : null}
      </section>

      {['video', 'image', 'text', 'shape', 'icon', 'wordart', ...BOXED_KINDS].includes(clip.type) && !clip.caption && (clip.type !== 'adjust' || lookInBox(clip)) ? <PlacementProps clip={clip} set={set} aspect={doc.sources?.[clip.url]?.width ? doc.sources[clip.url].height / doc.sources[clip.url].width : 9 / 16} /> : null}

      {(() => {
        // A screen recording with its pointer, or the pointer itself: its look and the zoom on its clicks.
        const screen = clip.type === 'video' ? clip : clip.type === 'pointer' ? doc.patches.find((p) => p.type === 'video' && p.url === clip.screenUrl && p.timing && p.timing.start < clip.timing.end && p.timing.end > clip.timing.start && (!clip.group || p.group === clip.group)) || null : null;
        const pointer = clip.type === 'pointer' ? clip : clip.type === 'video' ? pointerOf(doc, clip.id) : null;
        return pointer ? <PointerProps doc={doc} screen={screen} pointer={pointer} edit={edit} onSeek={onSeek} textOut={textOut} /> : null;
      })()}

      {/* A zoom to a part of any picture; a screen recording with its pointer has its zooms above, with the clicks'. */}
      {isPicture && !(clip.type === 'video' && pointerOf(doc, clip.id)) ? <RegionZoomProps clip={stored} edit={edit} onSeek={onSeek} local={local} /> : null}

      {clip.type === 'highlight' ? <HighlightProps doc={doc} clip={clip} set={set} edit={edit} toSource={toSource} /> : null}

      {clip.type === 'video' && clip.fw ? <InsetProps clip={clip} set={set} aspect={doc.sources?.[clip.url]?.width ? doc.sources[clip.url].height / doc.sources[clip.url].width : 9 / 16} /> : null}

      <MotionProps stored={stored} clip={clip} time={time} local={local} set={set} edit={edit} onSeek={onSeek} />

      {/* Speed: the same stretch of the clip, faster or slower; its length on the timeline follows. */}
      {(clip.type === 'video' || clip.type === 'sound') && !clip.caption ? (
        <section className="vd-insp-section vd-speed">
          <h3>{t('video.speed')}</h3>
          <Row label={t('video.speed')}>
            <Select value={String(speedOf(clip))} className="vd-speed-select" onChange={(e) => edit(t('video.speed'), (d) => setSpeed(d, clip.id, Number(e.target.value)))}>
              {SPEEDS.map((s) => <option key={s} value={String(s)}>{`${s}×`}</option>)}
            </Select>
          </Row>
        </section>
      ) : null}

      {/* The animation in and out of any layer; for a picture, a fade is up from black and down to black as it always was. */}
      <AnimationProps doc={doc} clip={clip} set={set} />

      {before ? (
        <section className="vd-insp-section">
          <h3>{t('video.inspector.transition-in')}</h3>
          <Row label={t('common.kind')}>
            <Select value={clip.transition?.kind || 'none'} onChange={(e) => edit(t('common.transition'), (d) => setTransition(d, clip.id, { kind: e.target.value, seconds: clip.transition?.seconds || 1 }))}>
              <option value="none">{t('common.none')}</option>
              {(clip.type === 'sound' ? ['fade'] : TRANSITIONS).map((k) => <option key={k} value={k}>{transitionName(k)}</option>)}
            </Select>
          </Row>
          {clip.transition ? (
            <Row label={t('common.duration')}>
              <Seconds value={clip.transition.seconds} min={0.1} onChange={(v) => edit(t('common.transition'), (d) => setTransition(d, clip.id, { kind: clip.transition.kind, seconds: v }), `tr-${clip.id}`)} />
            </Row>
          ) : null}
        </section>
      ) : null}

      {sound ? (
        <section className="vd-insp-section">
          <h3>{t('common.sound')}</h3>
          <Row label={t('common.volume')}>
            {/* In decibels, to +12 dB for a quiet recording: 0 dB is as recorded, the far left silence. */}
            <Slider
              className="vd-volume-db"
              value={Math.max(-40, Math.min(12, gainToDb(sound.volume ?? 1)))}
              min={-40}
              max={12}
              step={0.5}
              onChange={(db) => setSound(t('common.volume'), { volume: db > -40 ? Math.min(MAX_GAIN, dbToGain(db)) : 0 }, `vol-${sound.id}`)}
              format={(db) => (db > -40 ? `${db > 0 ? '+' : ''}${db.toFixed(1)} dB` : t('video.inspector.silent'))}
            />
          </Row>
          <Row label={t('video.inspector.lower-the-rest')}>
            <input type="checkbox" className="vd-duck" checked={sound.mix === 'duck'} title={t('video.inspector.while-plays-other')} onChange={(e) => setSound(t('video.inspector.lower-the-rest'), { mix: e.target.checked ? 'duck' : 'mix' })} />
          </Row>
          <Row label={t('common.mute')}>
            <input type="checkbox" checked={!!sound.muted} onChange={(e) => setSound(t('common.mute'), { muted: e.target.checked })} />
          </Row>
          {/* One of the project's alternative voices (S40): a cut of Export hears one voice, or none. */}
          {clip.type === 'sound' ? (
            <Row label={t('video.inspector.voice-track')}>
              <span className="vd-voice-track">
                <input
                  className="rw-input vd-voice-name"
                  list={`vd-voices-${sound.id}`}
                  placeholder={t('video.inspector.none-heard-every')}
                  value={sound.voice || ''}
                  onChange={(e) => edit(t('video.inspector.voice-track'), (d) => setVoice(d, [sound.id], e.target.value), `voice-${sound.id}`)}
                />
                <datalist id={`vd-voices-${sound.id}`}>{voiceTracks(doc).map((v) => <option key={v} value={v} />)}</datalist>
                <Button className="vd-voice-lane" label={t('video.inspector.the-whole-track')} title={t('video.inspector.put-every-clip')} onClick={() => edit(t('video.inspector.voice-track'), (d) => setVoice(d, soundOnLane(d, sound.id), sound.voice || ''))} />
              </span>
            </Row>
          ) : null}
          {/* The pitch moved without the length changing; and at another speed, whether the pitch stays as recorded. */}
          <Row label={t('video.inspector.pitch')}>
            <Select value={String(Number(sound.pitch) || 0)} className="vd-pitch-select" onChange={(e) => setSound(t('video.inspector.pitch'), { pitch: Number(e.target.value) || 0 })}>
              {PITCH_STEPS.map((n) => <option key={n} value={String(n)}>{n === 0 ? t('video.inspector.as-recorded') : Math.abs(n) === 1 ? t('video.inspector.n-semitone', { n: n > 0 ? `+${n}` : String(n) }) : t('video.inspector.n-semitones', { n: n > 0 ? `+${n}` : String(n) })}</option>)}
            </Select>
          </Row>
          {speedOf(sound) !== 1 ? (
            <Row label={t('video.inspector.keep-the-pitch')}>
              <input type="checkbox" className="vd-keep-pitch" checked={sound.keepPitch !== false} title={t('video.inspector.faster-slower-voice')} onChange={(e) => setSound(t('video.inspector.keep-the-pitch'), { keepPitch: e.target.checked })} />
            </Row>
          ) : null}
          <Row label={t('video.inspector.track-volume')}>
            <Slider
              value={doc.lanes?.a?.[sound.lane || 0]?.volume ?? 1}
              min={0}
              max={1}
              step={0.01}
              onChange={(x) => edit(t('video.inspector.track-volume'), (d) => ({ ...d, lanes: { ...d.lanes, a: { ...(d.lanes?.a || {}), [sound.lane || 0]: { ...((d.lanes?.a || {})[sound.lane || 0] || {}), volume: x } } } }), `lane-vol-${sound.lane || 0}`)}
              format={(x) => `${Math.round(x * 100)}%`}
            />
          </Row>
          <Row label={t('video.fade-in')}>
            <Seconds value={sound.enter?.seconds || 0} onChange={(v) => setSound(t('video.fade-in'), { enter: { kind: 'fade', seconds: Math.max(0, v) } }, `fi-${sound.id}`)} />
          </Row>
          <Row label={t('video.fade-out')}>
            <Seconds value={sound.exit?.seconds || 0} onChange={(v) => setSound(t('video.fade-out'), { exit: { kind: 'fade', seconds: Math.max(0, v) } }, `fo-${sound.id}`)} />
          </Row>
          {(() => {
            const dur = sound.timing ? Math.max(0, sound.timing.end - sound.timing.start) : 0;
            const f = soundFades(sound.enter?.seconds || 0, sound.exit?.seconds || 0, dur);
            return f.shortened ? <p className="vd-insp-note vd-fades-note">{t('video.inspector.together-fades-longer', { a: f.fadeIn.toFixed(1), b: f.fadeOut.toFixed(1) })}</p> : null;
          })()}
        </section>
      ) : null}

    </div>
  );
}

/** An end card's words, second line, logo, background and QR code (S3, S13). The code is drawn only once an address is typed. */
function OutroProps({ clip, set, pickPicture, brandLogo }) {
  const choose = async () => {
    const url = pickPicture ? await pickPicture() : null;
    if (url) set(t('common.logo'), { logo: url });
  };
  return (
    <>
      <textarea className="rw-input vd-text vd-outro-words" dir="auto" rows={2} aria-label={t('common.words')} placeholder={t('common.your-words-here')} value={clip.text || ''} onChange={(e) => set(t('video.inspector.typing'), { text: e.target.value }, `text-${clip.id}`)} />
      <Row label={t('video.inspector.second-line')}>
        <input className="rw-input vd-outro-second" dir="auto" value={clip.subtitle || ''} onChange={(e) => set(t('video.inspector.second-line'), { subtitle: e.target.value || undefined }, `second-${clip.id}`)} />
      </Row>
      <Row label={t('common.logo')}>
        {clip.logo ? <span className="vd-prop-note vd-outro-logo-name" title={clip.logo}>{clip.logo.split(/[\\/]/).pop()}</span> : null}
        {brandLogo && clip.logo !== brandLogo ? <Button label={t('video.inspector.brand-kit-logo')} className="vd-outro-brand-logo" onClick={() => set(t('common.logo'), { logo: brandLogo })} /> : null}
        {pickPicture ? <Button icon="image" label={clip.logo ? undefined : t('video.choose-the-logo')} title={t('video.choose-the-logo')} className="vd-outro-logo" onClick={choose} /> : null}
        {clip.logo ? <Button icon="close" title={t('common.no-logo')} className="vd-outro-no-logo" onClick={() => set(t('common.logo'), { logo: undefined })} /> : null}
      </Row>
      <Row label={t('common.background')}>
        <Swatches value={clip.background} onPick={(c) => set(t('common.background'), { background: c })} />
        <Button label={t('video.inspector.the-theme-colour')} className="vd-outro-theme" pressed={!clip.background} onClick={() => set(t('common.background'), { background: undefined })} />
      </Row>
      <Row label={t('common.qr-code')}>
        <input className="rw-input vd-outro-qr" dir="auto" placeholder={t('video.type-web-address')} value={clip.qr || ''} onChange={(e) => set(t('common.qr-code'), { qr: e.target.value || undefined }, `qr-${clip.id}`)} />
      </Row>
    </>
  );
}

/** A progress bar's colour, height and pieces (S1), and whether it keeps covering the film as it grows (S12). */
function ProgressProps({ clip, set }) {
  const pieces = { none: t('video.inspector.one-bar'), markers: t('video.inspector.piece-each-marker'), clips: t('video.inspector.piece-each-clip') };
  return (
    <>
      <Row label={t('common.colour')}>
        <Swatches value={clip.color} onPick={(c) => set(t('common.colour'), { color: c })} />
        <Button label={t('common.accent')} className="vd-progress-accent" pressed={!clip.color} onClick={() => set(t('common.colour'), { color: undefined })} />
      </Row>
      <Row label={t('common.height')}>
        <Slider value={clip.height || 0.004} min={0.002} max={0.03} step={0.001} className="vd-progress-height" onChange={(x) => set(t('common.height'), { height: x }, `height-${clip.id}`)} format={(x) => `${Math.round(x * 1000) / 10}%`} />
      </Row>
      <Row label={t('video.inspector.in-pieces')}>
        <Select value={clip.segments || 'none'} className="vd-progress-segments" onChange={(e) => set(t('video.inspector.in-pieces'), { segments: e.target.value === 'none' ? undefined : e.target.value })}>
          {Object.entries(pieces).map(([k, l]) => <option key={k} value={k}>{l}</option>)}
        </Select>
      </Row>
      <div className="vd-prop-note">{clip.whole ? t('video.inspector.bar-covers-whole') : t('video.inspector.bar-fills-clip')}</div>
    </>
  );
}

/**
 * A paragraph's or a list's words, with part of a line made bold or the
 * accent colour (S11): the words picked in the box are marked with ** or ==,
 * which may be typed too; the marks do not show in the film.
 */
function MarkedText({ clip, set }) {
  const area = React.useRef(null);
  const mark = (kind, label) => {
    const el = area.current;
    if (!el) return;
    const out = toggleMark(clip.text || '', el.selectionStart, el.selectionEnd, kind);
    if (out.text === (clip.text || '')) { el.focus(); return; }
    set(label, { text: out.text });
    // The same words stay picked once the box has the new text.
    requestAnimationFrame(() => { if (area.current) { area.current.focus(); area.current.setSelectionRange(out.start, out.end); } });
  };
  return (
    <>
      <textarea ref={area} className="rw-input vd-text" dir="auto" rows={5} value={clip.text || ''} onChange={(e) => set(t('video.inspector.typing'), { text: e.target.value }, `text-${clip.id}`)} />
      <div className="vd-mark-row">
        <Button icon="bold" label={t('video.inspector.bold-words-picked')} className="vd-mark-bold" onMouseDown={(e) => e.preventDefault()} onClick={() => mark('bold', t('video.inspector.bold-words-picked'))} />
        <Button icon="highlighter" label={t('video.inspector.colour-words-picked')} className="vd-mark-colour" onMouseDown={(e) => e.preventDefault()} onClick={() => mark('colour', t('video.inspector.colour-words-picked'))} />
      </div>
      <div className="vd-prop-note">{t('video.inspector.pick-words-box')}</div>
    </>
  );
}

/** A caption's words and look (S17): typed or pasted, revealed one of five ways, split into a caption a line. */
/**
 * The face a title's or a caption's words are written in (S37): the usual
 * one, or one of the faces offered, Urdu's Nastaliq among them. A face this
 * computer lacks is still kept, and the properties say so.
 */
function FontRow({ clip, set }) {
  const family = String(clip.fontFamily || '');
  // Looked for again whenever a face arrives, so the line goes as soon as the font is there (B290).
  const [faces, setFaces] = React.useState(0);
  React.useEffect(() => onFacesChanged(() => setFaces((n) => n + 1)), []);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const here = React.useMemo(() => fontHere(family, canvasMeasure()), [family, faces]);
  const list = family && !TEXT_FONTS.includes(family) ? [...TEXT_FONTS, family] : TEXT_FONTS;
  return (
    <>
      <Row label={t('common.font')}>
        <Select value={family} className="vd-text-font" onChange={(e) => set(t('common.font'), { fontFamily: e.target.value || undefined })}>
          <option value="">{t('video.inspector.films-usual-face')}</option>
          {list.map((f) => <option key={f} value={f} style={{ fontFamily: `"${f}"` }}>{f}</option>)}
        </Select>
      </Row>
      {here ? null : <div className="vd-warn vd-text-font-missing">{t('video.inspector.font-not-computer', { font: family })}</div>}
    </>
  );
}

function CaptionProps({ doc, clip, set, edit }) {
  const reveals = { type: t('video.inspector.typewriter'), word: t('video.inspector.word-by-word'), line: t('video.inspector.line-by-line'), karaoke: t('video.inspector.karaoke'), all: t('video.inspector.all-at-once') };
  const positions = { bottom: t('common.bottom'), middle: t('common.middle') };
  const styles = { box: t('video.inspector.on-a-panel'), bare: t('video.inspector.words-alone') };
  const colours = { text: t('video.inspector.text-colour'), accent: t('common.accent'), dim: t('video.inspector.dim'), '#ffffff': t('common.white'), '#000000': t('common.black') };
  const lines = captionSegments(clip.text).length;
  return (
    <section className="vd-insp-section vd-caption-props">
      <h3>{t('common.words')}</h3>
      <textarea className="rw-input vd-text vd-caption-text" dir="auto" rows={4} value={clip.text || ''} onChange={(e) => { const words = e.target.value; edit(t('video.inspector.typing'), (d) => setCaptionText(d, clip.id, words), `text-${clip.id}`); }} />
      <FontRow clip={clip} set={set} />
      <Row label={t('pictures.reveal')}>
        <Select value={clip.reveal || 'type'} className="vd-caption-reveal" onChange={(e) => set(t('pictures.reveal'), { reveal: e.target.value })}>
          {CAPTION_REVEALS.map((k) => <option key={k} value={k}>{reveals[k]}</option>)}
        </Select>
      </Row>
      <Row label={t('common.position')}>
        <Select value={clip.position || 'bottom'} className="vd-caption-position" onChange={(e) => set(t('common.position'), { position: e.target.value })}>
          {CAPTION_POSITIONS.map((k) => <option key={k} value={k}>{positions[k]}</option>)}
        </Select>
      </Row>
      <Row label={t('common.style')}>
        <Select value={clip.style || 'box'} className="vd-caption-style" onChange={(e) => set(t('common.style'), { style: e.target.value })}>
          {CAPTION_STYLES.map((k) => <option key={k} value={k}>{styles[k]}</option>)}
        </Select>
      </Row>
      <Row label={t('common.colour')}>
        <Select value={CAPTION_COLOURS.includes(clip.color) ? clip.color : 'text'} className="vd-caption-colour" onChange={(e) => set(t('common.colour'), { color: e.target.value })}>
          {CAPTION_COLOURS.map((k) => <option key={k} value={k}>{colours[k]}</option>)}
        </Select>
      </Row>
      <Row label={t('common.size')}>
        <Slider value={clip.sizeScale || 1} min={0.6} max={2} step={0.05} className="vd-caption-size" onChange={(x) => set(t('common.size'), { sizeScale: x }, `size-${clip.id}`)} format={(x) => `${Math.round(x * 100)}%`} />
      </Row>
      <Row label={t('video.inspector.typing-speed')}>
        <Slider value={captionSpeed(doc)} min={CAPTION_SPEED.min} max={CAPTION_SPEED.max} step={1} className="vd-caption-speed" onChange={(x) => edit(t('video.inspector.typing-speed'), (d) => setCaptionSpeed(d, x), 'caption-speed')} format={(x) => t('video.inspector.count-letters-second', { count: Math.round(x) })} />
      </Row>
      <div className="vd-prop-note">{t('video.inspector.every-caption-film')}</div>
      <Row label="">
        <Button icon="scissors" label={t('video.inspector.split-into-lines')} className="vd-caption-split" disabled={lines < 2} title={lines < 2 ? t('video.inspector.one-line-nothing') : t('video.inspector.one-caption-line')} onClick={() => edit(t('video.inspector.split-into-lines'), (d) => splitCaption(d, clip.id).doc)} />
      </Row>
    </section>
  );
}

function Swatches({ value, onPick }) {
  return (
    <span className="vd-swatches">
      {COLOURS.map((c) => (
        <button key={c} type="button" className={`vd-swatch${String(value).toLowerCase() === c ? ' on' : ''}`} style={{ background: c }} aria-label={c} onClick={() => onPick(c)} />
      ))}
    </span>
  );
}

/** The project's own settings, markers and sources. */
function ProjectProps({ doc, edit, onSeek, missing }) {
  const sources = Object.entries(doc.sources || {}).filter(([url]) => doc.patches.some((p) => p.url === url));
  return (
    <div className="vd-inspector">
      <div className="vd-insp-head">
        <span className="vd-insp-kind k-project"><Icon name="video" size={14} /></span>
        <div className="vd-insp-title">
          <strong>{t('video.project')}</strong>
          <small>{t('video.inspector.pick-clip-see')}</small>
        </div>
      </div>
      <section className="vd-insp-section">
        <h3>{t('common.settings')}</h3>
        <Row label={t('common.frame')}>
          <Select value={doc.options.aspect} onChange={(e) => edit(t('common.frame'), (d) => composeIntro({ ...d, options: { ...d.options, aspect: e.target.value } }))}>
            <option value="landscape">{t('video.inspector.landscape-16-9')}</option>
            <option value="vertical">{t('video.inspector.vertical-9-16')}</option>
            <option value="square">{t('video.inspector.square-1-1')}</option>
          </Select>
        </Row>
        <Row label={t('video.inspector.a-still-lasts')}>
          <Seconds value={doc.settings?.stillSeconds ?? 5} min={0.5} step={0.5} onChange={(v) => edit(t('common.settings'), (d) => ({ ...d, settings: { ...d.settings, stillSeconds: Math.max(0.5, v) } }))} />
        </Row>
        <Row label={t('video.ripple')}>
          <input type="checkbox" checked={doc.settings?.ripple !== false} onChange={(e) => edit(t('common.settings'), (d) => ({ ...d, settings: { ...d.settings, ripple: e.target.checked } }))} />
        </Row>
        <Row label={t('video.snapping')}>
          <input type="checkbox" checked={doc.settings?.snap !== false} onChange={(e) => edit(t('common.settings'), (d) => ({ ...d, settings: { ...d.settings, snap: e.target.checked } }))} />
        </Row>
      </section>
      <section className="vd-insp-section">
        <h3>{t('video.markers')}</h3>
        {(doc.markers || []).length ? (
          (doc.markers || []).map((m) => (
            <div key={m.id} className="vd-marker-row">
              <button type="button" className="vd-marker-time" onClick={() => onSeek(m.t)}>{timecode(m.t)}</button>
              <input className="rw-input" value={m.name} placeholder={t('video.inspector.marker-name')} onChange={(e) => edit(t('video.inspector.rename-marker'), (d) => updateMarker(d, m.id, { name: e.target.value }), `marker-${m.id}`)} />
              <Button icon="trash" title={t('video.inspector.remove-marker')} onClick={() => edit(t('video.inspector.remove-marker'), (d) => removeMarker(d, m.id))} />
            </div>
          ))
        ) : (
          <div className="vd-prop-note">{t('video.inspector.add-marker-playhead')}</div>
        )}
      </section>
      <section className="vd-insp-section">
        <h3>{t('common.sources')}</h3>
        {sources.length ? (
          sources.map(([url, s]) => (
            <div key={url} className={`vd-source${missing?.has?.(url) ? ' missing' : ''}`} title={url}>
              <Icon name={s.kind === 'image' ? 'picture' : s.kind === 'audio' ? 'volume' : 'video'} size={13} />
              <span className="vd-source-name">{s.name || url}</span>
              <span className="vd-source-len">{s.duration ? timecode(s.duration) : ''}</span>
            </div>
          ))
        ) : (
          <div className="vd-prop-note">{t('video.inspector.nothing-timeline-yet')}</div>
        )}
      </section>
    </div>
  );
}
