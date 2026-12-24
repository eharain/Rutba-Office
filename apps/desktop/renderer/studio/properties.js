// Arrange's right column (A5): the selected source's place, size and shape, its
// crop and mirror, and what is its own: a camera's device, a title's words, a
// picture's file, a sound's level. With nothing selected, Live's Back soon and
// Auto, or how to begin.

import React, { useEffect, useState } from 'react';
import { Button, Field, Icon, Input, Select, basename, t } from '@rutba/office-ui';
import { Seg } from './parts.js';
import { Toggle } from './toggle.js';
import { KIND_ICON, itemName, kindName } from './list.js';
import { SpokenTitleProps } from './spoken-run.js';
import { WebListProps } from './web-list-props.js';

// Each Place, a small box in the frame as it would sit.
const PLACE_BOX = {
  fill: [0, 0, 100, 100], centre: [20, 20, 60, 60], left: [0, 0, 50, 100], right: [50, 0, 50, 100],
  tl: [4, 6, 34, 34], tr: [62, 6, 34, 34], bl: [4, 60, 34, 34], br: [62, 60, 34, 34],
};
const placeName = (p) => ({ fill: t('common.fill'), centre: t('common.centre'), left: t('studio.properties.left-side'), right: t('studio.properties.right-side'), tl: t('common.top-left'), tr: t('common.top-right'), bl: t('common.bottom-left'), br: t('common.bottom-right') }[p] || p);

/** A number field in percent of the frame: typed as a person types, applied when it is a number. */
function Percent({ label, value, onChange, className, disabled = false }) {
  const [text, setText] = useState(String(Math.round(value * 1000) / 10));
  useEffect(() => { setText(String(Math.round(value * 1000) / 10)); }, [value]);
  return (
    <Field label={label}>
      {/* The unit beside the number, not in the label, so 50 reads as half the frame (S18 point 9). */}
      <span className="st-percent">
        <Input className={`rw-input ${className}`} inputMode="decimal" value={text} disabled={disabled} aria-label={t('studio.properties.label-percent-frame', { label })} onChange={(e) => {
          setText(e.target.value);
          const n = Number(e.target.value);
          if (e.target.value.trim() !== '' && Number.isFinite(n)) onChange(n / 100);
        }} />
        <span className="st-unit" aria-hidden="true">%</span>
      </span>
    </Field>
  );
}

function SoundProps({ s, sound }) {
  const { barAct } = s;
  return (
    <div className="st-bar" role="group" aria-label={kindName(sound.kind)} data-kind={sound.kind}>
      {/* On and off is the button in the list, the one place for it (S59); here a microphone is let go for other programs. */}
      {sound.kind === 'mic' ? <div className="st-col-actions">
        <Button icon={sound.live ? 'stop' : 'play'} label={sound.live ? t('common.stop') : t('common.start')} className="st-bar-run" onClick={() => barAct.sound({ live: !sound.live })} />
      </div> : null}
      <Field label={t('studio.level')}>
        <input type="range" className="st-level" min={0} max={2} step={0.05} value={sound.gain} aria-label={t('studio.level')} data-tip={`${Math.round(sound.gain * 100)}%`} onChange={(e) => barAct.sound({ gain: Number(e.target.value) })} />
      </Field>
    </div>
  );
}

export function ItemProps({ s, item, exact, setExact }) {
  const { barAct, clipping } = s;
  const capture = ['screen', 'window', 'camera'].includes(item.kind);
  const shapes = [['rect', t('common.rectangle')], ['rounded', t('common.rounded')], ['circle', t('common.circle')]];
  // With Tall shown, all of these are the tall picture's own (B185); a source that is not in it has none to change.
  const shown = s.inFrame(item);
  const off = !shown;
  const box = (shown || item).box;
  const size = s.media.sizeOf(item);
  return (
    <div className="st-bar" role="group" aria-label={itemName(item)} data-kind={item.kind}>
      <Field label={t('studio.properties.place')}>
        <div className="st-places" role="group" aria-label={t('studio.properties.place')}>
          {Object.entries(PLACE_BOX).map(([p, [x, y, w, h]]) => (
            <button key={p} type="button" className={`st-place st-place-${p}`} data-tip={placeName(p)} aria-label={placeName(p)} disabled={off} onClick={() => barAct.place(p)}><i style={{ left: `${x}%`, top: `${y}%`, width: `${w}%`, height: `${h}%` }} /></button>
          ))}
        </div>
      </Field>
      <button type="button" className="st-link st-exact" aria-expanded={exact} onClick={() => setExact(!exact)}><Icon name={exact ? 'chevronDown' : 'chevronRight'} size={12} />{t('studio.properties.exact-place')}</button>
      {exact ? <div className="st-fourfields">
        <Percent label={t('common.left')} className="st-box-x" value={box.x} disabled={off} onChange={(x) => barAct.box({ x })} />
        <Percent label={t('common.top')} className="st-box-y" value={box.y} disabled={off} onChange={(y) => barAct.box({ y })} />
        <Percent label={t('common.width')} className="st-box-w" value={box.w} disabled={off} onChange={(w) => barAct.box({ w })} />
        <Percent label={t('common.height')} className="st-box-h" value={box.h} disabled={off} onChange={(h) => barAct.box({ h })} />
      </div> : null}
      <Toggle on={item.keep} label={t('studio.properties.keep-its-shape')} className="st-keep" onChange={(keep) => s.changeStack((st) => s.withItem(st, item.id, { keep }))} />
      <Field label={t('common.shape')}>
        <Seg value={(shown || item).shape} disabled={off} options={shapes} label={t('common.shape')} className="st-shapes" onChange={barAct.shape} />
      </Field>
      <div className="st-col-actions">
        {/* One word for one job (S18 point 10): Crop, and Remove crop beside it, there before a crop is made and greyed until then. */}
        {item.kind !== 'title' ? <Button icon="crop" label={t('common.crop')} className="st-clip" pressed={clipping} disabled={off} title={t('studio.properties.crop-drag-over')} onClick={barAct.clip} /> : null}
        {item.kind !== 'title' ? <Button label={t('studio.properties.remove-crop')} className="st-whole" disabled={!shown?.crop} title={shown?.crop ? t('studio.properties.show-whole-picture') : t('studio.properties.nothing-cropped-yet')} onClick={barAct.whole} /> : null}
        {item.kind !== 'title' ? <Button icon="flip" label={t('common.mirror')} className="st-mirror-btn" pressed={item.mirror} onClick={barAct.mirror} /> : null}
      </div>
      {item.kind === 'camera' ? (
        <Field label={t('common.camera')}>
          <Select className="rw-select st-camera-select" value={item.ref || s.devices.cameras[0]?.id || ''} onChange={(e) => { const c = s.devices.cameras.find((x) => x.id === e.target.value); if (c) s.chooseSource(item, c); }}>
            {item.ref && !s.devices.cameras.some((c) => c.id === item.ref) ? <option value={item.ref} disabled>{t('studio.not-found')}</option> : null}
            {s.devices.cameras.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </Select>
        </Field>
      ) : null}
      {capture && size ? <div className="st-col-note">{t('studio.properties.picture-source-w', { w: size.w, h: size.h })}</div> : null}
      {item.kind === 'title' ? (
        <>
          <Field label={t('common.title')}><Input className="rw-input st-title" value={item.text} placeholder={t('studio.name-title')} onChange={(e) => barAct.text({ text: e.target.value })} /></Field>
          <Field label={t('studio.properties.line-under')}><Input className="rw-input st-subtitle" value={item.subtitle} placeholder={t('studio.properties.line-under')} onChange={(e) => barAct.text({ subtitle: e.target.value })} /></Field>
          {s.spoken ? <SpokenTitleProps s={s} item={item} Field={Field} /> : null}
        </>
      ) : null}
      {item.kind === 'web' ? <WebListProps key={item.id} s={s} item={item} allowLoopback={Boolean(window.__rutbaLocalPages)} /> : null}
      {item.kind === 'picture' ? <Button icon="picture" label={t('common.change-2')} className="st-change-picture" onClick={barAct.change} /> : null}
    </div>
  );
}

/** Back soon and Auto, in Live's Arrange with nothing selected (the LiveSetup artboard). */
function LiveExtras({ s }) {
  const { stack, choosePlaceholder, chooseMusic, changeStack } = s;
  return (
    <>
      <section className="st-col-section">
        <h3>{t('studio.back-soon')}<kbd>B</kbd></h3>
        {stack.placeholder ? (
          <div className="st-col-row"><span>{basename(stack.placeholder)}</span><Button label={t('studio.properties.use-words')} onClick={() => changeStack((st) => ({ ...st, placeholder: '' }))} /></div>
        ) : (
          <>
            <Field label={t('studio.properties.the-card-says')}><Input className="rw-input st-placeholder-text" value={stack.placeholderText} placeholder={t('studio.back-soon')} onChange={(e) => changeStack((st) => ({ ...st, placeholderText: e.target.value }))} /></Field>
            <Button icon="picture" label={t('common.picture-3')} onClick={choosePlaceholder} />
          </>
        )}
        <div className="st-col-row"><span>{stack.music ? basename(stack.music) : t('studio.properties.music-quiet-chord')}</span>
          {stack.music ? <Button label={t('studio.properties.use-the')} onClick={() => changeStack((st) => ({ ...st, music: '' }))} /> : null}
          <Button label={t('studio.properties.music')} onClick={chooseMusic} />
        </div>
      </section>
      {s.showControl ? <section className="st-col-section">
        <h3>{t('common.auto')}</h3>
        <Seg value={stack.auto} options={[['off', t('common.off')], ['follow', t('studio.follow-the-speaker')], ['rotate', t('common.rotate')]]} label={t('common.auto')} className="st-auto-seg" onChange={(v) => { if (v === 'follow') s.startFollow(); else if (v === 'rotate') s.startRotate(stack.rotate.every); else s.setAuto('off'); }} />
      </section> : null}
      <p className="st-col-note">{t('studio.properties.sound-levels-mute')}</p>
    </>
  );
}

/** @param {{ s: object }} p  the studio (window.js) */
export function PropertiesColumn({ s }) {
  const { selItem, selSound, isLive } = s;
  // What Live has here with nothing selected, as its heading and as the button that goes there: Auto is part of Show control (S59).
  const extras = s.showControl ? t('studio.properties.back-soon-auto') : t('studio.back-soon');
  const name = selItem ? (selItem.label || itemName(selItem)) : selSound ? selSound.name : '';
  const kind = selItem?.kind || selSound?.kind;
  // Opened once, the percent boxes stay open from source to source.
  const [exact, setExact] = useState(false);
  return (
    <aside className="st-col st-props" aria-label={t('common.properties')}>
      <div className="st-col-head"><span>{isLive && !kind ? extras : t('common.properties')}</span>{kind ? <span className="st-col-name" data-tip={name}><Icon name={KIND_ICON[kind]} size={13} />{name}</span> : null}</div>
      <div className="st-col-body">
        {selSound ? <SoundProps s={s} sound={selSound} /> : selItem ? <ItemProps s={s} item={selItem} exact={exact} setExact={setExact} /> : isLive ? <LiveExtras s={s} /> : <p className="st-col-note">{t('studio.properties.select-source-list')}</p>}
        {/* Back soon and Auto are set with nothing selected; from a source, one click goes there (S18 point 25). */}
        {isLive && (selItem || selSound) ? <Button icon="picture" label={extras} className="st-to-extras" onClick={() => s.setSelected(null)} /> : null}
      </div>
    </aside>
  );
}
