// Set up's left column (A5): the sources in this scene, top of the list in
// front, each a row with its picture, its name, Hide or Show and Start or
// Stop in words, and a menu; what cannot be found says so and offers Choose.
// Then the sounds, each with its level.

import React, { useEffect, useRef, useState } from 'react';
import { Button, Icon, Menu, t } from '@rutba/office-ui';
import { Meter, NameDialog } from './parts.js';
import { KIND_ICON, kindName, itemName } from './list.js';

/** A source's picture, small: live, or its still, its thumbnail, or its kind's icon. */
function Thumb({ item, media, thumb }) {
  const ref = useRef(null);
  const stream = media.streamOf(item);
  useEffect(() => {
    const v = ref.current;
    if (v && v.srcObject !== stream) { v.srcObject = stream; if (stream) v.play().catch(() => {}); }
  }, [stream]);
  if (item.kind === 'title') return <span className="st-src-pic"><Icon name="textbox" size={14} /></span>;
  if (item.kind === 'picture') return <span className="st-src-pic">{media.imageUrl(item.path) ? <img src={media.imageUrl(item.path)} alt="" draggable={false} /> : <Icon name="picture" size={14} />}</span>;
  const still = media.stillOf(item);
  return (
    <span className="st-src-pic">
      {stream ? <video ref={ref} muted playsInline autoPlay /> : still || thumb ? <img src={still || thumb} alt="" draggable={false} /> : <Icon name={KIND_ICON[item.kind]} size={14} />}
    </span>
  );
}

const size = (x) => (x?.w ? `${x.w} × ${x.h}` : '');

/** @param {{ s: object, thumbs: object }} p  the studio (window.js); the sources' thumbnails by id */
export function SourcesColumn({ s, thumbs }) {
  const { named: stack, media, selected, setSelected, act, missing } = s;
  const [menu, setMenu] = useState(null);
  const [renaming, setRenaming] = useState(null);
  const [drag, setDrag] = useState(null);
  const [over, setOver] = useState(null);
  const shown = stack.items.filter((it) => it.on);
  const hidden = stack.items.filter((it) => !it.on);
  const lost = (id) => missing.find((m) => m.id === id && m.scope === 'item') || null;

  const place = (e) => { const r = e.currentTarget.getBoundingClientRect(); return { x: r.left, y: r.bottom + 4 }; };
  const sameKind = (it) => {
    if (it.kind === 'camera') return s.devices.cameras.map((c) => ({ id: c.id, name: c.name }));
    return (s.sources || []).filter((x) => x.kind === it.kind);
  };
  const choices = (it) => {
    const list = sameKind(it);
    return list.length ? list.map((x) => ({ label: x.name, checked: x.id === it.ref, run: () => s.chooseSource(it, x) })) : [{ label: t('studio.sources-column.none-choose'), disabled: true }];
  };
  const rowMenu = (it) => [
    ...(it.kind === 'guest' && s.guests?.enabled ? [...s.guests.rowMenu(it), '-'] : []),
    ...(['screen', 'window', 'camera'].includes(it.kind) ? [
      { label: t('common.choose'), icon: KIND_ICON[it.kind], items: choices(it) },
      { label: it.live ? t('common.stop') : t('common.start'), icon: it.live ? 'stop' : 'play', run: () => act.live(it.id, !it.live) },
    ] : []),
    ...(it.kind === 'netcam' ? [
      { label: t('studio.sources-column.camera-details'), icon: 'camera', run: () => act.cameraDetails(it) },
      { label: it.live ? t('common.stop') : t('common.start'), icon: it.live ? 'stop' : 'play', run: () => act.live(it.id, !it.live) },
    ] : []),
    { label: t('common.duplicate'), icon: 'duplicate', run: () => act.copyOf(it.id) },
    { label: t('common.rename-2'), icon: 'textbox', run: () => setRenaming(it) },
    { label: t('common.remove'), icon: 'trash', disabled: s.onAirIds.includes(it.id), title: s.onAirIds.includes(it.id) ? t('studio.sources-column.air') : undefined, run: () => act.removeItem(it.id) },
  ];

  const keys = (e, it) => {
    if (e.altKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault();
      const i = stack.items.indexOf(it);
      act.move(it.id, e.key === 'ArrowUp' ? Math.max(0, i - 1) : i + 2);
    } else if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      setSelected(it.id);
    }
  };

  const row = (it, index) => {
    const miss = lost(it.id);
    const state = media.stateOf(it);
    const capture = ['screen', 'window', 'camera', 'netcam'].includes(it.kind);
    const unset = it.kind === 'window' && !it.ref;
    const err = capture && !miss ? media.errorOf(it) : null;
    const name = it.label || (it.kind === 'guest' && s.guests?.nameOf(it)) || itemName(it);
    const cls = ['st-card st-src', selected === it.id ? 'sel' : '', miss ? 'miss' : '', unset ? 'unset' : '', it.on ? '' : 'off', drag === it.id ? 'dragging' : '', over === index ? 'over-top' : ''].filter(Boolean).join(' ');
    return (
      <div key={it.id} className={cls} data-id={it.id} data-kind={it.kind} data-on={it.on ? '1' : '0'} data-state={state} data-tip={name} tabIndex={0} role="option" aria-selected={selected === it.id}
        aria-label={`${kindName(it.kind)}: ${name}${it.on ? '' : `, ${t('studio.sources-column.not-shown-2')}`}`} draggable
        onDragStart={(e) => { setDrag(it.id); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', it.id); }}
        onDragEnd={() => { setDrag(null); setOver(null); }}
        onDragOver={(e) => { e.preventDefault(); if (over !== index) setOver(index); }}
        onDrop={(e) => { e.preventDefault(); if (drag) act.move(drag, index); setDrag(null); setOver(null); }}
        onClick={() => setSelected(it.id)} onKeyDown={(e) => keys(e, it)}>
        <Thumb item={it} media={media} thumb={thumbs[it.ref]} />
        <span className="st-src-text">
          {miss ? <span className="st-src-miss">{t('studio.not-found')}</span> : null}
          <span className="st-src-name">{name}</span>
          {/* A window not chosen yet is waiting for a choice, not broken (S18 point 2). */}
          {unset ? <small className="st-src-wait">{t('studio.sources-column.chosen-first-show')}</small> : it.was ? <small>{t('studio.sources-column.was-name', { name: it.was })}</small> : it.kind === 'screen' && size(it.size) ? <small>{size(it.size)}</small> : null}
          {it.kind === 'guest' && s.guests?.enabled ? <small className="st-src-guest">{s.guests.note(it)}</small> : null}
          {capture && !miss && state === 'error' ? <small className="st-src-err">{err}</small> : capture && !miss && !unset && !it.live ? <small>{t('studio.sources-column.stopped-no-picture')}</small> : null}
          {it.kind === 'netcam' && !miss && state === 'error' && media.cams?.certificateOf?.(it) ? <button type="button" className="st-src-choose st-cam-check" onClick={(e) => { e.stopPropagation(); act.cameraDetails(it); }}>{t('studio.sources-column.check-certificate')}</button> : null}
          {miss || unset ? <button type="button" className="st-src-choose" data-tip={t('studio.sources-column.choose-show')} onClick={(e) => { e.stopPropagation(); setMenu({ ...place(e), items: choices(it) }); }}>{t('common.choose')}</button> : null}
          {/* Hide or Show, Start or Stop, in words: two states, two buttons that say what they do (S18 point 1). */}
          <span className="st-src-acts">
            <button type="button" className={`st-pv-btn st-eye${it.on ? ' on' : ''}`} data-tip={it.on ? t('studio.sources-column.take-off') : t('studio.sources-column.show-frame')} aria-label={it.on ? t('studio.sources-column.take-off') : t('studio.sources-column.show-frame')} onClick={(e) => { e.stopPropagation(); act.show(it.id, !it.on); }}><Icon name={it.on ? 'eyeOff' : 'eye'} size={13} />{it.on ? t('common.hide') : t('common.show')}</button>
            {capture && !miss && !unset ? <button type="button" className={`st-pv-btn st-run${it.live ? ' stop' : ''}`} data-tip={it.live ? t('studio.sources-column.stop-picture-coming') : t('studio.sources-column.start-picture-coming')} aria-label={it.live ? t('common.stop') : t('common.start')} onClick={(e) => { e.stopPropagation(); act.live(it.id, !it.live); }}><Icon name={it.live ? 'stop' : 'play'} size={12} />{it.live ? t('common.stop') : t('common.start')}</button> : null}
          </span>
        </span>
        <button type="button" className="st-pv-btn st-more" aria-haspopup="menu" data-tip={t('common.more')} aria-label={t('common.more')} onClick={(e) => { e.stopPropagation(); setMenu({ ...place(e), items: rowMenu(it) }); }}><Icon name="more" size={14} /></button>
      </div>
    );
  };

  const soundRow = (x) => {
    const state = media.soundState(x.id);
    const err = media.soundError(x.id);
    return (
      <div key={x.id} className={`st-card st-snd${x.live ? '' : ' off'}${selected === x.id ? ' sel' : ''}`} data-id={x.id} data-kind={x.kind} data-state={state} tabIndex={0} role="option" aria-selected={selected === x.id} aria-label={`${kindName(x.kind)}: ${x.name}`} onClick={() => setSelected(x.id)} onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); setSelected(x.id); } }}>
        <Icon name={KIND_ICON[x.kind]} size={16} />
        <span className="st-snd-name" data-tip={x.name}>{x.name}</span>
        <Meter media={media} id={x.id} live={x.live && state === 'live' && !x.muted} />
        <span className="st-snd-btns">
          <button type="button" className={`st-pv-btn st-mute${x.live && state !== 'held' && !x.muted ? ' on' : ''}`} data-tip={x.muted ? t('common.unmute') : t('common.mute')} aria-label={x.muted ? t('common.unmute') : t('common.mute')} aria-pressed={x.muted} onClick={(e) => { e.stopPropagation(); act.sound(x.id, { muted: !x.muted }); }}><Icon name={x.muted ? 'micOff' : 'volume'} size={13} /></button>
          <button type="button" className={`st-pv-btn st-run${x.live ? ' stop' : ''}`} data-tip={x.live ? t('common.stop') : t('common.start')} aria-label={x.live ? t('common.stop') : t('common.start')} onClick={(e) => { e.stopPropagation(); act.sound(x.id, { live: !x.live }); }}><Icon name={x.live ? 'stop' : 'play'} size={13} /></button>
        </span>
        {err ? <div className="st-err" style={{ gridColumn: '1 / -1', padding: 0 }}>{err}</div> : null}
        {state === 'held' ? <div className="st-snd-held" role="note" style={{ gridColumn: '1 / -1' }}>{t('studio.sources-column.off-while-guests')}</div> : null}
      </div>
    );
  };

  return (
    <aside className="st-col st-sources" aria-label={t('common.sources')}>
      <div className="st-col-head">
        <span>{t('common.sources')}</span>
        <Button icon="plus" label={t('common.add')} dropdown className="st-add" onClick={(e) => setMenu({ ...place(e), items: act.addItems() })} />
      </div>
      <div className="st-list" role="listbox" aria-label={t('common.sources')}>
        {shown.map((it) => row(it, stack.items.indexOf(it)))}
        {hidden.length ? <h3>{t('studio.sources-column.not-shown')}</h3> : null}
        {hidden.map((it) => row(it, stack.items.indexOf(it)))}
        <p className="st-col-note">{t('studio.sources-column.top-list-front')}</p>
        <h3>{t('common.sound')}</h3>
        {stack.sounds.map(soundRow)}
      </div>
      {menu ? <Menu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} /> : null}
      {renaming ? <NameDialog title={t('common.rename')} label={t('common.name')} value={renaming.label || itemName(renaming)} okLabel={t('common.rename')} onOk={(name) => { act.rename(renaming.id, name); setRenaming(null); }} onClose={() => setRenaming(null)} /> : null}
    </aside>
  );
}
