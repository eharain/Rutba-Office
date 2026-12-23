// The Live panel (A3): a bar across the top with the streams and the one Go
// live button, which stays in its place and becomes End broadcast; On air
// large with the scenes under it; a click on a scene puts it On air, or In
// Next (once Preview first), a smaller Next left of On air, and Take (Space)
// sends it on air. Auto is one menu.
//
// S18 points 21 and 22: the row over the scenes says in one choice where a
// click on a scene goes, and keeps how it goes (the transition, Auto) apart at
// its right; Keep a copy and its shape sit together in the bottom bar.
//
// The bar is the window's (live-bar.js, kept going while Set up is open, or the
// broadcast would end with the panel) and only shown here.

import React, { useLayoutEffect, useRef, useState } from 'react';
import { Button, Icon, Menu, t } from '@rutba/office-ui';
import { ROTATE_EVERY } from '@rutba/studio/stack';
import { Frame, Seg } from './parts.js';
import { SceneStrip, PickRow } from './scene-strip.js';
import { BottomBar } from './bottom-bar.js';
import { clock, PictureStrip, PictureButton } from './shared.js';
import { Toggle } from './toggle.js';
import { noCopyText } from './guests.js';
import { FlipStrip } from './flip-strip.js';
import { SpokenStrip, TypedSpeech } from './spoken-run.js';
import { useSceneRoom } from './scene-room.js';
import { WhereToGo } from '../apps/broadcast/live-dialog.js';

const AUTO_LABEL = (auto, every) => (auto === 'follow' ? t('studio.live-panel.auto-follow-speaker') : auto === 'rotate' ? t('studio.live-panel.auto-rotate-every', { n: every }) : t('studio.live-panel.auto-off'));

/**
 * The Live panel. With no stream yet it is the bar and the question where to go
 * live (S59); the picture, its scenes and its sound come with the first stream.
 * @param {{ s: object }} p  the studio (window.js)
 */
export function LivePanel({ s }) {
  if (!s.whereTo) return <LiveRoom s={s} />;
  return (
    <div className="st-panel" data-panel="live">
      {s.savedBand}
      <LiveBarSlot host={s.liveBarHost} />
      <WhereToGo platforms={s.whereTo.platforms} onPick={s.whereTo.pick} onLater={s.whereTo.later} />
    </div>
  );
}

/** The strip across the top: where it goes, and the one button. */
function LiveBarSlot({ host }) {
  const ref = useRef(null);
  useLayoutEffect(() => {
    if (host && host.parentNode !== ref.current) ref.current.appendChild(host);
  }, [host]);
  return <div ref={ref} className="st-livebar" />;
}

function LiveRoom({ s }) {
  const [autoMenu, setAutoMenu] = useState(null);
  const { stack, holding, live, airNow } = s;
  // The pictures have their labels, 23 px with the gap, only side by side.
  const { stage, area, room } = useSceneRoom({ label: holding ? 23 : 0, head: true });
  const autoItems = [
    { label: t('common.off'), checked: stack.auto === 'off', run: () => s.setAuto('off') },
    { label: t('studio.follow-the-speaker'), checked: stack.auto === 'follow', run: s.startFollow },
    ...ROTATE_EVERY.map((n) => ({ label: t('studio.live-panel.rotate-every-n', { n }), checked: stack.auto === 'rotate' && stack.rotate.every === n, run: () => s.startRotate(n) })),
  ];
  // "On air" is said only when it is true (B153): until a stream is live, the picture is showing.
  const onAirLabel = airNow ? t('studio.live-panel.on-air') : t('studio.showing');
  const transition = <Seg value={stack.transition} options={[['cut', t('common.cut')], ['fade', t('common.fade')]]} label={t('common.transition')} className="st-transition" onChange={(v) => s.changeStack((st) => ({ ...st, transition: v }))} />;
  return (
    <div className="st-panel" data-panel="live">
      {s.savedBand}
      <LiveBarSlot host={s.liveBarHost} />
      <div ref={stage} className="st-stage" data-room={room.level} data-tight={room.tight ? '1' : undefined}>
        <div className={`st-share${holding ? ' duo' : ''}`}>
          {holding ? (
            <>
              <div className="st-pane st-next-pane">
                <span className="st-pane-label">{t('common.next')}</span>
                <div className="st-pane-frame"><Frame canvas={s.canvases.next} className="st-next" label={t('common.next')} /></div>
              </div>
              <div className="st-take">
                <button type="button" className="st-act primary st-take-btn" data-tip={t('studio.live-panel.take-send-next')} onClick={() => s.take(stack.transition)}><Icon name="chevronRight" size={16} />{t('studio.live-panel.take')}</button>
                <kbd>{t('common.space')}</kbd>
                {transition}
              </div>
            </>
          ) : null}
          <div className={`st-pane on-air${airNow ? '' : ' showing'}`}>
            <span className="st-pane-label"><i />{onAirLabel}</span>
            <div className="st-pane-frame">
              <Frame canvas={s.canvases.air} className={`st-air${airNow ? ' live' : ''}`} label={onAirLabel}>
                {airNow ? <span className="st-live-badge" data-phase={s.livePhase}><i />{t('studio.live')} {clock(s.liveFor)}</span> : null}
                {s.overlayShared}
              </Frame>
            </div>
          </div>
        </div>
        {/* The strip that flips a web page sits here, under On air. */}
        <div className="st-flip-slot"><FlipStrip stack={s.airStack} web={s.media.web} /></div>
        <div className="st-under-frame">
          <SpokenStrip s={s} />
          <TypedSpeech s={s} />
          <div ref={area} className="st-scenes-area">
            <div className="st-scenes-head">
              <span className="st-scenes-label">{t('common.scenes')}</span>
              <span className="st-click-to">
                <span className="st-click-label">{t('studio.live-panel.click-puts')}</span>
                {/* A click on the group itself, as the window checks give, turns it the other way. */}
                <span className="st-preview-btn" data-on={stack.previewFirst ? '1' : '0'} onClick={(e) => { if (e.target === e.currentTarget) s.togglePreview(); }}>
                  <Seg value={stack.previewFirst ? 'next' : 'air'} options={[['air', t('studio.live-panel.on-air')], ['next', t('studio.live-panel.in-next')]]} label={t('studio.live-panel.click-scene-puts')} className="st-click-seg" onChange={(v) => { if ((v === 'next') !== Boolean(stack.previewFirst)) s.togglePreview(); }} />
                </span>
                <span className="st-scenes-hint">{t('studio.live-panel.keys-1-9')}</span>
              </span>
              <span className="st-dock-gap" />
              {!holding ? transition : null}
              <Button label={AUTO_LABEL(stack.auto, stack.rotate.every)} dropdown className={`st-auto${stack.auto !== 'off' ? ' on' : ''}`} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setAutoMenu({ x: r.left, y: r.top - 8 - autoItems.length * 32 }); }} />
            </div>
            <SceneStrip s={s} />
          </div>
          <PickRow s={s} />
          <PictureStrip s={s} />
        </div>
      </div>
      <BottomBar s={s}>
        <span className={`st-copy-group${s.settings.liveCopy && !s.noCopy ? ' on' : ''}`}>
          <Toggle on={s.settings.liveCopy && !s.noCopy} label={t('studio.live-panel.keep-a-copy')} disabled={live || s.noCopy} className="st-keep-copy" onChange={(v) => s.change({ liveCopy: v })} />
          {s.settings.liveCopy && !s.noCopy ? <Seg value={s.settings.liveCopyShape} options={[['wide', t('common.wide')], ['tall', t('common.tall')]]} label={t('studio.live-panel.shape-copy')} className="st-copy-shape" disabled={live} onChange={(v) => s.change({ liveCopyShape: v })} /> : null}
        </span>
        {s.noCopy ? <span className="st-no-copy" role="note">{noCopyText()}</span> : null}
        <PictureButton s={s} />
      </BottomBar>
      {autoMenu ? <Menu x={autoMenu.x} y={Math.max(40, autoMenu.y)} items={autoItems} onClose={() => setAutoMenu(null)} /> : null}
    </div>
  );
}
