// The Record panel (A2): the picture as it will be recorded, large, the scenes
// under it, the bar at the foot with Record. While recording, a red edge round
// the picture and Stop with the time. After Stop, a card over the picture with
// what was saved (end-card.js); the scenes stay under it.

import React from 'react';
import { Icon, t } from '@rutba/office-ui';
import { Frame } from './parts.js';
import { SceneStrip, PickRow } from './scene-strip.js';
import { BottomBar } from './bottom-bar.js';
import { clock, PictureStrip } from './shared.js';
import { Prompter } from './prompter.js';
import { FlipStrip } from './flip-strip.js';
import { SpokenStrip, TypedSpeech } from './spoken-run.js';
import { PointerNote } from './record-extras.js';
import { useSceneRoom } from './scene-room.js';
import { EndCard } from './end-card.js';

/** @param {{ s: object }} p  the studio (window.js) */
export function RecordPanel({ s }) {
  const { phase, recording, paused, elapsed, count } = s;
  const { stage, area, room } = useSceneRoom();
  const counting = phase === 'countdown';
  const canStop = recording || counting;
  return (
    <div className="st-panel" data-panel="record">
      {s.savedBand}
      <div ref={stage} className="st-stage" data-room={room.level} data-tight={room.tight ? '1' : undefined}>
        <Prompter s={s} />
        <div className="st-share">
          <Frame canvas={s.canvases.air} className={`st-air${recording ? ' live' : ''}${paused ? ' held' : ''}`} label={t('studio.record-panel.picture-recorded')}>
            {recording ? <span className="rec-badge st-badge"><i />{paused ? t('common.paused') : t('studio.record-panel.rec')}</span> : null}
            {counting ? <div className="rec-count" aria-live="assertive"><span key={count}>{count}</span></div> : null}
            {s.overlayShared}
            {s.ending ? <EndCard s={s} /> : null}
          </Frame>
        </div>
        <div className="st-flip-slot"><FlipStrip stack={s.airStack} web={s.media.web} /></div>
        <div className="st-under-frame">
          {phase === 'setup' ? <PointerNote s={s} /> : null}
          <SpokenStrip s={s} />
          <TypedSpeech s={s} />
          <div ref={area} className="st-scenes-area"><SceneStrip s={s} /></div>
          <PickRow s={s} />
          <PictureStrip s={s} />
        </div>
      </div>
      <BottomBar s={s}>
        {canStop ? (
          <>
            <button type="button" className={`st-bb st-pause${paused ? ' on' : ''}`} aria-pressed={paused} disabled={phase !== 'recording'} onClick={s.togglePause}><Icon name={paused ? 'play' : 'pause'} size={16} />{paused ? t('common.resume') : t('common.pause')}</button>
            <button type="button" className={`st-rec st-record on${paused ? ' held' : ''}`} aria-pressed={recording} data-tip={s.stopTip} disabled={phase === 'stopping' || phase === 'starting'} onClick={s.stop}>
              <i className="st-square" />{counting ? t('studio.record-panel.starting-in-n', { n: count }) : `${t('common.stop')} ${clock(elapsed, true)}`}
            </button>
          </>
        ) : (
          <button type="button" className="st-rec st-record rec" data-tip={s.recordTip} disabled={!s.canRecord} onClick={s.record}>
            <i className="st-dot" />{s.recordLabel}
          </button>
        )}
      </BottomBar>
    </div>
  );
}
