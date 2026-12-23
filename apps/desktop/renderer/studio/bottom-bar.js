// The one line of sound and camera under the picture, on the Record and Live
// panels (A2, A3, S59): Microphone, Computer sound and Camera, each a button
// with its name and whether it is on, and beside the microphone and the camera
// which one it is, to choose another. Then whatever the panel puts at its right.

import React, { useState } from 'react';
import { Icon, Menu, t } from '@rutba/office-ui';
import { Meter } from './parts.js';
import { soundOn, soundTurned } from './list.js';

const at = (e) => { const r = e.currentTarget.getBoundingClientRect(); return { x: r.left, y: r.top - 4, above: true }; };

/** @param {{ s: object, children?: any }} p  `s` is the studio; children go on the right */
export function BottomBar({ s, children }) {
  const [menu, setMenu] = useState(null);
  const { named, devices, media } = s;
  const mic = named.sounds.find((x) => x.kind === 'mic') || null;
  const system = named.sounds.find((x) => x.kind === 'system') || null;
  const camera = named.items.find((x) => x.kind === 'camera') || null;
  const micLive = Boolean(mic?.live && media.soundState(mic.id) === 'live' && !mic.muted);
  const micOn = soundOn(mic);
  const systemOn = soundOn(system);
  const cameraOn = Boolean(camera) && !named.cameraOff;
  // Which one it is: the one set, or the first there is, as the source itself takes.
  const which = (source, list) => source.name || (list.find((d) => d.id === source.ref) || (source.ref ? null : list[0]))?.name || t('studio.bottom-bar.choose');
  const onOff = (on) => (on ? t('common.on') : t('common.off'));
  const open = (e, items) => { const p = at(e); setMenu({ x: p.x, y: Math.max(40, p.y - items.length * 32 - 8), items }); };

  const micItems = () => devices.mics.length
    ? devices.mics.map((m) => ({ label: m.name, checked: (mic?.ref || devices.mics[0]?.id) === m.id, run: () => s.useMic(m) }))
    : [{ label: t('studio.no-microphone-found'), disabled: true }];
  const cameraItems = () => [
    ...(devices.cameras.length ? devices.cameras.map((c) => ({ label: c.name, checked: (camera?.ref || devices.cameras[0]?.id) === c.id, run: () => s.useCamera(c) })) : [{ label: t('common.no-camera-found'), disabled: true }]),
  ];

  return (
    <div className="st-dock" role="group" aria-label={t('studio.bottom-bar.sound-and-camera')}>
      {mic ? (
        <span className="st-bb-split">
          <button type="button" className={`st-bb st-mic-mute${micOn ? ' on' : ''}${mic.muted ? ' off' : ''}`} aria-pressed={micOn} data-tip={micOn ? t('studio.bottom-bar.mute-the') : t('studio.bottom-bar.unmute-the')} onClick={() => s.act.sound(mic.id, soundTurned(mic))}>
            <Icon name={mic.muted ? 'micOff' : 'mic'} size={16} /><span>{t('common.microphone')}: {onOff(micOn)}</span>
            <Meter media={media} id={mic.id} live={micLive} />
          </button>
          <button type="button" className="st-bb st-mic-pick" aria-haspopup="menu" data-tip={t('studio.bottom-bar.choose-the')} onClick={(e) => open(e, micItems())}>
            <span className="st-bb-name">{which(mic, devices.mics)}</span><Icon name="chevronDown" size={11} />
          </button>
        </span>
      ) : null}
      {system ? (
        <button type="button" className={`st-bb st-system${systemOn ? ' on' : ''}`} aria-pressed={systemOn} data-tip={t('studio.bottom-bar.record-sound-computer')} onClick={() => s.act.sound(system.id, soundTurned(system))}>
          <Icon name="speaker" size={16} />{systemOn ? t('studio.bottom-bar.computer-sound-on') : t('studio.bottom-bar.computer-sound-off')}
        </button>
      ) : null}
      {camera ? (
        <span className="st-bb-split">
          <button type="button" className={`st-bb st-camera-toggle${cameraOn ? ' on' : ''}`} aria-pressed={cameraOn} data-tip={t('studio.bottom-bar.turn-camera-off')} onClick={s.toggleCamera}>
            <Icon name="camera" size={16} /><span>{t('common.camera')}: {onOff(cameraOn)}</span>
          </button>
          <button type="button" className="st-bb st-camera-pick" aria-haspopup="menu" data-tip={t('studio.bottom-bar.choose-the-camera')} onClick={(e) => open(e, cameraItems())}>
            <span className="st-bb-name">{which(camera, devices.cameras)}</span><Icon name="chevronDown" size={11} />
          </button>
        </span>
      ) : null}
      <span className="st-dock-gap" />
      {children}
      {menu ? <Menu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} /> : null}
    </div>
  );
}
