// What is asked before Go live, and said over the picture before it.
//
//   the setups   a new session shows the whole screen. Somebody who has saved
//                setups and arranged nothing is asked once whether they meant
//                to open one (S80).
//   the camera   the camera switch is kept in the setup, so a scene can hold a
//                camera that is not shown. That is said over the picture, with
//                the way to turn it on, and asked once at Go live (S78). The
//                line is drawn over the preview, never into the broadcast.
//
// One question stands at a time, and one answered with Go live is not put
// again: the setups until a setup has been opened, the camera until it has been
// turned on. A question closed with Esc was not answered.

import React, { useEffect, useRef, useState } from 'react';
import { Button, Dialog, Icon, t } from '@rutba/office-ui';

/** The camera a scene shows that is left out because the camera is switched off, or null. */
export const hiddenCamera = (stack) => (stack && stack.video === 'on' && stack.cameraOff && stack.items.find((it) => it.on && it.kind === 'camera')) || null;

/** Whether a whole screen is in the picture. */
export const showsScreen = (stack) => Boolean(stack && stack.video === 'on' && stack.items.some((it) => it.on && it.kind === 'screen'));

/**
 * What is asked before going live.
 * @param {{ stack: object, setup: object|null, changed: boolean, count: number, asked: { setups?: boolean, camera?: boolean } }} p
 *   the stack that would go out, the session's setup, whether the person changed it, how many setups are saved, and what was answered already
 * @returns {'setups'|'camera'|null}
 */
export function questionBefore({ stack, setup = null, changed = false, count = 0, asked = {} }) {
  if (!asked.setups && setup && setup.clean && !setup.tools && !changed && count > 0) return 'setups';
  if (!asked.camera && hiddenCamera(stack)) return 'camera';
  return null;
}

/**
 * @param {{ stack: object, setup: object|null, changed: boolean, list: {id: string, name: string}[], sceneName?: string, openSetup: (id: string) => void, turnOn: () => void }} p
 * @returns {{ before: (go: () => void) => boolean, dialog: any }} `before` says whether it asked; `go` is called when the answer is to go live
 */
export function useBeforeLive({ stack, setup, changed, list, sceneName = '', openSetup, turnOn }) {
  const [ask, setAsk] = useState(null); // { what, go }
  const asked = useRef({});
  const saved = Boolean(setup && !setup.clean);
  const off = Boolean(stack.cameraOff);
  useEffect(() => { if (saved) asked.current.setups = false; }, [saved]);
  useEffect(() => { if (!off) asked.current.camera = false; }, [off]);

  const before = (go) => {
    const what = questionBefore({ stack, setup, changed, count: list.length, asked: asked.current });
    setAsk(what ? { what, go } : null);
    return Boolean(what);
  };
  const close = () => setAsk(null);
  const goOn = () => {
    asked.current[ask.what] = true;
    if (!before(ask.go)) ask.go();
  };

  const goButton = <Button label={t('common.go-live')} className="lv-go-anyway" onClick={goOn} />;
  const dialog = !ask ? null : ask.what === 'setups' ? (
    <Dialog title={t('studio.before-live.live-new-session')} className="lv-ask lv-ask-setups" onClose={close} actions={goButton}>
      <p className="lv-lead">{t('studio.setups-menu.new-session-saved')}{showsScreen(stack) ? ` ${t('studio.before-live.whole-screen-shown')}` : ''}</p>
      <div className="lv-ask-list" role="group" aria-label={t('studio.setups-menu.open-a-setup')}>
        <b>{t('studio.setups-menu.open-a-setup')}</b>
        {list.map((x) => <Button key={x.id} label={x.name} onClick={() => { close(); openSetup(x.id); }} />)}
      </div>
    </Dialog>
  ) : (
    <Dialog title={t('studio.before-live.live-without-camera')} className="lv-ask lv-ask-camera" onClose={close} actions={<>{goButton}<Button primary label={t('studio.before-live.turn-camera-on')} className="lv-camera-on" onClick={() => { close(); turnOn(); }} /></>}>
      <p className="lv-lead">{t('studio.before-live.scene-has-camera', { name: sceneName })}</p>
    </Dialog>
  );
  return { before, dialog };
}

/** Said over the picture while its scene has a camera and the camera is off. */
export function CameraOffNote({ stack, onTurnOn }) {
  if (!hiddenCamera(stack)) return null;
  return (
    <div className="st-camera-off" role="status">
      <Icon name="camera" size={14} /><span>{t('studio.before-live.camera-off-scene')}</span>
      <button type="button" onPointerDown={(e) => e.stopPropagation()} onKeyDown={(e) => e.stopPropagation()} onClick={onTurnOn}>{t('studio.before-live.turn-camera-on')}</button>
    </div>
  );
}

export const BEFORE_LIVE_CSS = `
.st-camera-off { position: absolute; z-index: 2; top: 10px; left: 50%; transform: translateX(-50%); display: flex; align-items: center; justify-content: center; flex-wrap: wrap; gap: 4px 8px; width: max-content; max-width: 62%; box-sizing: border-box; padding: 5px 10px; border-radius: 8px; background: rgba(10,12,16,0.82); color: #fff; font-size: 12px; pointer-events: none; }
.st-camera-off button { pointer-events: auto; border: 0; padding: 2px 4px; background: transparent; color: #a8c7ff; font: inherit; font-weight: 700; text-decoration: underline; cursor: pointer; }
.lv-ask-list { display: flex; flex-direction: column; align-items: stretch; gap: 6px; max-height: 240px; margin-top: 12px; padding: 2px; overflow: auto; }
.lv-ask-list b { font-size: 13px; }
`;
