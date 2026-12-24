// Go live over a window nobody has chosen (S69): what the audience would get is
// black, so it is said first, with the choice beside it. Stands alone; the bar
// asks with it and the window opens the choice.

import React from 'react';
import { Button, Dialog, t } from '@rutba/office-ui';

/**
 * The window layer shown on air with no window chosen for it, or null. Under a
 * picture that fills the frame it is not seen, so it is not asked about.
 * @param {{ video: string, items: object[] }} stack what is on air, the front one first
 */
export function unsetWindow(stack) {
  if (stack.video !== 'on') return null;
  const fills = (it) => it.shape === 'rect' && it.box.x <= 0 && it.box.y <= 0 && it.box.x + it.box.w >= 1 && it.box.y + it.box.h >= 1;
  for (const it of stack.items) {
    if (!it.on) continue;
    if (it.kind === 'window' && !it.ref) return it;
    if ((it.kind === 'screen' || it.kind === 'window' || it.kind === 'camera') && it.ref && fills(it)) return null;
  }
  return null;
}

/** The question itself: choose the window, or go live as it is. */
export function UnsetWindowAsk({ name, onChoose, onGo, onClose }) {
  return (
    <Dialog title={t('studio.scene-strip.choose-a-window')} className="lv-ask lv-unset" onClose={onClose} actions={(
      <>
        <Button label={t('common.go-live')} className="lv-go-anyway" onClick={onGo} />
        <Button primary label={t('studio.scene-strip.choose-a-window')} className="lv-choose-window" onClick={onChoose} />
      </>
    )}>
      <p className="lv-lead" role="alert"><b>{name}</b> {t('studio.sources-column.stopped-no-picture')}</p>
    </Dialog>
  );
}
