// The Record panel's row over the scenes: Keep sources apart, the one way
// to get the screen, camera and voice as their own files, here where a
// recording is started (point 15); and Recordings, the recent ones with Play,
// Edit in Video and Show in folder, after the Saved card is gone (point 14).

import React from 'react';
import { Icon, basename, t } from '@rutba/office-ui';

/** The recent recordings as menu entries, each with what can be done with it, then the folder. */
export function recordingsMenu(recent, shell, folder) {
  const files = recent.length ? recent.map((f) => ({
    label: f.name || basename(f.path), icon: 'video', title: f.path, items: [
      { label: t('common.play'), icon: 'play', run: () => shell.win.create({ app: 'video', file: f.path }) },
      { label: t('studio.record-panel.edit-in'), icon: 'video', run: () => shell.win.create({ app: 'video', file: f.path, query: { edit: 1 } }) },
      { label: t('common.show-in-folder'), icon: 'folderOpen', run: () => shell.shell.showInFolder({ path: f.path }) },
    ],
  })) : [{ label: t('studio.window.no-recordings-yet'), disabled: true }];
  return [...files, '-', { label: t('studio.window.recordings-folder'), icon: 'folderOpen', disabled: !folder, run: () => shell.shell.openPath({ path: folder }).catch(() => {}) }];
}

/**
 * The window source whose pointer would not be written down, in a recording
 * made for another window: a window shown with no screen beside it (S18 point
 * 17). The pointer is followed over a screen only. Null when there is none.
 */
export function pointerAtRisk(stack) {
  const shown = (stack?.items || []).filter((it) => it.on);
  if (shown.some((it) => it.kind === 'screen')) return null;
  return shown.find((it) => it.kind === 'window' && it.ref) || null;
}

/** Said before recording starts, with the way round it as a button. */
export function PointerNote({ s }) {
  const it = s.pointerRisk;
  if (!it) return null;
  return (
    <div className="st-pointer-note" role="note">
      <Icon name="pointer" size={14} />
      <span>{t('studio.window.pointer-not-written')}</span>
      <button type="button" className="st-made st-use-screen" disabled={!s.canUseScreen} onClick={() => s.useScreenFor(it)}>{t('studio.record-extras.use-the-screen')}</button>
    </div>
  );
}
