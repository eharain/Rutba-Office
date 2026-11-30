// The Record panel's row over the scenes: what will be made and where, as a
// button that opens Settings (S18 point 13); Keep sources apart, the one way
// to get the screen, camera and voice as their own files, here where a
// recording is started (point 15); and Recordings, the recent ones with Play,
// Edit in Video and Show in folder, after the Saved card is gone (point 14).

import React, { useState } from 'react';
import { Icon, Menu, basename, t } from '@rutba/office-ui';
import { Toggle } from './toggle.js';

const QUALITY = () => ({ small: t('studio.smaller-files'), standard: t('studio.standard'), high: t('studio.sharper') });

/** Size, frame rate, quality and the folder, in one line. */
export function madeSummary(settings) {
  const size = settings.size === 720 ? '1280 × 720' : '1920 × 1080';
  const place = settings.folder ? settings.folder.split(/[\\/]/).filter(Boolean).slice(-2).join('\\') : '';
  return [size, t('studio.n-frames-second', { n: settings.fps }), QUALITY()[settings.quality] || '', place ? t('studio.window.saves-to-place', { place }) : ''].filter(Boolean).join(' · ');
}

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

/** @param {{ s: object }} p  the studio (window.js) */
export function MadeRow({ s }) {
  const [menu, setMenu] = useState(null);
  const { settings, busy } = s;
  const apart = !s.into;
  return (
    <div className="st-made-row" role="group" aria-label={t('studio.record-extras.made')}>
      <button type="button" className="st-made" data-tip={t('studio.record-extras.made-change-settings')} onClick={s.openSettings}>
        <Icon name="settings" size={13} /><span>{madeSummary(settings)}</span>
      </button>
      {apart ? (
        <span className="st-apart-wrap" data-tip={t('studio.record-extras.also-save-screen')}>
          <Toggle on={settings.isolated} className="st-apart" label={t('studio.keep-sources-apart')} disabled={busy} onChange={(v) => s.change({ isolated: v })} />
        </span>
      ) : null}
      <span className="st-dock-gap" />
      {/* The prompter for a person on their own; a slide that asked for the recording brings its own (S18 point 16). */}
      {!s.brief?.prompter ? (
        <button type="button" className={`st-made st-prompter-btn${s.ownPrompter ? ' on' : ''}`} aria-pressed={Boolean(s.ownPrompter)} data-tip={t('studio.record-extras.script-own-scrolled')} onClick={s.editPrompter}>
          <Icon name="prompter" size={13} /><span>{t('studio.prompter.teleprompter')}</span>
        </button>
      ) : null}
      <button type="button" className="st-made st-recordings" aria-haspopup="menu" data-tip={t('studio.record-extras.recordings-made-last')} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left, y: r.bottom + 4 }); }}>
        <Icon name="clock" size={13} /><span>{t('studio.record-extras.recordings')}</span><Icon name="chevronDown" size={11} />
      </button>
      {menu ? <Menu x={menu.x} y={menu.y} items={recordingsMenu(s.recent || [], s.shell, settings.folder)} onClose={() => setMenu(null)} /> : null}
    </div>
  );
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
