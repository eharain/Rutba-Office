// Two small pieces both the Record and the Live panel show.

import React, { useState } from 'react';
import { Button, Icon, Menu, basename, t } from '@rutba/office-ui';

/** A length as a clock: 1:02:03 or 2:03; with `long`, always hours, as a recording's Stop shows it. */
export const clock = (ms, long = false) => {
  const s = Math.floor(ms / 1000);
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const ss = String(s % 60).padStart(2, '0');
  if (long) return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${ss}`;
  return h ? `${h}:${String(m).padStart(2, '0')}:${ss}` : `${m}:${ss}`;
};

/**
 * How many are watching, over every stream that is told by its platform. Null
 * while none of them says, and the bar then shows no number at all: a nought
 * nobody counted would be read as nobody there.
 */
export const watchingNow = (statuses) => statuses.reduce((n, d) => (Number.isFinite(d.viewers) ? (n ?? 0) + d.viewers : n), null);

/**
 * What Take Picture takes and after how long, as menu entries: the same two
 * settings as in Settings, How you work, here beside the button (S18 point 12).
 */
export function pictureChoices(settings, change) {
  const of = settings.shot === 'program' ? 'program' : 'selected';
  return [
    { label: t('studio.settings-dialog.take-picture-of'), icon: 'picture', items: [
      { label: t('studio.settings-dialog.what-is-shown'), checked: of === 'program', run: () => change({ shot: 'program' }) },
      { label: t('studio.settings-dialog.the-selected-source'), checked: of === 'selected', run: () => change({ shot: 'selected' }) },
    ] },
    { label: t('studio.settings-dialog.picture-timer'), icon: 'clock', items: [0, 3, 5, 10].map((n) => ({
      label: n ? t('studio.settings-dialog.after-seconds-s', { seconds: n }) : t('studio.settings-dialog.at-once'),
      checked: settings.shotTimer === n,
      run: () => change({ shotTimer: n }),
    })) },
  ];
}

/** Take Picture: the button, the key, and beside it what it takes and when. */
export function PictureButton({ s }) {
  const [menu, setMenu] = useState(null);
  return (
    <span className="st-bb-split">
      <button type="button" className="st-bb st-shoot" data-tip={`${t('studio.shared.take-picture')}${s.pictureKey ? ` (${s.pictureKey})` : ''}`} disabled={s.shotCount != null || !s.settings.folder} onClick={s.takePicture}>
        <Icon name="picture" size={16} />{s.shotCount != null ? t('studio.shared.in-seconds-s', { seconds: s.shotCount }) : t('common.picture')}
      </button>
      <button type="button" className="st-bb icon st-shoot-pick" aria-haspopup="menu" aria-label={t('studio.shared.take-picture-of-what-and-when')} data-tip={t('studio.shared.take-picture-of-what-and-when')} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left, y: Math.max(40, r.top - 4 - 2 * 32 - 8) }); }}><Icon name="chevronDown" size={11} /></button>
      {menu ? <Menu x={menu.x} y={menu.y} items={pictureChoices(s.settings, s.change)} onClose={() => setMenu(null)} /> : null}
    </span>
  );
}

/** The picture just taken, with what to do with it. */
export function PictureStrip({ s }) {
  const { picture, shell } = s;
  if (!picture) return null;
  return (
    <div className="st-shot" role="status">
      <img src={picture.url} alt="" />
      <span className="st-shot-name">{basename(picture.path)}</span>
      <span className="st-shot-meta">{picture.width} × {picture.height}</span>
      <Button icon="picture" label={t('common.open')} className="st-shot-open" onClick={() => shell.win.create({ app: 'pictures', file: picture.path })} />
      <Button icon="image" label={t('common.edit-in')} className="st-shot-edit" onClick={() => shell.win.create({ app: 'image', file: picture.path })} />
      <Button icon="copy" label={t('common.copy')} className="st-shot-copy" onClick={s.copyPicture} />
      <Button icon="folderOpen" label={t('common.show-in-folder')} onClick={() => shell.shell.showInFolder({ path: picture.path })} />
    </div>
  );
}
