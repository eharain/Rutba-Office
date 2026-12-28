// The end (S59 point 5): one card over the picture, the same in the Recorder
// and in Live Broadcast, with what was made and what to do with it. The scenes
// stay where they are under it. A broadcast with no copy kept says so, and has
// no buttons for a file that is not there. After Try it first (S47) it says how
// that went, in plain words.

import React from 'react';
import { Button, Icon, basename, dirname, formatBytes, t } from '@rutba/office-ui';

/** Length as a person says it: 12 min 34 s. */
export const spokenLength = (seconds) => {
  const s = Math.round(seconds || 0);
  const m = Math.floor(s / 60);
  return m ? t('studio.record-panel.m-min-s', { m, s: s % 60 }) : t('studio.record-panel.s-s', { s });
};

const endingOf = (name) => (/\.[^.]+$/.exec(name) || [''])[0];

/** The file's name as it is given to be changed: without its ending, which stays. */
export const nameToChange = (file) => { const name = basename(file); return name.slice(0, name.length - endingOf(name).length); };

/** Where a file goes under the name typed, in its own folder and with its own ending. Null when nothing is left of the name. */
export function renamedTo(file, typed) {
  const name = basename(file);
  const ending = endingOf(name);
  let stem = String(typed || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (ending && stem.toLowerCase().endsWith(ending.toLowerCase())) stem = stem.slice(0, stem.length - ending.length).trim();
  if (!stem) return null;
  return { name: `${stem}${ending}`, path: `${file.slice(0, file.length - name.length)}${stem}${ending}` };
}

/** How a trial went (@rutba/stream/trial), a line for each thing: the speed, the pictures lost, the sound, and what it did not try. */
export function trialLines(r) {
  if (!r.enough) return [t('studio.end-card.too-short-say')];
  const speed = { made: Math.min(r.asked, Math.round(r.fps)), asked: r.asked, mbps: r.mbps.toFixed(1) };
  return [
    r.held ? t('studio.end-card.speed-held-made', speed) : t('studio.end-card.speed-did-not', speed),
    t('studio.end-card.pictures-dropped-n', { n: r.dropped }),
    ...(r.droppedSound ? [t('studio.end-card.pieces-sound-dropped', { n: r.droppedSound })] : []),
    r.sound === 'heard' ? t('studio.end-card.sound-was-heard') : r.sound === 'silent' ? t('studio.end-card.sound-sent-nothing') : t('studio.end-card.no-sound-sent'),
    t('studio.end-card.nothing-left-computer'),
  ];
}

/** What went out of a broadcast that ended (B273): the pictures a second made of those asked for, and those dropped after that. */
export function broadcastLines({ made, asked, dropped }) {
  return [t('studio.end-card.made-asked-pictures', { made: Math.round(made), asked: Math.round(asked) }), t('studio.end-card.pictures-dropped-n', { n: dropped })];
}

/** What was just saved, or the broadcast or trial that just ended, over the picture. */
export function EndCard({ s }) {
  const { saved, ended } = s;
  const tried = ended?.tried;
  const file = saved?.path || '';
  // Kept, but no player opens it (B265): never said to be saved.
  const bad = Boolean(file && saved.unplayable?.includes(file));
  const again = <Button icon="refresh" label={t('studio.end-card.again')} className="st-again" data-tip={t('studio.end-card.back-picture-ready')} onClick={s.clearEnd} />;
  return (
    <div className="st-end" dir={typeof document === 'undefined' ? undefined : document.documentElement.dir || undefined}>
      <div className="st-saved" role="status">
        <div className="st-saved-top">
          {file ? <div className="st-saved-pic">{saved.thumb ? <img src={saved.thumb} alt="" /> : <Icon name="video" size={24} />}</div> : null}
          <div className="st-saved-text">
            <div className={`st-saved-kicker${bad && !ended ? ' bad' : ''}`}>{tried ? t('studio.end-card.trial-ended') : ended ? t('studio.end-card.broadcast-ended') : bad ? t('pictures.file-could-not') : t('studio.record-panel.saved')}{ended ? ` · ${spokenLength(ended.seconds)}` : ''}</div>
            {file ? (
              <>
                <div className="st-saved-name" data-tip={file}>{basename(file)}</div>
                <div className="st-saved-meta">{spokenLength(saved.seconds)} · {formatBytes(saved.written)} · {dirname(file).split('/').slice(-2).join('\\')}{saved.takes?.length ? ` · ${t('studio.record-panel.n-sources-kept', { n: saved.takes.length })}` : ''}</div>
              </>
            ) : tried ? <div className="st-saved-meta st-tried" data-held={tried.held ? '1' : '0'} data-sound={tried.sound}>{trialLines(tried).map((line) => <p key={line}>{line}</p>)}</div>
              : <div className="st-saved-meta">{t('studio.end-card.no-copy-kept')}</div>}
            {ended && bad ? <div className="st-saved-meta st-bad">{t('pictures.file-could-not')}</div> : null}
            {ended?.pictures ? <div className="st-saved-meta st-went" data-made={Math.round(ended.pictures.made)} data-asked={Math.round(ended.pictures.asked)} data-dropped={ended.pictures.dropped}>{broadcastLines(ended.pictures).join(' · ')}</div> : null}
          </div>
        </div>
        <div className="st-saved-btns">
          {file ? (
            <>
              <Button icon="play" label={t('common.play')} className="st-play" onClick={() => s.shell.win.create({ app: 'video', file })} />
              <Button icon="pencil" label={t('common.rename')} className="st-rename" onClick={s.askRename} />
              <Button primary icon="video" label={t('studio.record-panel.edit-in')} className="st-edit" onClick={() => s.shell.win.create(saved.takes?.length ? { app: 'video', query: { takes: JSON.stringify(saved.takes), ...(saved.spoken?.length ? { spoken: JSON.stringify(saved.spoken) } : {}) } } : { app: 'video', file, query: { edit: 1 } })} />
              <Button icon="folderOpen" label={t('common.show-in-folder')} className="st-show" onClick={() => s.shell.shell.showInFolder({ path: file })} />
            </>
          ) : null}
          {again}
        </div>
      </div>
    </div>
  );
}
