// The Read Aloud bar (C7): play and pause, a sentence back and forward,
// speed, and the voice for the language being read. The apps put it where
// their windows have room; the reader (reader.js) does the reading. When
// nothing on the computer reads the language, the bar says so in plain
// words and opens Voices and languages, where a voice is added. When the
// added voice is made slower than it plays (B181), the bar says so and has
// the system's voice one press away; the voice changes only on that press.
// Where the bar has less room than it needs, its parts take a second row,
// each whole, and Stop reading stays at the end of the first (B283).

import React, { useEffect, useState } from 'react';
import { Button, t } from '@rutba/office-ui';
import { languageName } from '@rutba/office-ui/proofing';
import { SPEEDS } from './reader.js';
import { RuntimeNote } from './runtime-note.js';

export function ReadAloudBar({ shell, reader, state, onClose, className = '' }) {
  const language = state?.item?.language || null;
  const [voices, setVoices] = useState([]);
  // The system lists its voices a moment after the first window asks: the list here is asked for again when they come.
  const listed = state?.listed || 0;
  useEffect(() => {
    let live = true;
    reader.voicesFor(language).then((v) => live && setVoices(v)).catch(() => live && setVoices([]));
    return () => { live = false; };
  }, [reader, language, listed, state?.runtime]);
  useEffect(() => {
    const again = () => { reader.lookAgain?.(); };
    window.addEventListener('focus', again);
    return () => window.removeEventListener('focus', again);
  }, [reader]);

  const current = state?.voice;
  // The system's own voice, chosen or by default, is the first option; a system voice by name is its own.
  const value = current ? (current.kind === 'added' ? `added:${current.id}` : current.name ? `system:${current.name}` : '') : '';
  const choose = (v) => {
    if (!v) return reader.setVoice(language, null);
    const [kind, ...rest] = v.split(':');
    const name = rest.join(':');
    return reader.setVoice(language, kind === 'added' ? { kind, id: name } : { kind, name });
  };

  return (
    <div className={`read-aloud-bar ${className}`} role="toolbar" aria-label={t('word.ribbon.read-aloud')}>
      <style>{BAR_CSS}</style>
      <div className="read-aloud-parts">
        <Button ghost icon="skipBack" title={t('read-aloud.bar.back-a-sentence')} onClick={() => reader.back()} />
        {state?.playing && !state?.paused
          ? <Button ghost icon="pause" title={t('common.pause')} onClick={() => reader.pause()} />
          : <Button ghost icon="play" title={t('common.play')} onClick={() => (state?.paused ? reader.resume() : reader.forward())} />}
        <Button ghost icon="skipForward" title={t('read-aloud.bar.forward-a-sentence')} onClick={() => reader.forward()} />
        <span className="read-aloud-where">{state?.count ? t('read-aloud.bar.sentence-n-count', { n: Math.min(state.index + 1, state.count), count: state.count }) : ''}</span>
        <label className="read-aloud-field">
          <span>{t('video.speed')}</span>
          <select value={String(state?.speed || 1)} onChange={(e) => reader.setSpeed(Number(e.target.value))}>
            {SPEEDS.map((s) => <option key={s} value={String(s)}>{`${s}×`}</option>)}
          </select>
        </label>
        <label className="read-aloud-field">
          <span>{t('common.voice')}</span>
          <select value={value} onChange={(e) => choose(e.target.value)}>
            <option value="">{t('read-aloud.bar.system-voice')}</option>
            {voices.map((v) => {
              const key = v.kind === 'added' ? `added:${v.id}` : `system:${v.name}`;
              return <option key={key} value={key}>{v.kind === 'added' ? t('read-aloud.bar.name-added', { name: v.label }) : v.label}</option>;
            })}
          </select>
        </label>
        {language ? <span className="read-aloud-lang" title={t('read-aloud.bar.language-being-read')}>{languageName(language)}</span> : null}
        {state?.unread ? <span className="read-aloud-said read-aloud-unread" role="status">{t('read-aloud.bar.no-voice-language', { language: languageName(state.unread) })}</span> : null}
        {state?.unread && reader.voicesWindow ? <Button ghost className="read-aloud-voices" onClick={() => reader.voicesWindow()}>{t('common.voices-and')}</Button> : null}
        {state?.preparing ? <span className="read-aloud-said read-aloud-preparing" role="status">{t('read-aloud.bar.preparing-next-sentence')}</span> : null}
        {state?.slow ? <span className="read-aloud-said read-aloud-slow" role="status">{t('read-aloud.bar.voice-slow-computer')}</span> : null}
        {state?.slow && voices.some((v) => v.kind === 'system') ? <Button ghost className="read-aloud-use-system" onClick={() => reader.setVoice(language, null)}>{t('read-aloud.bar.use-system-voice')}</Button> : null}
        {state?.said ? <span className="read-aloud-said" role="status">{t(state.said)}</span> : null}
      </div>
      <Button ghost icon="close" title={t('common.stop-reading')} onClick={onClose} />
      {state?.runtime ? <RuntimeNote shell={shell} /> : null}
    </div>
  );
}

const BAR_CSS = `
.read-aloud-bar { flex: none; display: flex; align-items: flex-start; gap: 6px; padding: 4px 10px; border-bottom: 1px solid var(--line-soft); background: var(--surface); font-size: 12px; }
.read-aloud-parts { flex: 1; min-width: 0; display: flex; flex-wrap: wrap; align-items: center; gap: 2px 6px; }
.read-aloud-where { color: var(--ink-3); min-width: 110px; }
.read-aloud-field { display: inline-flex; align-items: center; gap: 4px; min-width: 0; max-width: 100%; color: var(--ink-2); }
.read-aloud-field select { font: inherit; min-width: 0; max-width: 100%; }
.read-aloud-lang { color: var(--ink-3); }
.read-aloud-said { color: var(--ink-2); }
.read-aloud-bar:has(.runtime-note) { flex-wrap: wrap; }
.read-aloud-bar .runtime-note { flex: 1 0 100%; }
`;
