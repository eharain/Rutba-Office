// The pronunciation list (S32), in Voices and languages: words a voice is to
// say another way, with how to say them. Every voice uses it: Read aloud,
// the Recorder, Live Broadcast and Video (the main process applies it where
// an added voice's words are said; the reader applies it for the system's
// voice). The words on the screen never change. Kept in the profile; taken
// out and brought back as a plain text file a person can read and edit.

import React, { useEffect, useState } from 'react';
import { Button, t, tn } from '@rutba/office-ui';
import { PRONUNCIATIONS_KEY, cleanPronunciations, pronunciationsFromText, pronunciationsToText } from '@rutba/office-shell/speech-text';

const TEXT_FILTER = () => [{ name: t('read-aloud.pronunciation.text-files'), extensions: ['txt'] }];

export function PronunciationSection({ shell }) {
  const [list, setList] = useState([]);
  const [word, setWord] = useState('');
  const [say, setSay] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [said, setSaid] = useState(null);

  useEffect(() => {
    let live = true;
    Promise.resolve(shell.store?.get({ key: PRONUNCIATIONS_KEY, fallback: [] }))
      .then((v) => { if (live) setList(cleanPronunciations(v)); })
      .catch(() => {});
    return () => { live = false; };
  }, [shell]);

  const keep = (next) => {
    const clean = cleanPronunciations(next);
    setList(clean);
    Promise.resolve(shell.store?.set({ key: PRONUNCIATIONS_KEY, value: clean })).catch(() => {});
    return clean;
  };
  const add = () => {
    if (!word.trim() || !say.trim()) return;
    keep([...list, { word, say, matchCase }]);
    setWord('');
    setSay('');
    setMatchCase(false);
    setSaid(null);
  };
  const exportList = async () => {
    setSaid(null);
    try {
      const target = await shell.dialog.save({ title: t('read-aloud.pronunciation.export-the'), defaultPath: `${t('read-aloud.pronunciation.pronunciations')}.txt`, filters: TEXT_FILTER() });
      if (!target) return;
      const file = /\.txt$/i.test(target) ? target : `${target}.txt`;
      await shell.fs.write({ path: file, bytes: new TextEncoder().encode(pronunciationsToText(list)) });
      setSaid(t('read-aloud.pronunciation.pronunciations-exported'));
    } catch (err) {
      setSaid(t('read-aloud.pronunciation.pronunciations-could-not', { reason: err?.message || String(err) }));
    }
  };
  const importList = async () => {
    setSaid(null);
    try {
      const [file] = (await shell.dialog.open({ title: t('read-aloud.pronunciation.import'), filters: TEXT_FILTER() })) || [];
      if (!file) return;
      const { bytes } = await shell.fs.read({ path: file });
      const read = pronunciationsFromText(new TextDecoder().decode(bytes));
      // What the file holds is added to the list; a word already on it takes the file's saying.
      keep([...list, ...read]);
      setSaid(tn(read.length, 'read-aloud.pronunciation.count-word-read'));
    } catch (err) {
      setSaid(t('sheets.receipt-row.file-could-not', { reason: err?.message || String(err) }));
    }
  };

  return (
    <section className="voices-section voices-pron" aria-label={t('read-aloud.pronunciation.pronunciation')}>
      <h3>{t('read-aloud.pronunciation.pronunciation')}</h3>
      <p className="voices-lead small">{t('read-aloud.pronunciation.words-every-voice')}</p>
      <div className="voices-pron-add">
        <input className="rw-input" aria-label={t('read-aloud.pronunciation.word')} placeholder={t('read-aloud.pronunciation.word')} value={word} onChange={(e) => setWord(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') add(); }} />
        <input className="rw-input" aria-label={t('read-aloud.pronunciation.say-it-as')} placeholder={t('read-aloud.pronunciation.say-it-as')} value={say} onChange={(e) => setSay(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') add(); }} />
        <label className="voices-pron-case"><input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} /> {t('common.match-case')}</label>
        <Button label={t('common.add')} disabled={!word.trim() || !say.trim()} onClick={add} />
      </div>
      {list.length ? (
        <div className="voices-list" role="list">
          {list.map((e, i) => (
            <div key={`${e.matchCase ? '=' : '~'}${e.word}`} className="voices-row" role="listitem">
              <span className="voices-text">
                <strong dir="auto">{e.word}</strong>
                <span dir="auto">{e.matchCase ? t('read-aloud.pronunciation.said-say-written', { say: e.say }) : t('read-aloud.pronunciation.said-as-say', { say: e.say })}</span>
              </span>
              <Button ghost label={t('common.remove')} onClick={() => keep(list.filter((_, k) => k !== i))} />
            </div>
          ))}
        </div>
      ) : <p className="voices-lead small">{t('read-aloud.pronunciation.no-words-list')}</p>}
      <div className="voices-pron-file">
        <Button label={t('common.import-2')} onClick={importList} />
        <Button label={t('common.export-2')} disabled={!list.length} onClick={exportList} />
        {said ? <span role="status">{said}</span> : null}
      </div>
    </section>
  );
}

export const PRONUNCIATION_CSS = `
.voices-pron-add { display: flex; align-items: center; gap: 6px; margin: 0 0 8px; }
.voices-pron-add .rw-input { flex: 1; min-width: 0; }
.voices-pron-case { display: inline-flex; align-items: center; gap: 4px; font-size: 12px; color: var(--ink-2); white-space: nowrap; }
.voices-pron-file { display: flex; align-items: center; gap: 6px; margin-top: 8px; font-size: 12px; color: var(--ink-2); }
`;
