// The teleprompter (A7, an introduction's scene): the scene's script, written in
// Video's scene card, scrolled above the picture at the set speed while it records.
// A person recording on their own types or pastes a script of their own and
// brings it up the same way (S18 point 16); a slide's script comes first.

import React, { useEffect, useRef, useState } from 'react';
import { Button, Dialog, Icon, t } from '@rutba/office-ui';
import { prompterProgress, PROMPTER_SPEEDS } from '@rutba/studio/intro';
import { Seg } from './parts.js';

/** The prompter in use: the slide's, which asked for the recording, else the person's own. */
export const prompterOf = (s) => s.brief?.prompter || s.ownPrompter || null;

/** @param {{ s: object }} p  the studio (window.js): s.brief.prompter or s.ownPrompter is { title, script, speed } */
export function Prompter({ s }) {
  const prompter = prompterOf(s);
  const view = useRef(null);
  const text = useRef(null);
  const [shift, setShift] = useState(0);
  const script = prompter?.script || '';
  const speed = prompter?.speed || PROMPTER_SPEEDS.normal;
  const progress = s.recording ? prompterProgress(script, s.elapsed / 1000, speed) : 0;
  useEffect(() => {
    if (!view.current || !text.current) { setShift(0); return; }
    // The line being read sits a third of the way down, as on a prompter.
    setShift(Math.max(0, progress * Math.max(0, text.current.scrollHeight - view.current.clientHeight * 0.66)));
  }, [progress, script]);
  if (!prompter) return null;
  const nearest = Object.keys(PROMPTER_SPEEDS).sort((x, y) => Math.abs(PROMPTER_SPEEDS[x] - speed) - Math.abs(PROMPTER_SPEEDS[y] - speed))[0];
  return (
    <div className="rec-prompter" data-progress={progress.toFixed(3)} aria-label={t('studio.prompter.teleprompter')}>
      <div className="rec-prompter-head">
        <Icon name="prompter" size={15} />
        <b>{prompter.title}</b>
        {!s.brief?.prompter && s.ownPrompter ? <Button icon="pencil" label={t('common.edit')} className="rec-prompter-edit" onClick={s.editPrompter} /> : null}
        <Seg value={nearest} className="rec-prompter-speed" label={t('studio.prompter.teleprompter')} options={[['slow', t('studio.prompter.slow')], ['normal', t('common.normal')], ['fast', t('studio.prompter.fast')]]} onChange={(k) => s.setPrompterSpeed(PROMPTER_SPEEDS[k])} />
      </div>
      <div className="rec-prompter-view" ref={view}>
        {script ? (
          <div className="rec-prompter-text" dir="auto" ref={text} style={{ transform: `translateY(${-shift}px)` }}>{script}</div>
        ) : (
          <div className="rec-prompter-empty">{t('studio.prompter.scene-no-script')}</div>
        )}
      </div>
    </div>
  );
}

/** The person's own script: typed or pasted, then shown above the picture; Hide takes it away. */
export function PrompterDialog({ script = '', onShow, onHide, onClose }) {
  const [text, setText] = useState(script);
  return (
    <Dialog title={t('studio.prompter.teleprompter')} width={520} className="st-prompter-dialog" onClose={onClose} actions={<>
      {onHide ? <Button label={t('studio.prompter.hide-the-prompter')} className="st-prompter-hide" onClick={onHide} /> : null}
      <Button label={t('common.cancel')} onClick={onClose} />
      <Button primary label={t('studio.prompter.show-above-picture')} className="st-prompter-show" disabled={!text.trim()} onClick={() => onShow(text)} />
    </>}>
      <p className="st-col-note" style={{ marginTop: 0 }}>{t('studio.prompter.type-paste-say')}</p>
      <textarea className="rw-input st-prompter-script" dir="auto" rows={10} autoFocus value={text} onChange={(e) => setText(e.target.value)} style={{ width: '100%', resize: 'vertical' }} />
    </Dialog>
  );
}
