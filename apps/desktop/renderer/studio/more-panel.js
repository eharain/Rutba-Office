// More: everything the first screens of the Recorder and Live Broadcast leave
// out, behind one button (S59). A list of what there is, each with its name and
// one line on what it does, so a thing met for the first time is told by what
// it is for. What is in use is on the screen itself: a script, a box for words,
// the guests, and a picture just taken.

import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Icon, Menu, t } from '@rutba/office-ui';
import { Seg } from './parts.js';
import { pictureChoices } from './shared.js';
import { recordingsMenu } from './record-extras.js';

/** A menu's items, each closing More as it is chosen. */
const closing = (items, close) => items.map((it) => (!it || it === '-' ? it : {
  ...it,
  ...(it.run ? { run: () => { close(); it.run(); } } : {}),
  ...(it.items ? { items: closing(it.items, close) } : {}),
}));

/** One thing to do: its name, what it does, and what stands at its end. */
function Row({ icon, name, note, className = '', end = null, ...rest }) {
  return (
    <button type="button" className={`st-more-row ${className}`} {...rest}>
      <Icon name={icon} size={18} />
      <span className="st-more-text"><b>{name}</b><small>{note}</small></span>
      {end}
    </button>
  );
}

/** One thing that is on or off. */
function SwitchRow({ icon, name, note, className = '', on, disabled, onChange }) {
  return (
    <label className={`st-more-row rec-toggle${disabled ? ' off' : ''} ${className}`}>
      <Icon name={icon} size={18} />
      <span className="st-more-text"><b className="rec-toggle-label">{name}</b><small>{note}</small></span>
      <input type="checkbox" checked={Boolean(on)} disabled={disabled} onChange={(e) => onChange(e.target.checked)} />
      <span className="rec-switch" aria-hidden="true" />
    </label>
  );
}

const Chevron = () => <Icon name="chevronDown" size={12} />;

/**
 * @param {object} p
 * @param {object} p.s  the studio (window.js)
 * @param {() => void} p.onClose
 */
export function MorePanel({ s, onClose }) {
  const box = useRef(null);
  const [menu, setMenu] = useState(null);
  const menuRef = useRef(null);
  menuRef.current = menu;
  const close = useRef(onClose);
  close.current = onClose;
  const { settings, setups, guests } = s;

  // Closed by Escape and by a press anywhere else; a list open over it goes first.
  useEffect(() => {
    const key = (e) => { if (e.key === 'Escape' && !e.defaultPrevented && !menuRef.current) { e.preventDefault(); close.current(); } };
    const press = (e) => { if (!box.current?.contains(e.target) && !e.target.closest?.('.st-more-btn, .rw-menu')) close.current(); };
    window.addEventListener('keydown', key);
    window.addEventListener('mousedown', press);
    return () => { window.removeEventListener('keydown', key); window.removeEventListener('mousedown', press); };
  }, []);
  // The keyboard goes into the list, and back to the button when it closes from inside.
  useLayoutEffect(() => {
    const from = document.activeElement;
    const el = box.current;
    // Under the button, whatever stands above it.
    const under = document.querySelector('.st-more-btn')?.getBoundingClientRect();
    if (under) { el.style.insetBlockStart = `${under.bottom + 6}px`; el.style.maxHeight = `${Math.max(160, window.innerHeight - under.bottom - 18)}px`; }
    el.querySelector('button:not(:disabled), input:not(:disabled)')?.focus({ preventScroll: true });
    return () => { if (el?.contains(document.activeElement) && from?.isConnected) from.focus({ preventScroll: true }); };
  }, []);

  const then = (run) => () => { onClose(); run(); };
  // What shows itself under the picture is shown there, from Arrange too.
  const there = (run) => then(() => { s.toMain(); run(); });
  const list = (e, items) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left + 34, y: r.bottom - 4, items }); };

  return (
    <div ref={box} className="st-morebox" role="dialog" aria-label={t('common.more')} tabIndex={-1}>
      {s.whereTo ? null : (
        <>
          <div className="st-more-pair">
            <Row icon="picture" className="st-shoot" disabled={s.shotCount != null || !settings.folder} onClick={there(s.takePicture)}
              name={t('home.take-a-picture')} note={t('studio.more-panel.still-picture-kept')} end={s.pictureKey ? <kbd>{s.pictureKey}</kbd> : null} />
            <button type="button" className="st-more-opt st-shoot-pick" aria-haspopup="menu" data-tip={t('studio.shared.take-picture-of-what-and-when')} onClick={(e) => list(e, pictureChoices(settings, s.change))}>{t('common.options')}<Chevron /></button>
          </div>
          <Row icon="volume" className="st-typed-open" name={t('common.text-to-speech')} note={t('studio.more-panel.type-words-shown')} onClick={there(() => s.setSpeechOpen(true))} />
          {/* The prompter for a person on their own; a slide that asked for the recording brings its own (S18 point 16). */}
          {!s.isLive && !s.brief?.prompter ? (
            <Row icon="prompter" className={`st-prompter-btn${s.ownPrompter ? ' on' : ''}`} aria-pressed={Boolean(s.ownPrompter)} name={t('studio.prompter.teleprompter')} note={t('studio.record-extras.script-own-scrolled')} onClick={there(s.editPrompter)} />
          ) : null}
          {guests?.enabled ? <Row icon="contacts" className="st-guests-open" name={t('studio.guests.guests')} note={t('studio.more-panel.bring-people-talk')} onClick={then(guests.show)} /> : null}
          {!s.isLive && !s.into ? (
            <SwitchRow icon="layers" className="st-apart" on={settings.isolated} disabled={s.busy} onChange={(v) => s.change({ isolated: v })}
              name={t('studio.keep-sources-apart')} note={t('studio.record-extras.also-save-screen')} />
          ) : null}
          {s.isLive ? (
            <div className={`st-more-pair st-copy-group${settings.liveCopy && !s.noCopy ? ' on' : ''}`}>
              <SwitchRow icon="save" className="st-keep-copy" on={settings.liveCopy && !s.noCopy} disabled={s.live || s.noCopy} onChange={(v) => s.change({ liveCopy: v })}
                name={t('studio.live-panel.keep-a-copy')} note={t('studio.more-panel.save-goes-out')} />
              {settings.liveCopy && !s.noCopy ? <Seg value={settings.liveCopyShape} options={[['wide', t('common.wide')], ['tall', t('common.tall')]]} label={t('studio.live-panel.shape-copy')} className="st-copy-shape" disabled={s.live} onChange={(v) => s.change({ liveCopyShape: v })} /> : null}
            </div>
          ) : null}
          {s.isLive ? (
            <SwitchRow icon="sliders" className="st-control" on={s.showControl} onChange={s.setShowControl}
              name={t('studio.more-panel.show-control')} note={t('studio.more-panel.next-take-cut')} />
          ) : null}
          <hr />
        </>
      )}
      {!s.isLive ? (
        <Row icon="clock" className="st-recordings" aria-haspopup="menu" name={t('studio.record-extras.recordings')} note={t('studio.record-extras.recordings-made-last')} end={<Chevron />} onClick={(e) => list(e, closing(recordingsMenu(s.recent || [], s.shell, settings.folder), onClose))} />
      ) : null}
      {setups ? (
        <Row icon={setups.locked ? 'lock' : 'save'} className={`st-setup-btn${setups.locked ? ' locked' : ''}`} aria-haspopup="menu" disabled={setups.locked}
          name={t('studio.more-panel.saved-setups')} note={setups.locked ? `${setups.name}, ${setups.lockedWhy}` : setups.saved ? t('studio.more-panel.name-open-open', { name: setups.name }) : t('studio.more-panel.keep-arrangement-under')}
          end={setups.locked ? null : <Chevron />} onClick={(e) => list(e, closing(setups.items, onClose))} />
      ) : null}
      <Row icon="settings" className="st-gear" name={t('common.settings')} note={t('studio.more-panel.size-quality-folder')} onClick={then(s.openSettings)} />
      <Row icon="info" className="st-keys-btn" name={t('studio.keyboard-keys')} note={t('studio.more-panel.each-key-does')} onClick={then(s.openKeys)} />
      {menu ? <Menu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} /> : null}
    </div>
  );
}

export const MORE_CSS = `
.st-tool-btn { display: inline-flex; align-items: center; gap: 7px; height: 32px; padding: 0 12px; border-radius: var(--r-2); border: 1px solid var(--line); background: var(--surface); color: var(--ink); font: inherit; font-size: 13px; cursor: pointer; white-space: nowrap; }
.st-tool-btn:hover, .st-tool-btn.on { background: var(--hover); border-color: var(--accent-line); }
.st-tool-btn:focus-visible { outline: 2px solid var(--accent); outline-offset: 1px; }
.st-morebox { position: fixed; z-index: 30; inset-block-start: 84px; inset-inline-end: 12px; width: min(400px, calc(100vw - 24px)); max-height: calc(100vh - 100px); overflow-y: auto; box-sizing: border-box; padding: 6px; border: 1px solid var(--line); border-radius: var(--r-3, 10px); background: var(--surface); color: var(--ink); box-shadow: var(--shadow-3, 0 12px 40px rgba(0,0,0,0.28)); outline: none; }
.st-morebox hr { border: 0; border-top: 1px solid var(--line-soft); margin: 6px 8px; }
.st-more-row { display: flex; align-items: center; gap: 12px; width: 100%; box-sizing: border-box; padding: 8px 10px; border: 0; border-radius: var(--r-2); background: transparent; color: var(--ink); font: inherit; font-size: 13px; text-align: start; cursor: pointer; }
.st-more-row:hover:not(:disabled):not(.off) { background: var(--hover); }
.st-more-row:is(:focus-visible, :focus-within) { outline: 2px solid var(--accent); outline-offset: -2px; }
.st-more-row:disabled, .st-more-row.off { cursor: default; }
.st-more-row:is(:disabled, .off) :is(b, svg) { opacity: 0.55; }
.st-more-row > svg { flex: none; color: var(--ink-2); }
.st-more-row.on > svg { color: var(--accent-text); }
.st-more-text { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 1px; }
.st-more-text b { font-weight: 600; }
.st-more-text small { color: var(--ink-2); font-size: 12px; line-height: 1.35; }
.st-more-row kbd { font: inherit; font-size: 12px; color: var(--ink-2); }
.st-more-pair { display: flex; align-items: center; gap: 6px; padding: 0; }
.st-more-opt { flex: none; display: inline-flex; align-items: center; gap: 5px; height: 28px; margin-inline-end: 8px; padding: 0 8px; border: 1px solid var(--line); border-radius: var(--r-2); background: transparent; color: var(--ink); font: inherit; font-size: 12px; cursor: pointer; }
.st-more-opt:hover { background: var(--hover); }
.st-more-pair .st-seg { flex: none; margin-inline-end: 8px; }
`;
