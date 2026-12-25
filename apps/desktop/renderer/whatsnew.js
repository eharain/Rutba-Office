// What changed, told in the window.
//
// An update installs on quit and the next launch looks exactly like the
// last one; the owner called that silence (2026-09-20). The first window of
// a new version says the version arrived and offers the notes — the
// release's own, bundled at build time from docs/releases/v<version>.md, so
// a copy with the network switched off tells the same story the release
// page does. Previous and Next step through the releases before it, whose
// notes ship too, each in a file of its own read when it is asked for.

import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Button, Dialog, t } from '@rutba/office-ui';
import { SITE } from '@rutba/office-formats/registry';
import { parseNotes } from './whatsnew/notes.js';
import { neighbours } from './whatsnew/releases.js';

const Runs = ({ runs }) => runs.map((r, i) => (r.bold ? <strong key={i}>{r.text}</strong> : r.code ? <code key={i}>{r.text}</code> : r.em ? <em key={i}>{r.text}</em> : <React.Fragment key={i}>{r.text}</React.Fragment>)); // words-ok: code, not words

/** The blocks drawn: bullets gathered into lists, the first paragraph as the lead. */
function Notes({ blocks }) {
  const out = [];
  let list = null;
  let lead = true;
  blocks.forEach((b, i) => {
    if (b.kind === 'li') {
      if (!list) out.push((list = { key: `l${i}`, items: [] }));
      list.items.push(<li key={i}><Runs runs={b.runs} /></li>);
      return;
    }
    list = null;
    if (b.kind === 'h') out.push(<h3 key={i}>{b.text}</h3>);
    else if (b.kind === 'table') {
      const [head, ...rows] = b.rows;
      out.push(
        <table key={i}>
          <thead><tr>{head.map((c, n) => <th key={n} scope="col"><Runs runs={c} /></th>)}</tr></thead>
          <tbody>{rows.map((r, n) => <tr key={n}>{r.map((c, k) => <td key={k}><Runs runs={c} /></td>)}</tr>)}</tbody>
        </table>
      );
    }
    else {
      out.push(<p key={i} className={lead ? 'lead' : ''}><Runs runs={b.runs} /></p>);
      lead = false;
    }
  });
  return out.map((n) => (n.items ? <ul key={n.key}>{n.items}</ul> : n)); // words-ok: code, not words
}

const read = (file) => fetch(`rutba://app/${file}`).then((r) => (r.ok ? r.json() : null)).catch(() => null);

/** A file's notes as blocks, or null when it has none, or not that version's. */
const blocksOf = (j, version) => (j?.notes && (!version || j.version === version) ? parseNotes(j.notes) : null);

/**
 * The release's notes for one version, in a dialog. `version` is the one
 * to tell about; the bundled notes are shown only when they are its own,
 * otherwise the releases page is offered instead of a wrong story. Previous
 * and Next, and the left and right arrows, step to the release before or
 * after, up to the version installed.
 */
export function WhatsNew({ shell, version, onClose }) {
  // The build's own file: the installed version's notes, and the releases there are.
  const [own, setOwn] = useState(undefined);
  // The release on show once somebody has stepped: { version, blocks }.
  const [stepped, setStepped] = useState(null);
  const asked = useRef(0);
  const body = useRef(null);
  const buttons = useRef(null);
  useEffect(() => {
    let live = true;
    read('whatsnew.json').then((j) => live && setOwn(j));
    return () => {
      live = false;
      asked.current += 1;
    };
  }, []);
  const installed = version || own?.version || '';
  const at = stepped?.version || installed;
  const blocks = own === undefined ? undefined : stepped ? stepped.blocks : blocksOf(own, version);
  const { previous, next } = own === undefined ? { previous: null, next: null } : neighbours(own?.versions || [], at, installed);

  // The title and the notes change together, once the notes are read; of two quick steps the last one counts.
  const step = async (to) => {
    if (!to) return;
    const mine = (asked.current += 1);
    const found = to === installed ? blocksOf(own, version) : blocksOf(await read(`whatsnew/${to}.json`), to);
    if (mine === asked.current) setStepped({ version: to, blocks: found });
  };

  // Another release starts at its top. A button that has just gone off, at
  // either end, gives the keyboard to the other one, so it stays in the dialog.
  useLayoutEffect(() => {
    if (!stepped) return;
    if (body.current) body.current.scrollTop = 0;
    const focus = document.activeElement;
    if (!focus || focus === document.body || (focus.disabled && buttons.current?.contains(focus))) {
      buttons.current?.querySelector('button:not(:disabled)')?.focus({ preventScroll: true });
    }
  }, [stepped]);

  // Left and right step as the buttons stand: Previous is on the right where the window reads right to left.
  const keys = useRef(null);
  keys.current = (e) => {
    const box = body.current?.closest('.rw-dialog');
    if (!box || e.defaultPrevented || e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
    if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return;
    if (!box.contains(e.target) && e.target !== document.body) return;
    const back = (e.key === 'ArrowLeft') !== (getComputedStyle(box).direction === 'rtl');
    e.preventDefault();
    step(back ? previous : next);
  };
  useEffect(() => {
    const onKey = (e) => keys.current(e);
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  const open = (url) => shell.shell.openExternal({ url }).catch(() => {});
  const title = t('whatsnew.whats-new-rutba', { version: at }).trim();
  // The shared dialog: a dialog to a screen reader, focus taken in and given
  // back, and Escape to close it, as every other dialog has.
  return (
    <Dialog
      title={title}
      width={580}
      className="rw-whatsnew"
      onClose={onClose}
      actions={<>
        <span className="rw-whatsnew-steps" ref={buttons}>
          <Button label={t('common.previous')} className="rw-whatsnew-previous" disabled={!previous} onClick={() => step(previous)} />
          <Button label={t('common.next')} className="rw-whatsnew-next" disabled={!next} onClick={() => step(next)} />
        </span>
        <Button label={t('whatsnew.all-releases')} onClick={() => open(SITE.releases)} />
        <Button label={t('common.close')} primary className="rw-whatsnew-close" onClick={onClose} />
      </>}
    >
      <style>{CSS}</style>
      <span className="rw-whatsnew-said" role="status" aria-live="polite">{stepped ? title : ''}</span>
      <div className="rw-whatsnew-body" ref={body}>
        {blocks === undefined ? (
          <p className="rw-hint">{t('whatsnew.reading-the-notes')}</p>
        ) : blocks === null ? (
          <p>{t('whatsnew.notes-version-releases')}</p>
        ) : (
          <Notes blocks={blocks} />
        )}
      </div>
    </Dialog>
  );
}

const CSS = `
.rw-whatsnew-body { max-height: 62vh; overflow: auto; font-size: 13px; line-height: 1.5; color: var(--ink-2); }
.rw-whatsnew-body p { margin: 8px 0; }
.rw-whatsnew-body p.lead { font-size: 14px; color: var(--ink); margin: 10px 0 4px; }
.rw-whatsnew-body h3 { font-size: 13.5px; font-weight: 650; color: var(--ink); margin: 18px 0 6px; }
.rw-whatsnew-body ul { margin: 6px 0; padding-left: 18px; }
.rw-whatsnew-body li { margin: 5px 0; }
.rw-whatsnew-body strong { color: var(--ink); font-weight: 600; }
.rw-whatsnew-body code { font-family: var(--font-mono, ui-monospace, monospace); font-size: 12px; background: var(--sunken); padding: 0 4px; border-radius: 3px; }
.rw-whatsnew-body table { margin: 8px 0; border-collapse: collapse; }
.rw-whatsnew-body th, .rw-whatsnew-body td { padding: 4px 14px 4px 0; border-bottom: 1px solid var(--line-soft); text-align: start; vertical-align: top; }
.rw-whatsnew-body th { color: var(--ink); font-weight: 600; }
.rw-whatsnew-steps { display: flex; gap: 8px; margin-inline-end: auto; }
.rw-whatsnew-said { position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
`;
