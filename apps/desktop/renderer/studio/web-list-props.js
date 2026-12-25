// The addresses of a web page source, in Properties (S86): pasted several at a
// time, put in order, taken out, with a mark on one that does not answer. Under
// them, whether the source goes to the next by itself (S84).

import React, { useState } from 'react';
import { Button, Field, Icon, Select, t } from '@rutba/office-ui';
import { MAX_ADDRESSES } from '@rutba/studio/stack';
import { addressesOf, movedAddress, readAddresses, withoutAddress } from './web-list.js';

/** The seconds offered between one page and the next. */
const EVERY = [5, 10, 15, 30, 60, 120, 300];

/** The box addresses are pasted in, one on each line. Enter adds them, Shift and Enter starts a line. */
export function AddressBox({ value, onChange, onEnter, ...rest }) {
  return (
    <textarea className="st-web-url st-web-several" rows={3} value={value} placeholder="https://" spellCheck={false} aria-label={t('common.address')} {...rest}
      onChange={(e) => onChange(e.target.value)}
      onKeyDown={(e) => { if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent?.isComposing) { e.preventDefault(); onEnter(); } }} />
  );
}

/** Says which of what was pasted cannot be a source; nothing when all can. */
export function Refused({ refused }) {
  if (!refused.length) return null;
  return <div className="st-web-refused" role="status">{t('studio.web-list.starts-https-only', { address: refused[0].slice(0, 80) })}</div>;
}

export function WebListProps({ s, item, allowLoopback = false }) {
  const [text, setText] = useState('');
  const { addresses } = s.media.web.listOf(item);
  const change = (patch) => s.changeStack((st) => s.withItem(st, item.id, patch));
  const have = addressesOf(item);
  const { urls, refused } = readAddresses(text, { allowLoopback, have });
  const add = () => {
    if (!urls.length) return;
    change({ refs: [...have, ...urls] });
    setText('');
  };
  const every = [...new Set([...EVERY, ...(item.turn > 0 ? [item.turn] : [])])].sort((a, b) => a - b);
  return (
    <>
      <Field label={t('studio.web-list.addresses')} hint={t('studio.web-list.shown-one-time')}>
        <ol className="st-web-list">
          {addresses.map((a, i) => (
            <li key={a.url} className="st-web-row" data-now={a.now ? '1' : '0'} data-silent={a.silent ? '1' : '0'} aria-current={a.now && addresses.length > 1 ? 'true' : undefined}>
              <span className="st-web-name" title={a.url}>{a.name}{a.silent ? <small>{t('studio.not-available')}</small> : null}</span>
              <button type="button" className="st-web-up" disabled={i === 0} title={t('common.move-up')} aria-label={t('studio.web-list.move-name-up', { name: a.name })} onClick={() => change(movedAddress(item, a.url, -1))}><Icon name="chevronUp" size={12} /></button>
              <button type="button" className="st-web-down" disabled={i === addresses.length - 1} title={t('common.move-down')} aria-label={t('studio.web-list.move-name-down', { name: a.name })} onClick={() => change(movedAddress(item, a.url, 1))}><Icon name="chevronDown" size={12} /></button>
              <button type="button" className="st-web-out" disabled={addresses.length === 1} title={t('common.remove')} aria-label={t('studio.web-list.remove-name', { name: a.name })} onClick={() => change(withoutAddress(item, a.url))}><Icon name="close" size={12} /></button>
            </li>
          ))}
        </ol>
      </Field>
      {have.length < MAX_ADDRESSES ? (
        <Field label={t('studio.web-list.add-addresses')}>
          <AddressBox value={text} onChange={setText} onEnter={add} />
          <Refused refused={refused} />
          <Button label={t('common.add')} className="st-web-more" disabled={!urls.length} onClick={add} />
        </Field>
      ) : null}
      <Field label={t('studio.web-list.next-by-itself')} hint={t('studio.web-list.next-each-hint')}>
        <Select className="rw-select st-web-turn" value={String(item.turn || '')} onChange={(e) => { const v = e.target.value; change({ turn: v === 'scene' ? v : Number(v) || undefined }); }}>
          <option value="">{t('common.off')}</option>
          <option value="scene">{t('studio.web-list.each-time-on')}</option>
          {every.map((n) => <option key={n} value={n}>{t('studio.web-list.every-n-seconds', { n })}</option>)}
        </Select>
      </Field>
    </>
  );
}

export const WEB_LIST_CSS = `
.st-web-list { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 2px; max-height: 220px; overflow: auto; }
.st-web-row { display: flex; align-items: center; gap: 2px; padding: 2px 2px 2px 8px; border-radius: 6px; border-inline-start: 3px solid transparent; }
.st-web-row[data-now="1"] { border-inline-start-color: var(--accent); background: var(--n-10, #eceef1); }
.st-web-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 12.5px; }
.st-web-name small { display: block; color: #8a4b05; }
.st-web-row[data-silent="1"] .st-web-name { color: var(--ink-2); }
.st-web-row button { flex: none; width: 24px; height: 24px; padding: 0; border: 0; border-radius: 5px; background: none; color: var(--ink-2); display: grid; place-items: center; cursor: pointer; }
.st-web-row button:hover:not(:disabled) { background: var(--n-20, #e0e3e8); }
.st-web-row button:disabled { opacity: 0.35; cursor: default; }
.st-web-url.st-web-several { height: auto; min-height: 64px; padding: 7px 10px; resize: vertical; white-space: pre; overflow-x: auto; }
.st-web-refused { font-size: 12px; color: #8a4b05; margin: 4px 0; overflow-wrap: anywhere; }
`;
