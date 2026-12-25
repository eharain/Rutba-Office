// Writing a message.
//
// A compose window is where a mail client is most often disappointing: plain
// text only, no way to attach without a file dialog dance, no second thought
// once Send is pressed. This one writes rich text, takes attachments by drop or
// by dialog, keeps a signature, and — because everybody has sent the wrong mail
// to the wrong person — never sends immediately. Send puts the message in a
// queue with a few seconds on it, and those seconds belong to the sender.
//
// The editor is a contentEditable with execCommand behind it. That interface is
// deprecated on paper and is still what every web mail client in the world uses
// for compose, because the alternative — a full document model — is the Word
// editor next door, and a reply does not need one.

import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Button, Field, Input, Icon, Select, Separator, formatBytes, formatWhen, t } from '@rutba/office-ui';
import { textToHtml, htmlToText, LinkRow, selectionIn } from './richtext.js';
import { swapSignature, signatureBlockHtml, signatureTextToHtml, SIGNATURE_ATTR } from '@rutba/mailbox/signature';
import { pathOf } from '@rutba/office-shell/client';
import { scheduleChoices, parseCustomSchedule } from '@rutba/mailbox/schedule';
import { writeMailbox } from '@rutba/mailbox/recipients';
import { SecurityRow } from './smime.js';
import { avatarFor } from './parts.js';
import { opensAsMessage } from './compose-place.js';

const exec = (command, value) => {
  try {
    document.execCommand(command, false, value);
  } catch {
    /* a command this engine does not know; the text is unharmed */
  }
};

/**
 * An address line that completes as you type: the cards in Contacts first,
 * then the people mail has seen, once each. The token under the caret is
 * what is matched; picking one replaces it with "Name <address>" and a comma.
 */
function AddressInput({ value, onChange, shell, placeholder, autoFocus }) {
  const [hits, setHits] = useState([]);
  const [on, setOn] = useState(-1);
  const [open, setOpen] = useState(false);
  const timer = useRef(null);
  const tokenOf = (text) => {
    const parts = String(text || '').split(',');
    return { head: parts.slice(0, -1).map((s) => s.trim()).filter(Boolean), tail: (parts[parts.length - 1] || '').trim() };
  };
  const lookup = (text) => {
    clearTimeout(timer.current);
    const { tail } = tokenOf(text);
    if (tail.length < 2 || !shell?.contacts) {
      setHits([]);
      setOpen(false);
      return;
    }
    timer.current = setTimeout(async () => {
      try {
        const found = await shell.contacts.suggest({ query: tail, limit: 8 });
        setHits(found);
        setOn(found.length ? 0 : -1);
        setOpen(found.length > 0);
      } catch {
        setHits([]);
      }
    }, 120);
  };
  const pick = (hit) => {
    const { head } = tokenOf(value);
    // The name is quoted as it needs: it stays one recipient, and is never read as the address.
    const piece = writeMailbox(hit.name !== hit.email ? hit.name : '', hit.email);
    onChange([...head, piece].join(', ') + ', ');
    setHits([]);
    setOpen(false);
  };
  const onKeyDown = (e) => {
    if (!open || !hits.length) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); setOn((i) => (i + 1) % hits.length); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setOn((i) => (i - 1 + hits.length) % hits.length); }
    else if (e.key === 'Enter' || e.key === 'Tab') { if (on >= 0) { e.preventDefault(); pick(hits[on]); } }
    else if (e.key === 'Escape') { e.preventDefault(); setOpen(false); }
  };
  return (
    <div className="ml-address">
      <Input value={value || ''} placeholder={placeholder} autoFocus={autoFocus} onChange={(e) => { onChange(e.target.value); lookup(e.target.value); }} onKeyDown={onKeyDown} onBlur={() => setTimeout(() => setOpen(false), 150)} />
      {open ? (
        <div className="ml-suggest" role="listbox">
          {hits.map((h, i) => (
            <button type="button" key={h.email} className={i === on ? 'on' : ''} onMouseDown={(e) => { e.preventDefault(); pick(h); }}>
              <span className="n">{h.name || h.email}</span>
              {h.name ? <span className="e">{h.email}</span> : null}
              <span className="s">{h.source === 'contacts' ? t('mail.compose.contact') : t('mail.mail')}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

/** What a message says, to tell whether it has changed since it was opened. */
const sameness = (d) => JSON.stringify([d.to || '', d.cc || '', d.bcc || '', d.subject || '', d.text || '', (d.attachments || []).length, d.accountId || '', Boolean(d.smime?.sign), Boolean(d.smime?.encrypt)]);

/** How it is formatted, without the break a browser leaves behind in an emptied line. */
const formatting = (html) => String(html || '').replace(/<br\s*\/?>$/i, '');

/**
 * Where the message is written (`place`): 'docked' in the reading pane, in
 * place of the message read there, as Outlook writes a reply; 'full', the
 * whole window below its title bar (owner, 2026-10-20: "the email reply is
 * still in a model dialog it should have conversion to full view"); or
 * 'window', a window of its own (owner, 2026-10-21: "email compose window
 * should be dockable as the read pane is and should also expand to a
 * separate window as the read email window does"). `onPlace(next)` moves it
 * between docked and full, and the window remembers the choice;
 * `onPopOut(draft)` hands it, as written, to a window of its own.
 *
 * A draft opened to be finished (compose-place.js) is laid out as the message
 * it is, with the reader's header, editable: `onFullView()` moves it to a
 * window of its own (`ownWindow` there, in the content area as a message read
 * in its own window is), and `onChanged()` says something in it has changed.
 */
export default function Compose({ draft, accounts, accountId, onAccount, onChange, onClose, onSend, onSaveDraft, shell, toast, identities = [], onCertificates, place = 'docked', onPlace = null, onPopOut = null, handle = null, onShut = null, onFullView = null, onChanged = null, ownWindow = false }) {
  const asMessage = opensAsMessage(draft);
  const bodyRef = useRef(null);
  const [rich, setRich] = useState(draft.rich !== false);
  const [showCc, setShowCc] = useState(Boolean(draft.cc || draft.bcc));
  const [scheduling, setScheduling] = useState(false);
  const [customAt, setCustomAt] = useState('');
  const account = accounts.find((a) => a.id === accountId);
  const [linking, setLinking] = useState(null);

  // Changing the From account swaps its signature in place of the one that
  // was there — but only the block itself, and only when it is still exactly
  // what was inserted. Anything else about the body, including a signature
  // the person has since edited, is left alone. A rich body's block is the
  // element marked as the signature, compared as it went in; the rest of the
  // body, and its formatting, is not touched.
  const signatureOf = (a) => ({ text: a?.signature || '', html: a?.signatureHtml || signatureTextToHtml(a?.signature || '') });
  const prevSignature = useRef(signatureOf(account));
  useEffect(() => {
    const next = signatureOf(accounts.find((a) => a.id === accountId));
    const old = prevSignature.current;
    prevSignature.current = next;
    if (old.text === next.text && old.html === next.html) return;
    const el = bodyRef.current;
    if (rich && el) {
      const block = el.querySelector(`[${SIGNATURE_ATTR}]`);
      // A template's content is inert: the old block is compared without
      // a picture in it being fetched.
      const was = document.createElement('template');
      was.innerHTML = signatureBlockHtml(old.html);
      if (block && was.content.firstElementChild && block.outerHTML === was.content.firstElementChild.outerHTML) {
        if (next.html) block.outerHTML = signatureBlockHtml(next.html);
        else block.remove();
      }
    } else {
      const current = draft.text || '';
      const swapped = swapSignature(current, old.text, next.text);
      if (swapped !== current) onChange({ ...draft, text: swapped });
    }
    // Only the account switch itself should trigger this — not every
    // keystroke, and not a stray re-render of the accounts list.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [accountId]);

  // The editor is uncontrolled on purpose: writing innerHTML back on every
  // keystroke destroys the caret, and a compose box that loses your place after
  // every letter is worse than no formatting at all. It is seeded once, and read
  // when the message is sent.
  const seeded = useRef(null);
  useEffect(() => {
    const el = bodyRef.current;
    if (!el || !rich) return;
    if (el.innerHTML.trim() === '') el.innerHTML = draft.html || (draft.text ? textToHtml(draft.text) : '');
    // The formatting as the editor first had it, as the browser writes it.
    if (seeded.current === null) seeded.current = el.innerHTML;
    // Put the caret at the top, above any quoted reply, which is where the
    // person is about to type.
    const range = document.createRange();
    range.setStart(el, 0);
    range.collapse(true);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    el.focus();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rich, place]);

  const collect = useCallback(() => {
    const el = bodyRef.current;
    const html = rich && el ? el.innerHTML : null;
    return {
      ...draft,
      rich,
      html: rich ? html : null,
      text: rich ? htmlToText(html) : draft.text || '',
      accountId,
    };
  }, [draft, rich, accountId]);

  // What was opened, once the editor is seeded (the effect above runs first), and
  // the window's way to ask for the message as it stands and whether it changed.
  const opened = useRef(null);
  // A draft typed in is a change, though it may read the same again.
  const typedIn = useRef(false);
  useEffect(() => {
    opened.current = sameness(collect());
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  // Changed since it was opened: what it says, or only how it is formatted.
  const changed = useCallback((now) => Boolean(draft.unsaved) || typedIn.current || sameness(now) !== opened.current
    || (now.html !== null && formatting(now.html) !== formatting(seeded.current)), [draft.unsaved]);
  useEffect(() => {
    if (!handle) return undefined;
    handle.current = () => {
      const now = collect();
      return { draft: now, changed: changed(now) };
    };
    return () => { handle.current = null; };
  }, [handle, collect, changed]);
  const typed = () => {
    if (!asMessage) return;
    typedIn.current = true;
    onChanged?.();
  };
  // A change that is not typing: a recipient picked from the list, a file attached or taken off.
  const fields = sameness({ ...draft, text: '', accountId });
  const fieldsAtOpen = useRef(fields);
  useEffect(() => {
    if (asMessage && fields !== fieldsAtOpen.current) onChanged?.();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [fields]);

  // Plain text and back keep what was typed: the editor's words go into the
  // plain body, and the plain body seeds the editor again.
  const toPlain = () => {
    const el = bodyRef.current;
    if (el) onChange({ ...draft, text: htmlToText(el.innerHTML), html: null });
    setRich(false);
  };
  const toRich = () => {
    onChange({ ...draft, html: null });
    setRich(true);
  };
  const keepSelection = (e) => e.preventDefault();

  const attach = useCallback(async () => {
    const paths = await shell.dialog.open({ title: t('mail.compose.attach-files'), multiple: true });
    if (!paths?.length) return;
    const added = [];
    for (const p of paths) {
      const name = String(p).split(/[\\/]/).pop();
      let size = 0;
      try {
        size = (await shell.fs.stat({ path: p }))?.size ?? 0;
      } catch {
        /* a file we cannot stat is still worth attaching */
      }
      added.push({ filename: name, path: p, size });
    }
    onChange({ ...draft, attachments: [...(draft.attachments || []), ...added] });
  }, [shell, draft, onChange]);

  const total = (draft.attachments || []).reduce((n, a) => n + (a.size || 0), 0);
  const title = draft.subject ? t('mail.compose.message-subject', { subject: draft.subject }) : t('mail.new-message');
  // What is typed is put in the draft first, and that it was changed: the editor is drawn again in the
  // other place, and would otherwise take what it then holds for what was opened (B158).
  const asItStands = () => {
    const now = collect();
    return { ...now, unsaved: changed(now) };
  };
  const switchView = (next) => { onChange(asItStands()); onPlace?.(next); };
  const buttons = (
    <>
      <Button label={t('common.discard')} onClick={onClose} />
      <Button label={t('mail.compose.save-draft')} onClick={() => onSaveDraft(collect())} />
      <Button icon="clock" label={t('mail.compose.send-later')} disabled={!draft.to} onClick={() => setScheduling((s) => !s)} />
      <Button primary icon="send" label={t('common.send')} disabled={!draft.to} onClick={() => onSend(collect(), null)} />
    </>
  );
  const sender = (
    <>
        {accounts.length > 1 ? (
          <Field label={t('common.from')}>
            <Select value={accountId || ''} onChange={(e) => onAccount(e.target.value)}>
              {accounts.map((a) => (
                <option key={a.id} value={a.id}>
                  {a.name ? `${a.name} <${a.email}>` : a.email}
                </option>
              ))}
            </Select>
          </Field>
        ) : (
          <Field label={t('common.from')}>
            <Input value={account ? `${account.name || ''} <${account.email}>` : ''} disabled />
          </Field>
        )}
    </>
  );
  const recipients = (
    <>
        <Field label={t('common.to')}>
          <div className="ml-to-row">
            <span className="grow">
              <AddressInput
                autoFocus
                shell={shell}
                value={draft.to || ''}
                onChange={(to) => onChange({ ...draft, to })}
                placeholder="someone@example.com, another@example.com" // words-ok: example addresses
              />
            </span>
            <button type="button" className={`ml-linkchip${showCc ? ' on' : ''}`} onClick={() => setShowCc((s) => !s)}>
              {t('mail.compose.cc-bcc')}
            </button>
          </div>
        </Field>

        {showCc ? (
          <>
            <Field label={t('common.cc')}>
              <AddressInput shell={shell} value={draft.cc || ''} onChange={(cc) => onChange({ ...draft, cc })} />
            </Field>
            <Field label={t('common.bcc')} hint={t('mail.compose.nobody-line-visible')}>
              <AddressInput shell={shell} value={draft.bcc || ''} onChange={(bcc) => onChange({ ...draft, bcc })} />
            </Field>
          </>
        ) : null}
    </>
  );
  const rest = (
    <>
        <Field label={t('mail.security')}>
          <SecurityRow
            value={draft.smime || {}}
            identity={identities.find((i) => (i.emails || [i.email]).includes(String(account?.email || '').toLowerCase())) || null}
            onChange={(smime) => onChange({ ...draft, smime })}
            onCertificates={onCertificates}
          />
        </Field>

        {rich ? (
          <div className="ml-compose-editor">
            <div className="ml-toolbar">
              <Button icon="bold" title={t('common.bold')} onClick={() => exec('bold')} />
              <Button icon="italic" title={t('common.italic')} onClick={() => exec('italic')} />
              <Button icon="underline" title={t('common.underline')} onClick={() => exec('underline')} />
              <Button icon="strike" title={t('common.strikethrough')} onClick={() => exec('strikeThrough')} />
              <Separator />
              <Button icon="listBullet" title={t('mail.compose.bulleted-list')} onClick={() => exec('insertUnorderedList')} />
              <Button icon="listNumber" title={t('mail.compose.numbered-list')} onClick={() => exec('insertOrderedList')} />
              <Button icon="alignLeft" title={t('common.align-left-2')} onClick={() => exec('justifyLeft')} />
              <Button icon="alignCenter" title={t('common.centre')} onClick={() => exec('justifyCenter')} />
              <Separator />
              <Button icon="link" title={t('mail.compose.insert-link')} onMouseDown={keepSelection} onClick={() => setLinking({ range: selectionIn(bodyRef.current) })} />
              <Button icon="formula" title={t('mail.compose.quote')} onClick={() => exec('formatBlock', 'blockquote')} />
              <Button icon="undo" title={t('common.clear-formatting')} onClick={() => exec('removeFormat')} />
              <Separator />
              <Button icon="attach" label={t('common.attach')} onClick={attach} />
              <Button icon="file" title={t('common.plain-text')} onClick={toPlain} />
            </div>
            {linking ? <LinkRow editor={bodyRef.current} range={linking.range} onDone={() => setLinking(null)} /> : null}
            <div
              ref={bodyRef}
              className="ml-rich"
              contentEditable
              suppressContentEditableWarning
              spellCheck
              onDrop={(e) => {
                const dropped = [...(e.dataTransfer?.files || [])].map((f) => ({ filename: f.name, path: pathOf(f), size: f.size })).filter((f) => f.path);
                if (!dropped.length) return;
                e.preventDefault();
                // The window has a drop handler of its own, which imports a
                // file dropped on Mail as an archive: a file dropped onto a
                // message is an attachment and goes no further.
                e.stopPropagation();
                onChange({ ...draft, attachments: [...(draft.attachments || []), ...dropped] });
              }}
            />
          </div>
        ) : (
          <Field label={t('mail.message')}>
            <div className="ml-toolbar">
              <Button icon="attach" label={t('common.attach')} onClick={attach} />
              <Button icon="word" label={t('mail.compose.rich-text')} onClick={toRich} />
            </div>
            <textarea
              className="rw-input ml-compose-body"
              value={draft.text || ''}
              onChange={(e) => onChange({ ...draft, text: e.target.value })}
            />
          </Field>
        )}

        {draft.attachments?.length ? (
          <div className="ml-files">
            {draft.attachments.map((a, i) => (
              <span key={`${a.filename}-${i}`} className="ml-attachment">
                <Icon name="attach" size={13} />
                <span className="name">{a.filename}</span>
                <span className="size">{formatBytes(a.size || 0)}</span>
                <button
                  type="button"
                  className="ml-linkchip"
                  title={t('common.remove')}
                  onClick={() => onChange({ ...draft, attachments: draft.attachments.filter((_, n) => n !== i) })}
                >
                  <Icon name="close" size={11} />
                </button>
              </span>
            ))}
            <span className="ml-badge">{t('mail.compose.size-in-total', { size: formatBytes(total) })}</span>
          </div>
        ) : null}

        {scheduling ? (
          <div className="ml-found">
            {scheduleChoices().map((choice) => (
              <button key={choice.id} type="button" className="ml-found-item" onClick={() => onSend(collect(), choice.at.toISOString())}>
                <span className="ml-found-logo">
                  <Icon name="clock" size={15} />
                </span>
                <span className="grow">
                  <div className="who">{{ tonight: t('mail.compose.later-today-9pm'), 'tomorrow-morning': t('mail.compose.tomorrow-morning'), 'tomorrow-afternoon': t('mail.compose.tomorrow-afternoon'), monday: t('mail.compose.monday-morning-8am') }[choice.id] || choice.label}</div>
                  <div className="what">{choice.at.toLocaleString()}</div>
                </span>
                <Icon name="chevronRight" size={14} />
              </button>
            ))}
            <div className="ml-found-item" style={{ cursor: 'default' }}>
              <span className="ml-found-logo">
                <Icon name="clock" size={15} />
              </span>
              <span className="grow">
                <div className="who">{t('mail.compose.pick-date-time')}</div>
                <input
                  type="datetime-local"
                  className="rw-input ml-schedule-custom"
                  value={customAt}
                  onChange={(e) => setCustomAt(e.target.value)}
                />
              </span>
              <Button
                label={t('mail.compose.schedule')}
                disabled={!parseCustomSchedule(customAt)}
                onClick={() => {
                  const at = parseCustomSchedule(customAt);
                  if (at) onSend(collect(), at.toISOString());
                }}
              />
            </div>
            <p className="rw-hint" style={{ margin: 0 }}>
              {t('mail.compose.times-computers-own')}
            </p>
          </div>
        ) : null}
    </>
  );
  const form = (
      <div className="ml-form">
        {sender}

        {recipients}

        <Field label={t('common.subject')}>
          <Input value={draft.subject || ''} onChange={(e) => onChange({ ...draft, subject: e.target.value })} />
        </Field>

        {rest}
      </div>
  );

  const popOut = onPopOut ? <Button icon="window" label={t('mail.compose.pop-out')} className="ml-compose-popout" title={t('mail.compose.write-window-own')} onClick={() => onPopOut(asItStands())} /> : null;

  // Close: what was changed is kept in Drafts (Discard is the one that lets it go), and the place is left empty.
  const shut = onShut ? <Button icon="close" title={t('common.close')} className="ml-compose-close" onClick={onShut} /> : null;

  if (asMessage) {
    // The reader's header: the subject its heading, who it is from and for under it, the date it was saved.
    const from = { name: account?.name, address: account?.email };
    const avatar = avatarFor(from);
    return (
      <div className={`ml-compose ml-compose-draft ml-compose-docked${ownWindow ? ' alone' : ''}`} role="region" aria-label={title} onInput={typed}>
        <header className="ml-head">
          <h2>
            <input
              className="ml-draft-subject"
              aria-label={t('common.subject')}
              placeholder={t('common.subject')}
              value={draft.subject || ''}
              onChange={(e) => onChange({ ...draft, subject: e.target.value })}
            />
          </h2>
          <div className="ml-meta">
            <span className="ml-avatar" style={{ background: avatar.colour }}>{avatar.initial}</span>
            <div className="ml-meta-text">
              {accounts.length > 1 ? (
                sender
              ) : (
                <div className="ml-draft-from ml-from">
                  <strong dir="auto" title={from.address}>{from.name || from.address}</strong>
                  {from.name && from.address ? <span className="ml-addr" dir="ltr" title={from.address}> &lt;{from.address}&gt;</span> : null}
                </div>
              )}
              {recipients}
            </div>
            {draft.savedAt ? <span className="ml-date">{formatWhen(draft.savedAt, { long: true })}</span> : null}
            <span className="ml-draft-actions">
              {onFullView ? <Button icon="maximize" label={t('mail.compose.full-view')} className="ml-compose-full" title={t('mail.compose.write-window-own')} onClick={() => onFullView()} /> : null}
              {buttons}
              {shut}
            </span>
          </div>
        </header>
        <div className="ml-compose-page-body">
          <div className="ml-form">{rest}</div>
        </div>
      </div>
    );
  }

  if (place === 'docked') {
    return (
      <div className="ml-compose ml-compose-docked" role="region" aria-label={title}>
        <div className="ml-compose-page-head">
          <h2>{title}</h2>
          <span className="grow" />
          {popOut}
          {onPlace ? <Button icon="maximize" label={t('mail.compose.full-view')} className="ml-compose-full" title={t('mail.compose.write-whole-window')} onClick={() => switchView('full')} /> : null}
          {buttons}
          {shut}
        </div>
        <div className="ml-compose-page-body">{form}</div>
      </div>
    );
  }

  return (
    <div className={`ml-compose ml-compose-page${place === 'window' ? ' alone' : ''}`} role="dialog" aria-modal="true" aria-label={title}>
      <div className="ml-compose-page-head">
        <h2>{title}</h2>
        <span className="grow" />
        {popOut}
        {onPlace && place === 'full' ? <Button icon="restore" label={t('mail.smaller')} className="ml-compose-small" title={t('mail.compose.write-reading-pane')} onClick={() => switchView('docked')} /> : null}
        {buttons}
        {shut}
      </div>
      <div className="ml-compose-page-body">{form}</div>
    </div>
  );
}
