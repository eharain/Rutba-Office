// The reading pane.
//
// The body is drawn in a sandboxed frame (no scripts, no forms, no same-origin
// access, no navigation) under a policy that blocks every remote fetch until
// the message opens with Safety off or "show" is pressed (pictures.js). The
// frame is then given the message from an address of its own, with a rule of
// its own for pictures: one written into the frame takes the window's rule,
// which fetches nothing from the web. That is where most clients stop. This one also says what it
// blocked and who it belonged to, because "images blocked" is a fact about the
// software and "Mailchimp tried to record that you opened this" is a fact about
// the message, and only the second one is worth a person's attention.

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Button, Icon, Chip, formatWhen, formatBytes, t, tn } from '@rutba/office-ui';
import { bodyDocument, avatarFor, displayName } from './parts.js';
import { SmimeStrip, unsafeDecrypted } from './smime.js';
import { SafetySwitch } from './safety.js';
import { HELD_MARK, pictureState } from './pictures.js';

export default function Reader({
  message,
  zoom = 1,
  insight,
  remote,
  dark,
  plain,
  onRemote,
  // Holds a message's page at an address of its own, for its frame to load: (html) => Promise<{ url }>.
  onFrame = null,
  onSaveAttachment,
  onOpenAttachment,
  onReply,
  onReplyAll,
  onForward,
  onUnsubscribe,
  onSender,
  // The calendar's card for a message with a calendar part (calendar-invite-card.js), drawn above the attachments.
  inviteCard = null,
  onKeepSender,
  inJunk = false,
  onNotJunk,
  onSmimeImport,
  onCertificates,
  notes = null,
  // The Safety switch (safety.js): on, copying and saving wait until it is turned off.
  safety = true,
  onSafety = null,
  safetyNote = null,
  safetyWhy = null,
  onSource = null,
  onPrint = null,
  onBlocked = null,
  onClose = null,
}) {
  const frameRef = useRef(null);
  const [height, setHeight] = useState(600);
  const [showTrackers, setShowTrackers] = useState(false);
  // An encrypted message not signed by someone trusted is drawn as plain text, nothing fetched (EFAIL).
  const guarded = unsafeDecrypted(message.smime);
  const pictures = pictureState({ remote, safety, junk: inJunk || Boolean(insight?.junk), guarded });
  const doc = useMemo(() => bodyDocument(message, { remote: pictures === 'all', safe: pictures === 'safe', dark, plain: plain || guarded }), [message, pictures, dark, plain, guarded]);
  // What the frame is written with until the page is at its address, and if it cannot be: nothing from the web.
  const quiet = useMemo(() => (pictures === 'none' ? doc : bodyDocument(message, { dark, plain: plain || guarded })), [doc, message, pictures, dark, plain, guarded]);
  const [served, setServed] = useState(null);
  useEffect(() => {
    if (pictures === 'none' || !onFrame) return undefined;
    let live = true;
    Promise.resolve(onFrame(doc)).then((r) => { if (live && r?.url) setServed({ doc, url: r.url }); }, () => { /* the message stays readable, without its pictures */ });
    return () => { live = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [doc, pictures]);
  const url = pictures !== 'none' && served?.doc === doc ? served.url : null;
  const blocked = pictures === 'none' && !remote && /data-blocked-remote=/.test(doc);
  const held = pictures === 'safe' ? doc.split(` ${HELD_MARK}`).length - 1 : 0;
  const loaded = remote || (pictures === 'safe' && /(\b(src|srcset|background)\s*=\s*["']?|url\(\s*["']?)\s*https?:/i.test(doc));
  const from = message.from?.[0];
  const avatar = avatarFor(from);

  // The frame has no scripts, so its height is measured from outside once it
  // has laid out. A same-origin read is impossible under the sandbox, so the
  // frame is simply given room and allowed to scroll itself.
  useEffect(() => {
    setHeight(600);
    // The box, not the frame in it: the frame is replaced when its pictures are let through.
    const box = frameRef.current?.parentElement;
    if (!box) return undefined;
    const ro = new ResizeObserver(() => setHeight(box.clientHeight || 600));
    ro.observe(box);
    return () => ro.disconnect();
  }, [message]);

  useEffect(() => setShowTrackers(false), [message]);

  const attachments = (message.attachments || []).filter((a) => !a.inline);
  const recipients = (list) => (list || []).map((r) => r.name || r.address).join(', ');
  const toLine = `${t('mail.reader.to-recipients', { recipients: recipients(message.to) || t('mail.reader.undisclosed') })}${message.cc?.length ? ` · ${t('mail.reader.cc-recipients', { recipients: recipients(message.cc) })}` : ''}`;
  const trackers = insight?.trackers;
  const auth = insight?.auth;

  return (
    <div className="ml-reader" role="article" aria-label={message.subject || t('mail.no-subject')} style={{ zoom: Math.abs(zoom - 1) > 0.001 ? zoom : undefined }}>
      <header className="ml-head">
        <h2>
          {message.flagged ? <Icon name="star" size={16} /> : null}
          <span>{message.subject || t('mail.no-subject')}</span>
        </h2>

        {/* Wraps by the pane's own width: the date and buttons take a second row before the sender's line runs out of room. */}
        <div className="ml-meta ml-meta-read">
          <span className="ml-avatar" style={{ background: avatar.colour }}>{avatar.initial}</span>
          <div className="ml-meta-text">
            <div className="ml-from">
              <button type="button" dir="auto" className="ml-linkchip" style={{ fontSize: 'inherit', padding: 0 }} title={from?.address || displayName(from)} onClick={() => onSender?.(from)}>
                <strong>{displayName(from)}</strong>
              </button>
              {from?.name && from?.address ? <span className="ml-addr" dir="ltr" title={from.address}> &lt;{from.address}&gt;</span> : null}
              {from?.address && onKeepSender ? (
                <button type="button" className="ml-keep" title={t('mail.reader.keep-sender-contacts')} onClick={() => onKeepSender(from)}>
                  <Icon name="contacts" size={13} /> {t('mail.reader.keep')}
                </button>
              ) : null}
            </div>
            <div className="ml-to" title={toLine}>{toLine}</div>
          </div>
          <div className="ml-meta-actions">
            <span className="ml-date">{formatWhen(message.date, { long: true })}</span>
            {onSafety ? <SafetySwitch on={safety} onChange={onSafety} /> : null}
            {/* The buttons move to another row together, not one at a time. */}
            <div className="ml-meta-buttons">
              <Button icon="reply" title={t('common.reply')} className="ml-reply" onClick={onReply} />
              <Button icon="replyAll" title={t('mail.reply-all')} onClick={onReplyAll} />
              <Button icon="forward" title={t('common.forward')} onClick={onForward} />
              {onPrint ? <Button icon="print" title={t('common.print-2')} className="ml-print-btn" onClick={onPrint} /> : null}
              {onSource ? <Button icon="eye" title={t('mail.reader.view-source-whole')} className="ml-source-btn" onClick={onSource} /> : null}
              {onClose ? <Button icon="close" title={t('common.close')} className="ml-reader-close" onClick={onClose} /> : null}
            </div>
          </div>
        </div>

        {inJunk ? (
          <div className="ml-junk-note">
            <Icon name="spam" size={15} />
            <span>{message.junk?.reason ? t('mail.reader.message-junk-because', { reason: message.junk.reason }) : t('mail.message-junk')}</span>
            <Button label={t('mail.not-junk')} onClick={onNotJunk} />
          </div>
        ) : null}
        {safetyNote ? (
          <div className="ml-safety-note" data-why={safetyWhy || undefined}>
            <Icon name="shield" size={15} />
            <span>{safetyNote}</span>
          </div>
        ) : null}
        {inviteCard}
        {attachments.length ? (
          <div className="ml-attachments">
            {attachments.map((a, i) => {
              const index = message.attachments.indexOf(a);
              return (
                <button
                  key={`${a.filename}-${i}`}
                  type="button"
                  className="ml-attachment"
                  onClick={() => onOpenAttachment?.(index, a)}
                  onContextMenu={(e) => {
                    e.preventDefault();
                    if (safety && onBlocked) onBlocked();
                    else onSaveAttachment(index);
                  }}
                  title={safety && onBlocked ? t('mail.reader.name-click-open-turn', { name: a.filename }) : t('mail.reader.name-click-open', { name: a.filename })}
                >
                  <Icon name="attach" size={14} />
                  <span className="name" dir="auto">{a.filename}</span>
                  <span className="size">{formatBytes(a.size)}</span>
                  {a.damaged ? <span className="damaged">{t('common.damaged')}</span> : null}
                </button>
              );
            })}
            {attachments.length > 1 ? (
              <button type="button" className="ml-attachment ml-save-all" onClick={() => (safety && onBlocked ? onBlocked() : onSaveAttachment('all'))}>
                <Icon name="download" size={13} />
                <span className="name">{t('mail.reader.save-all')}</span>
              </button>
            ) : null}
          </div>
        ) : null}
        {/* An attached invoice's or receipt's details, read when the message is opened (docnote.js). */}
        {notes}

        {/*
          One strip, three facts: whether anyone is watching, whether the sender
          checks out, and whether there is a way off the list. Each is only shown
          when there is something to say about it.
        */}
        <div className="ml-strip">
          {blocked || held ? (
            <button type="button" className="ml-badge act warn" onClick={onRemote}>
              <Icon name="shield" size={13} />
              <span>
                {held || trackers?.watching
                  ? tn(held || trackers.watching, 'mail.reader.count-tracker-blocked')
                  : t('mail.reader.remote-images')}
              </span>
              <span style={{ opacity: 0.7 }}>· {t('mail.reader.show')}</span>
            </button>
          ) : loaded ? (
            <span className="ml-badge">
              <Icon name="eye" size={13} />
              <span>{t('mail.reader.images-loaded')}</span>
            </span>
          ) : null}

          {trackers?.hosts?.length ? (
            <button type="button" className="ml-badge act" onClick={() => setShowTrackers((s) => !s)}>
              <Icon name="globe" size={13} />
              <span>
                {trackers.networks.length
                  ? trackers.networks.slice(0, 2).join(', ') + (trackers.networks.length > 2 ? ` +${trackers.networks.length - 2}` : '')
                  : tn(trackers.hosts.length, 'mail.reader.count-remote-host')}
              </span>
              <Icon name={showTrackers ? 'chevronUp' : 'chevronDown'} size={12} />
            </button>
          ) : null}

          {auth?.known ? (
            <span className={`ml-badge ${auth.ok ? 'good' : 'bad'}`} title={`SPF ${auth.spf || '—'} · DKIM ${auth.dkim || '—'} · DMARC ${auth.dmarc || '—'}`}>
              <Icon name={auth.ok ? 'lock' : 'info'} size={13} />
              <span>{auth.summary}</span>
            </span>
          ) : null}

          {insight?.unsubscribe ? (
            <button type="button" className="ml-badge act" onClick={() => onUnsubscribe?.(insight.unsubscribe)}>
              <Icon name="close" size={13} />
              <span>{t('mail.unsubscribe')}</span>
            </button>
          ) : null}

          {insight?.bulk && !insight?.unsubscribe ? (
            <span className="ml-badge">
              <Icon name="inbox" size={13} />
              <span>{t('mail.reader.bulk-mail')}</span>
            </span>
          ) : null}
        </div>

        {showTrackers && trackers?.hosts?.length ? (
          <div className="ml-trackers">
            {trackers.hosts.map((h) => (
              <div key={h.host} className="ml-tracker">
                <Icon name={h.pixels ? 'eye' : 'image'} size={13} />
                <span className="host">{h.host}</span>
                {h.network ? <span className="net">{h.network}</span> : null}
                {h.sameAsSender ? <Chip>{t('mail.reader.senders-own')}</Chip> : null}
                {h.pixels ? <span className="pix">{tn(h.pixels, 'mail.reader.count-tracking-pixel')}</span> : null}
              </div>
            ))}
          </div>
        ) : null}
      </header>

      {message.smime ? <SmimeStrip smime={message.smime} from={from?.address || ''} onImport={onSmimeImport} onCertificates={onCertificates} /> : null}

      <div className="ml-body">
        {/*
          sandbox with one token: no scripts, no forms, no same-origin, no
          top-level navigation. The frame draws, and a person's click on a link
          may ask for a window (allow-popups). The window refuses every one
          and hands the link to Mail, which opens it in the browser or warns
          first. With no scripts, nothing but a click can ask.
        */}
        {/* A new frame for each address, so none is left in the window's history. */}
        <iframe
          key={url || 'written'}
          ref={frameRef}
          title={t('mail.message')}
          sandbox="allow-popups"
          referrerPolicy="no-referrer"
          data-pictures={pictures}
          {...(url ? { src: url } : { srcDoc: quiet })}
          style={{ height }}
        />
      </div>

      {message.internetHeaders || message.headers?.length ? (
        <details className="ml-headers">
          <summary>{t('mail.reader.message-headers')}</summary>
          <pre className="selectable">
            {message.internetHeaders || (message.headers || []).map((h) => `${h.name}: ${h.value}`).join('\n')}
          </pre>
        </details>
      ) : null}
    </div>
  );
}
