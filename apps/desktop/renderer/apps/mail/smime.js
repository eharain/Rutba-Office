// Signed and encrypted mail in the Mail window: the strip over a message that
// says who signed it and whether it can be trusted, or that it is encrypted
// and how it was opened; the Certificates dialog where a person imports their
// own certificate (a .p12 or .pfx) and other people's; and the Sign and
// Encrypt choices of a new message.
//
// The engine is @rutba/mailbox/smime behind the main process's mail-smime.js;
// this is only what the window shows of it. Nothing is asked of any server:
// revocation is not checked, and the strip says so.

import React, { useCallback, useEffect, useState } from 'react';
import { unsafeDecrypted } from './parts.js';
import { Button, Dialog, Field, Input, Icon, formatWhen, t } from '@rutba/office-ui';

const day = (iso) => (iso ? new Date(iso).toLocaleDateString(undefined, { year: 'numeric', month: 'long', day: 'numeric' }) : '');
const who = (s) => (s ? (s.email ? `${s.name} <${s.email}>` : s.name) : t('mail.smime.an-unknown-signer'));

/** The sentence for a signature, by what was found. */
function signedSentence(signed, from) {
  const name = who(signed.signer);
  switch (signed.status) {
    case 'valid':
      return t('mail.smime.signed-name-signature', { name });
    case 'other-sender':
      return t('mail.smime.signed-name-not', { name, email: signed.signer?.email || signed.signer?.name || '', from });
    case 'no-from':
      return t('mail.smime.signed-name-message', { name });
    case 'changed':
      return t('mail.smime.signed-name-message-changed', { name });
    case 'bad-signature':
      return t('mail.smime.signature-does-not');
    case 'untrusted':
      return t('mail.smime.signed-name-message-not-changed', { name });
    case 'expired':
      return t('mail.smime.signed-name-message-not', { name });
    case 'not-for-mail':
      return t('mail.smime.signed-name-certificate', { name });
    case 'no-certificate':
      return t('mail.smime.message-signed-signers');
    case 'damaged':
      return t('mail.smime.signature-damaged-cannot');
    default:
      return t('mail.smime.message-signed-way');
  }
}

/** The sentence for an encrypted message. */
function encryptedSentence(encrypted) {
  switch (encrypted.status) {
    case 'decrypted':
      return t('mail.smime.encrypted-cipher-opened', { cipher: encrypted.cipher, email: encrypted.recipient?.email || encrypted.recipient?.name || '' });
    case 'no-identity':
      return t('mail.smime.message-encrypted-no');
    case 'damaged':
      return t('mail.smime.message-encrypted');
    default:
      return t('mail.smime.message-encrypted-way');
  }
}

const GOOD = new Set(['valid']);

// Is a decrypted message one whose words must not be drawn as a web page (EFAIL): the rule is in
// parts.js, where the print page reads it too.
export { unsafeDecrypted };

/**
 * The strip over a signed or encrypted message.
 * @param {{ smime: { signed, encrypted, error?, certificateChanged? }, from?: string, onImport?: () => void, onCertificates?: () => void }} props
 */
export function SmimeStrip({ smime, from = '', onImport, onCertificates }) {
  const [open, setOpen] = useState(false);
  if (!smime) return null;
  if (smime.error) {
    return (
      <div className="ml-smime caution" data-signed="" data-encrypted="" data-error={smime.error}>
        <div className="ml-smime-row">
          <Icon name="info" size={15} />
          <span className="ml-smime-text">
            {smime.error === 'too-large' ? t('mail.smime.message-too-large') : t('mail.smime.messages-signature')}
          </span>
        </div>
      </div>
    );
  }
  if (!smime.signed && !smime.encrypted) return null;
  const { signed, encrypted } = smime;
  const cautions = [...(signed?.cautions || []), ...(encrypted?.cautions || [])];
  const bad = (signed && !GOOD.has(signed.status)) || (encrypted && encrypted.status !== 'decrypted') || cautions.length > 0 || Boolean(smime.certificateChanged);
  const warn = signed && ['changed', 'bad-signature', 'damaged'].includes(signed.status);
  return (
    <div className={`ml-smime${warn ? ' bad' : bad ? ' caution' : ' good'}`} data-signed={signed?.status || ''} data-encrypted={encrypted?.status || ''} data-cautions={cautions.join(' ')}>
      {encrypted ? (
        <div className="ml-smime-row ml-smime-encrypted">
          <Icon name="lock" size={15} />
          <span className="ml-smime-text">
            {encryptedSentence(encrypted)}
            {encrypted.cautions?.includes('weak-cipher') ? ` ${t('mail.smime.cipher-too-weak')}` : ''}
            {unsafeDecrypted(smime) ? ` ${t('mail.smime.shown-plain-text')}` : ''}
          </span>
          {encrypted.status === 'no-identity' && onImport ? (
            <button type="button" className="ml-smime-import" onClick={onImport}>
              {t('mail.smime.import')}
            </button>
          ) : null}
        </div>
      ) : null}
      {signed ? (
        <div className="ml-smime-row ml-smime-signed">
          <Icon name={warn ? 'info' : 'shield'} size={15} />
          <span className="ml-smime-text">
            {signedSentence(signed, from)}
            {signed.cautions?.includes('sha1') ? ` ${t('mail.smime.signed-sha-1')}` : ''}
            {smime.certificateChanged ? ` ${t('mail.smime.certificate-not-one', { email: smime.certificateChanged.email })}` : ''}
          </span>
          {signed.signer ? (
            <button type="button" className="ml-smime-more" aria-expanded={open} onClick={() => setOpen((o) => !o)}>
              {open ? t('mail.smime.fewer-details') : t('common.details')}
            </button>
          ) : null}
        </div>
      ) : null}
      {signed?.signer && open ? (
        <dl className="ml-smime-details">
          <dt>{t('mail.smime.signed-by')}</dt>
          <dd>{who(signed.signer)}</dd>
          {signed.signedAt ? (
            <>
              <dt>{t('mail.smime.signed-on')}</dt>
              <dd>{formatWhen(signed.signedAt)}</dd>
            </>
          ) : null}
          <dt>{t('mail.smime.issued-by')}</dt>
          <dd>{signed.signer.issuer}</dd>
          <dt>{t('mail.smime.valid')}</dt>
          <dd>{t('common.from-to-to', { from: day(signed.signer.validFrom), to: day(signed.signer.validTo) })}</dd>
          {signed.trustedBy ? (
            <>
              <dt>{t('mail.smime.trusted-through')}</dt>
              <dd>{signed.trustedBy}</dd>
            </>
          ) : null}
          <dt>{t('mail.smime.thumbprint')}</dt>
          <dd dir="ltr" className="ml-smime-thumb">{signed.signer.thumbprint}</dd>
        </dl>
      ) : null}
      {signed ? (
        <div className="ml-smime-note">
          {t('mail.smime.revocation-not-checked')}
          {onCertificates ? (
            <button type="button" className="ml-smime-certs" onClick={onCertificates}>
              {t('mail.smime.certificates')}
            </button>
          ) : null}
        </div>
      ) : null}
    </div>
  );
}

/**
 * Certificates for signed and encrypted mail: one's own (with their keys, from
 * a .p12 or .pfx) and other people's (kept from their signed mail, or
 * imported from a .cer).
 */
export function CertificatesDialog({ shell, onClose, toast, start = null }) {
  const [identities, setIdentities] = useState([]);
  const [others, setOthers] = useState({});
  const [held, setHeld] = useState({});
  const [path, setPath] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  const load = useCallback(async () => {
    setIdentities(await shell.mail.smimeIdentities());
    setOthers(await shell.mail.smimeCertificates());
    setHeld(await shell.mail.pendingCertificates());
  }, [shell]);
  useEffect(() => {
    load().catch(() => {});
  }, [load]);
  useEffect(() => {
    if (start === 'import') document.querySelector('.ml-cert-path input')?.focus();
  }, [start]);

  const browse = async () => {
    const paths = await shell.dialog.open({ title: t('mail.smime.import-your'), filters: [{ name: t('mail.smime.certificates-keys'), extensions: ['p12', 'pfx'] }, { name: t('common.all-files'), extensions: ['*'] }] });
    if (paths?.[0]) setPath(paths[0]);
  };
  const importOwn = async () => {
    setBusy(true);
    setError('');
    try {
      const got = await shell.mail.importIdentity({ path, password });
      setPassword('');
      setPath('');
      toast?.(t('mail.smime.imported-certificate', { email: got.email || got.name }));
      await load();
    } catch (err) {
      setError(err.message);
    } finally {
      setBusy(false);
    }
  };
  const importOther = async () => {
    const paths = await shell.dialog.open({ title: t('mail.smime.import-a-certificate'), filters: [{ name: t('mail.certificates'), extensions: ['cer', 'crt', 'pem', 'der'] }, { name: t('common.all-files'), extensions: ['*'] }] });
    if (!paths?.[0]) return;
    try {
      await shell.mail.importCertificate({ path: paths[0] });
      await load();
    } catch (err) {
      setError(err.message);
    }
  };
  const remove = async (thumbprint) => {
    await shell.mail.removeIdentity({ thumbprint });
    await load();
  };

  const people = Object.entries(others).filter(([email]) => !identities.some((i) => i.emails?.includes(email)));
  return (
    <Dialog title={t('mail.smime.certificates-signed')} width={620} onClose={onClose} actions={<Button primary label={t('common.close')} onClick={onClose} />}>
      <div className="ml-certs">
        <div className="ml-hold-section">{t('mail.smime.your-certificates')}</div>
        {identities.length ? (
          <ul className="ml-cert-list">
            {identities.map((c) => (
              <li key={c.thumbprint} className="ml-cert" data-thumbprint={c.thumbprint}>
                <Icon name="shield" size={16} />
                <span className="ml-cert-who">
                  <strong>{c.name}</strong>
                  <span dir="ltr">{c.email}</span>
                </span>
                <span className="ml-cert-dates">{t('mail.smime.issued-issuer-valid', { issuer: c.issuer, date: day(c.validTo) })}</span>
                <button type="button" className="ml-cert-remove" onClick={() => remove(c.thumbprint)}>
                  {t('common.remove')}
                </button>
              </li>
            ))}
          </ul>
        ) : (
          <p className="ml-cert-empty">{t('mail.smime.none-yet-import')}</p>
        )}
        <div className="ml-cert-import">
          <Field label={t('mail.smime.certificate-file-p12')}>
            <div className="ml-cert-path">
              <Input value={path} onChange={(e) => setPath(e.target.value)} placeholder={t('mail.smime.choose-file-windows')} />
              <Button icon="folder" label={t('common.browse')} onClick={browse} />
            </div>
          </Field>
          <Field label={t('mail.smime.its-password')}>
            <Input className="rw-input ml-cert-password" type="password" value={password} onChange={(e) => setPassword(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && path && importOwn()} />
          </Field>
          <div className="ml-cert-actions">
            <Button primary className="ml-cert-ok" label={busy ? t('common.importing') : t('common.import')} disabled={!path || busy} onClick={importOwn} />
            {error ? <span className="ml-cert-error" role="alert">{error}</span> : null}
          </div>
        </div>
        {Object.keys(held).length ? (
          <>
            <div className="ml-hold-section">{t('mail.smime.certificates-that')}</div>
            <ul className="ml-cert-list">
              {Object.entries(held).map(([email, c]) => (
                <li key={email} className="ml-cert changed" data-email={email}>
                  <Icon name="info" size={16} />
                  <span className="ml-cert-who">
                    <strong>{c.name}</strong>
                    <span dir="ltr">{email}</span>
                  </span>
                  <span className="ml-cert-dates">{t('mail.smime.different-certificate', { issuer: c.issuer, thumbprint: c.thumbprint })}</span>
                  <span className="ml-cert-choice">
                    <button type="button" className="ml-cert-accept" onClick={async () => { await shell.mail.acceptCertificate({ email }); await load(); }}>
                      {t('mail.smime.use-new-one')}
                    </button>
                    <button type="button" className="ml-cert-dismiss" onClick={async () => { await shell.mail.dismissCertificate({ email }); await load(); }}>
                      {t('mail.smime.keep-old-one')}
                    </button>
                  </span>
                </li>
              ))}
            </ul>
          </>
        ) : null}
        <div className="ml-hold-section">{t('mail.smime.other-peoples')}</div>
        {people.length ? (
          <ul className="ml-cert-list">
            {people.map(([email, list]) => (
              <li key={email} className="ml-cert other" data-email={email}>
                <Icon name="lock" size={16} />
                <span className="ml-cert-who">
                  <strong>{list[0]?.name}</strong>
                  <span dir="ltr">{email}</span>
                </span>
                <span className="ml-cert-dates">{list[0]?.how === 'signed' ? t('mail.smime.kept-signed-mail', { date: day(list[0]?.validTo) }) : t('mail.smime.imported-valid-until', { date: day(list[0]?.validTo) })}</span>
              </li>
            ))}
          </ul>
        ) : (
          <p className="ml-cert-empty">{t('mail.smime.none-yet-certificate')}</p>
        )}
        <Button className="ml-cert-other" icon="import" label={t('mail.smime.import-a')} onClick={importOther} />
        <p className="ml-cert-note">{t('mail.smime.keys-kept-protected')}</p>
      </div>
    </Dialog>
  );
}

/** Sign and Encrypt for a new message. */
export function SecurityRow({ value = {}, identity, onChange, onCertificates }) {
  const none = !identity;
  // Kept with a draft, a choice can outlast the certificate it needs: it stays
  // shown, can be switched off, and the form says why it cannot be sent.
  const stranded = none && Boolean(value.sign || value.encrypt);
  return (
    <div className="ml-security">
      <button type="button" className={`ml-security-sign${value.sign ? ' on' : ''}`} aria-pressed={Boolean(value.sign)} disabled={none && !value.sign} data-tip={none ? t('mail.smime.sign-import') : t('mail.smime.sign-message-carries')} onClick={() => onChange({ ...value, sign: !value.sign })}>
        <Icon name="shield" size={14} />
        {t('common.sign')}
      </button>
      <button type="button" className={`ml-security-encrypt${value.encrypt ? ' on' : ''}`} aria-pressed={Boolean(value.encrypt)} disabled={none && !value.encrypt} data-tip={none ? t('mail.smime.encrypt-import') : t('mail.smime.encrypt-only-recipients')} onClick={() => onChange({ ...value, encrypt: !value.encrypt })}>
        <Icon name="lock" size={14} />
        {t('mail.smime.encrypt')}
      </button>
      {none ? (
        <button type="button" className="ml-security-certs" onClick={onCertificates}>
          {t('mail.smime.import-certificate')}
        </button>
      ) : (
        <span className="ml-security-who" dir="ltr">
          {identity.email}
        </span>
      )}
      {stranded ? (
        <span className="ml-security-stranded" role="alert">
          {t('mail.no-certificate-address')}
        </span>
      ) : null}
    </div>
  );
}

let installed = false;

/** The styles of the strip, the dialog and the compose row, once. */
export function installSmimeStyles() {
  if (installed || typeof document === 'undefined') return;
  installed = true;
  const style = document.createElement('style');
  style.id = 'rutba-mail-smime-css';
  style.textContent = SMIME_CSS;
  document.head.appendChild(style);
}

const SMIME_CSS = `
.ml-smime { margin: 10px 22px 2px; border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface); font-size: 12px; overflow: hidden; }
.ml-smime.good { border-color: color-mix(in srgb, var(--good, #2e7d32) 45%, var(--line)); }
.ml-smime.caution { border-color: color-mix(in srgb, var(--warn, #b26a00) 50%, var(--line)); }
.ml-smime.bad { border-color: color-mix(in srgb, var(--bad, #c62828) 60%, var(--line)); background: color-mix(in srgb, var(--bad, #c62828) 6%, var(--surface)); }
.ml-smime-row { display: flex; align-items: flex-start; gap: 8px; padding: 7px 10px; line-height: 1.45; }
.ml-smime-row + .ml-smime-row { border-top: 1px solid var(--line-soft); }
.ml-smime-row > svg { flex: none; margin-top: 1px; }
.ml-smime.good .ml-smime-signed > svg { color: var(--good, #2e7d32); }
.ml-smime.caution .ml-smime-row > svg { color: var(--warn, #b26a00); }
.ml-smime.bad .ml-smime-row > svg { color: var(--bad, #c62828); }
.ml-smime-encrypted > svg { color: var(--accent-text); }
.ml-smime-text { flex: 1; min-width: 0; color: var(--ink); }
.ml-smime-row button, .ml-smime-note button { flex: none; border: 0; background: none; color: var(--accent-text); font: inherit; font-weight: 600; cursor: pointer; padding: 0; white-space: nowrap; }
.ml-smime-row button:hover, .ml-smime-note button:hover { text-decoration: underline; }
.ml-smime-details { display: grid; grid-template-columns: max-content 1fr; gap: 3px 14px; margin: 0; padding-block: 6px 8px; padding-inline: 33px 10px; border-top: 1px solid var(--line-soft); }
.ml-smime-details dt { color: var(--ink-3); }
.ml-smime-details dd { margin: 0; color: var(--ink); overflow-wrap: anywhere; }
.ml-smime-thumb { font-family: var(--mono); font-size: 11px; }
.ml-smime-note { display: flex; gap: 12px; align-items: baseline; padding-block: 5px 7px; padding-inline: 33px 10px; border-top: 1px solid var(--line-soft); color: var(--ink-3); font-size: 11px; }
.ml-smime-note button { margin-inline-start: auto; font-size: 11px; }

.ml-certs { display: flex; flex-direction: column; gap: 8px; }
.ml-cert-list { list-style: none; margin: 0; padding: 0; border: 1px solid var(--line); border-radius: var(--r-2); }
.ml-cert { display: grid; grid-template-columns: 18px 1fr auto; gap: 2px 10px; align-items: center; padding: 7px 10px; }
.ml-cert + .ml-cert { border-top: 1px solid var(--line-soft); }
.ml-cert > svg { grid-row: 1 / 3; color: var(--accent-text); }
.ml-cert-who { display: flex; gap: 8px; align-items: baseline; min-width: 0; }
.ml-cert-who span { color: var(--ink-3); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ml-cert-dates { grid-column: 2; color: var(--ink-3); font-size: 11.5px; }
.ml-cert-choice { grid-column: 3; grid-row: 1 / 3; display: flex; flex-direction: column; gap: 4px; align-items: flex-end; }
.ml-cert-choice button { border: 0; background: none; color: var(--accent-text); font: inherit; font-weight: 600; cursor: pointer; padding: 0; white-space: nowrap; }
.ml-cert.changed > svg { color: var(--warn, #b26a00); }
.ml-cert-remove { grid-column: 3; grid-row: 1 / 3; border: 0; background: none; color: var(--accent-text); font: inherit; font-weight: 600; cursor: pointer; }
.ml-cert-empty, .ml-cert-note { margin: 0; color: var(--ink-3); font-size: 12px; }
.ml-cert-import { display: flex; flex-direction: column; gap: 6px; padding: 10px; border: 1px dashed var(--line); border-radius: var(--r-2); }
.ml-cert-path { display: flex; gap: 6px; }
.ml-cert-path > :first-child { flex: 1; }
.ml-cert-actions { display: flex; gap: 10px; align-items: center; }
.ml-cert-error { color: var(--bad, #c62828); font-size: 12px; }
.ml-cert-other { align-self: flex-start; }

.ml-security { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
.ml-security button { display: inline-flex; align-items: center; gap: 5px; border: 1px solid var(--line); border-radius: 20px; background: var(--surface); color: var(--ink-2); font: inherit; font-size: 12px; padding: 2px 10px; cursor: pointer; }
.ml-security button.on { background: var(--selected); color: var(--ink); border-color: var(--accent); font-weight: 600; }
.ml-security button:disabled { opacity: .55; cursor: default; }
.ml-security .ml-security-certs { border: 0; background: none; color: var(--accent-text); font-weight: 600; padding: 2px 4px; }
.ml-security-who { color: var(--ink-3); font-size: 11.5px; }
.ml-security-stranded { flex-basis: 100%; color: var(--bad, #c62828); font-size: 11.5px; }
`;
