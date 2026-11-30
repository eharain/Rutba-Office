// B62: the offer to move the mail under the "Archive" label 2.27 made on a
// Gmail account to All Mail. It says how many messages, moves nothing without
// the person's yes, and can be declined for good; the label is deleted only
// where the person ticks that and nothing is left under it.
import React, { useState } from 'react';
import { Button, Dialog, t, tn } from '@rutba/office-ui';
import { labelName } from './label-offer.js';

export function ArchiveLabelDialog({ offer, onAnswer }) {
  const [deleteLabel, setDeleteLabel] = useState(true);
  const [busy, setBusy] = useState(false);
  const label = labelName(offer.label);
  const allMail = labelName(offer.allMail);
  const answer = async (choice) => {
    if (busy) return;
    setBusy(true);
    try {
      await onAnswer(choice, choice === 'move' && deleteLabel);
    } finally {
      setBusy(false);
    }
  };
  return (
    <Dialog
      title={t('mail.archive-label.move-mail-under', { label, allMail })}
      width={520}
      onClose={() => answer('later')}
      actions={
        <>
          <Button label={t('mail.archive-label.never-ask-again')} disabled={busy} onClick={() => answer('never')} />
          <Button label={t('common.not-now')} disabled={busy} onClick={() => answer('later')} />
          <Button primary label={tn(offer.count, 'mail.archive-label.move-count-message')} disabled={busy} onClick={() => answer('move')} />
        </>
      }
    >
      <p style={{ marginTop: 0 }}>
        {tn(offer.count, 'mail.archive-label.count-message-under', { label, address: offer.address })}
      </p>
      <p>
        {t('mail.archive-label.earlier-rutba-office', { allMail })}
      </p>
      <label style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
        <input type="checkbox" checked={deleteLabel} disabled={busy} onChange={(e) => setDeleteLabel(e.target.checked)} />
        <span>{t('mail.archive-label.delete-label-label', { label })}</span>
      </label>
      <p style={{ color: 'var(--ink-2)', marginBottom: 0 }}>{t('mail.archive-label.never-ask-again-leaves')}</p>
    </Dialog>
  );
}
