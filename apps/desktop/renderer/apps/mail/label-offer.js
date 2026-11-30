// B62: on a Gmail account where 2.27 made an "Archive" label, Mail offers once
// to move the mail under it to All Mail. The offers a Mail window holds, one
// shown at a time, are kept by these plain rules so they can be tested
// without a window: one per account, none for an account already answered in
// this window, none with nothing to move.

/** The name a folder path is shown by: its last part ("[Gmail]/All Mail" is "All Mail"). */
export function labelName(path) {
  const p = String(path || '');
  return p.split(/[/.]/).filter(Boolean).pop() || p;
}

/** The offers with this one added at the end, unless it is no offer or its account has one waiting or was answered. */
export function addOffer(queue, offer, answered = new Set()) {
  const list = Array.isArray(queue) ? queue : [];
  if (!offer || !offer.accountId || !(Number(offer.count) > 0) || !offer.label || !offer.allMail) return list;
  if (answered.has(offer.accountId) || list.some((o) => o.accountId === offer.accountId)) return list;
  return [...list, offer];
}

/**
 * What an answer sends to Mail's own side: 'move' (with whether the label is
 * deleted once it is empty, only on a move and only where the person ticked
 * it), 'later' (closed, or Not now) or 'never'.
 */
export function answerOf(offer, answer, deleteLabel = false) {
  const choice = answer === 'move' || answer === 'never' ? answer : 'later';
  return { accountId: offer.accountId, answer: choice, deleteLabel: choice === 'move' && Boolean(deleteLabel) };
}
