// Where the message being written sits in Mail.
//
// A saved draft opens where any message opens (owner, 2026-12-22): in the
// reading pane, in place of the list when there is no pane, with the header of
// a message being read, editable. Its Full view is a window of its own, as a
// double-click on a message is, and nothing about it is remembered. A new
// message, a reply and a forward keep the place last chosen (docked or the
// whole window). `opensAsMessage` is the one thing to widen should they come
// to follow the draft's rule.

/** Whether the message being written is opened and laid out as a message is read. */
export const opensAsMessage = (draft) => Boolean(draft?.fromDraft);

/**
 * 'window' (a window of its own holds it), 'docked' (where the message read
 * would be) or 'full' (the whole window below its title bar).
 */
export function composePlaceFor({ draft, composeAlone = false, composePlace = 'docked', alone = false, layout = 'right' }) {
  if (composeAlone) return 'window';
  if (opensAsMessage(draft)) return 'docked';
  return composePlace === 'docked' && (alone || layout !== 'off') ? 'docked' : 'full';
}

/** Whether two places name the same stored message. */
export const samePlace = (a, b) => Boolean(a && b) && a.accountId === b.accountId && a.folder === b.folder && a.id === b.id;
