// Where the message being written sits in Mail, and where the one being read
// does with the reading pane off.
//
// A saved draft opens where any message opens (owner, 2026-12-22): in the
// reading pane, in place of the list when there is no pane, with the header of
// a message being read, editable. Its Full view, or a double-click on it, is a
// window of its own as a message's is: the ribbon and the frame of any Mail
// window, with the draft in its content area and never laid over them (owner,
// 2026-12-25), and nothing about it is remembered. A new message, a reply and
// a forward keep the place last chosen (docked or the whole window).
// `opensAsMessage` is the one thing to widen should they come to follow the
// draft's rule.

/** Whether the message being written is opened and laid out as a message is read. */
export const opensAsMessage = (draft) => Boolean(draft?.fromDraft);

/**
 * 'docked' (where the message read would be: the reading pane, or the content
 * area of a window of its own), 'full' (the whole window below its title bar)
 * or 'window' (the same, in the window a new message was popped out to).
 */
export function composePlaceFor({ draft, composeAlone = false, composePlace = 'docked', alone = false, layout = 'right' }) {
  if (opensAsMessage(draft)) return 'docked';
  if (composeAlone) return 'window';
  return composePlace === 'docked' && (alone || layout !== 'off') ? 'docked' : 'full';
}

/**
 * Whether there is no place showing the message selected: the reading pane is
 * off, and no message was opened from the list in its place (S63). What acts
 * on "this message" then takes the row selected, with nothing to wait for.
 */
export const noPaneFor = ({ layout = 'right', opened = false }) => layout === 'off' && !opened;

/**
 * Whether the message read stands in the list's place, as a draft does: the
 * reading pane off, a message opened from its row and here to be shown, and no
 * form where it would be.
 */
export const readInPlaceOfList = ({ layout = 'right', alone = false, composeAlone = false, docked = false, opened = false, shown = false }) => (
  layout === 'off' && opened && shown && !alone && !composeAlone && !docked
);

/** Whether two places name the same stored message. */
export const samePlace = (a, b) => Boolean(a && b) && a.accountId === b.accountId && a.folder === b.folder && a.id === b.id;
