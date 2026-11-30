// The log of what was done in a screen recording (S31): each click with
// what it hit and each shortcut pressed, a line each with its time in the
// film, as "0:04.2  Clicked cell L1" and "0:05.0  Pressed F2", so a dry run
// is checked as text. Shown in the pointer's properties, copied or saved
// as a text file from there.

import { t } from '@rutba/office-ui/messages';
import { timecode } from '@rutba/media/timeline';
import { pointerActions } from '@rutba/studio/pointer';

/** One thing done, in words. */
export function actionLine(action) {
  if (action.kind === 'key') return t('video.actions-log.pressed-keys', { keys: action.keys });
  return action.what ? t('video.actions-log.clicked-what', { what: action.what }) : t('video.actions-log.clicked');
}

/** What was done in a pointer layer's stretch: { at, line } each, in order. */
export function actionLines(pointer) {
  return pointerActions(pointer).map((a) => ({ at: a.at, line: actionLine(a) }));
}

/** The whole log as text: a line each, its time, a tab and what was done. */
export function actionsText(pointer) {
  return actionLines(pointer).map((a) => `${timecode(a.at)}\t${a.line}`).join('\n');
}
