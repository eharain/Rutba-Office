// Share, in a call or a meeting: the first screen, chosen the way the
// recorder chooses one, and its stream. Every fault here is said in words:
// a choice the system would not give (a screen unplugged, a window closed
// since) came through as "Invalid capture constraints" (B251).

import { t } from '@rutba/office-ui/messages';

/** The stream of the screen to share. `ask` is the browser's getDisplayMedia. */
export async function screenToShare(capture, ask) {
  const sources = (await capture.sources()) || [];
  const screen = sources.find((s) => s.kind === 'screen') || sources[0];
  if (!screen) throw new Error(t('talk.no-screen-share'));
  // Refused here, its reason is already in words: a window in a call or a meeting.
  await capture.choose({ id: screen.id, audio: false });
  try {
    return await ask({ video: { frameRate: 15 }, audio: false });
  } catch {
    throw new Error(t('talk.no-screen-share'));
  }
}
