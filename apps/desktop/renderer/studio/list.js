// What a source is called and drawn as, for the Set up columns and what reads them out.

import { t } from '@rutba/office-ui';

export const KIND_ICON = { screen: 'screen', window: 'window', camera: 'camera', title: 'textbox', picture: 'picture', web: 'globe', netcam: 'camera', guest: 'contacts', mic: 'mic', system: 'speaker' };

/** A kind's name, for what reads it out and for the source bar. */
export const kindName = (kind) => ({
  screen: t('common.screen'), window: t('common.window'), camera: t('common.camera'), title: t('common.title'), picture: t('common.picture'), web: t('studio.list.web-page'), netcam: t('studio.list.network-camera'), guest: t('studio.list.guest'), mic: t('common.microphone'), system: t('studio.computer-sound'),
}[kind] || kind);

/** A sound is on when it is started and not muted: one button says so and changes it, here and under the picture (S59). */
export const soundOn = (x) => Boolean(x?.live) && !x.muted;
/** What pressing that button changes: a microphone is muted, so that it comes back at once; any other sound is let go. */
export const soundTurned = (x) => (soundOn(x) ? (x.kind === 'mic' ? { muted: true } : { live: false }) : { live: true, muted: false });

/** An item's name as shown: its own, or its kind's. A guest's seat is named by its number: who sits in it is not kept in the item. */
export const itemName = (it) => (it.kind === 'guest' ? it.name || t('studio.list.guest-n', { n: Number(String(it.ref).split('-')[1]) || 1 }) : it.kind === 'title' ? it.text || t('common.title') : it.kind === 'picture' ? (it.path ? it.path.split(/[\\/]/).pop() : t('common.picture')) : it.name || kindName(it.kind));
