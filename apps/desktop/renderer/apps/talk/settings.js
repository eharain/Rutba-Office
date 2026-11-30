// Talk's settings (Office 2.27.0): whether Talk connects when Office starts,
// whether a call makes a sound, the people blocked, each with a button to
// let them back, and, for somebody with a Talk Server of their own, who
// else may hold meetings on it (server-share.js). One short dialog; nothing
// here is a place to type a server address.

import React, { useEffect, useMemo, useState } from 'react';
import { Button, Dialog } from '@rutba/office-ui';
import { t } from '../talk-words.js';
import { ServerShare } from './server-share.js';
import { createRinger, ringOptions, RINGTONE_NAMES, RING_VOLUME } from './ring.js';

/** The rings' names as the list shows them. */
const RINGTONE_WORDS = () => ({ rise: t('talk.settings.rising'), bell: t('common.bell'), pulse: t('talk.settings.desk-telephone'), soft: t('common.soft') });

/** A person blocked, as the list names them: someone blocked from another computer before names were kept has none. */
export const blockedName = (p) => p?.name || p?.email || t('talk.settings.someone-you-blocked');

export function TalkSettings({ shell, state, toast, onClose, servers = null }) {
  const [busy, setBusy] = useState(null);
  const online = state.phase === 'online';
  // The ring chosen and its volume, kept with Talk's settings; Play lets the person hear one ring of it here.
  const ringChoice = ringOptions(state);
  const sampler = useMemo(() => createRinger(), []);
  useEffect(() => () => sampler.close(), [sampler]);
  const tones = RINGTONE_WORDS();
  const blocked = state.blockedPeople || (state.blocked || []).map((id) => ({ id, name: '', email: '' }));
  const set = (options) => shell.talk.setOptions(options).catch((err) => toast(err?.message || String(err), { tone: 'bad', ms: 5000 }));
  const unblock = async (p) => {
    setBusy(p.id);
    try {
      const r = await shell.talk.unblock({ contactId: p.id });
      if (r?.error) toast(t('talk.settings.name-could-not', { name: blockedName(p) }), { tone: 'bad', ms: 5000 });
      else toast(t('talk.settings.name-no-longer', { name: blockedName(p) }), { tone: 'good', ms: 4000 });
    } catch (err) {
      toast(err?.message || String(err), { tone: 'bad', ms: 5000 });
    } finally {
      setBusy(null);
    }
  };
  return (
    <Dialog title={t('talk.settings.talk-settings')} width={480} className="tk-settings" onClose={onClose} actions={<Button primary label={t('common.done')} onClick={onClose} />}>
      <label className="tk-relay tk-option">
        <input type="checkbox" className="tk-start-with-office" checked={state.startWithOffice !== false} onChange={(e) => set({ startWithOffice: e.target.checked })} />
        <span><strong>{t('talk.settings.connect-rutba-office')}</strong><small>{t('talk.settings.contacts-see-available')}</small></span>
      </label>
      <label className="tk-relay tk-option">
        <input type="checkbox" className="tk-ring-sound" checked={state.ring !== false} onChange={(e) => set({ ring: e.target.checked })} />
        <span><strong>{t('talk.settings.play-sound-calls')}</strong><small>{t('talk.settings.ring-someone-calls')}</small></span>
      </label>
      <div className="tk-ring-choice" data-tone={ringChoice.tone} data-volume={ringChoice.volume}>
        <label className="tk-ring-tone-row">
          <span>{t('talk.settings.ringtone')}</span>
          <select className="tk-ring-tone" value={ringChoice.tone} disabled={state.ring === false} onChange={(e) => set({ ringTone: e.target.value })}>
            {RINGTONE_NAMES.map((k) => <option key={k} value={k}>{tones[k]}</option>)}
          </select>
        </label>
        <label className="tk-ring-volume-row">
          <span>{t('common.volume')}</span>
          <input type="range" className="tk-ring-volume" min={RING_VOLUME.min} max={RING_VOLUME.max} step={10} value={ringChoice.volume} disabled={state.ring === false} aria-valuetext={`${ringChoice.volume}%`} onChange={(e) => set({ ringVolume: Number(e.target.value) })} />
          <span className="tk-ring-volume-n">{ringChoice.volume}%</span>
        </label>
        <Button label={t('common.play')} title={t('talk.settings.play-one-ring')} className="tk-ring-play" disabled={state.ring === false} onClick={() => sampler.once('ring', ringChoice)} />
      </div>
      <h3 className="tk-settings-head">{t('talk.settings.blocked-people')}</h3>
      {!blocked.length ? <p className="tk-none">{t('talk.settings.nobody-is-blocked')}</p> : (
        <>
          <div className="tk-member-list tk-blocked-list">
            {blocked.map((p) => (
              <div key={p.id} className="tk-member" data-blocked={p.id}>
                <span className="tk-who"><strong>{blockedName(p)}</strong>{p.name && p.email ? <small>{p.email}</small> : !p.name && !p.email ? <small>{t('talk.settings.blocked-another-computer')}</small> : null}</span>
                <Button className="tk-unblock" label={t('talk.settings.unblock')} disabled={!online || busy === p.id} title={online ? '' : t('talk.settings.talk-not-connected')} onClick={() => unblock(p)} />
              </div>
            ))}
          </div>
          {online ? null : <p className="tk-lead tk-unblock-offline" role="note">{t('talk.settings.talk-not-connected-nobody')}</p>}
          <p className="tk-lead tk-blocked-note">{t('talk.settings.someone-unblock-ask')}</p>
        </>
      )}
      <ServerShare shell={shell} state={state} toast={toast} mine={servers} />
    </Dialog>
  );
}
