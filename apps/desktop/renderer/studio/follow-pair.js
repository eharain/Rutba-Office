// Follow the speaker, paired in one place (S18 point 23). Each shot needs the
// microphone of the person in it; the app pairs them itself only when there
// are as many cameras as microphones. Otherwise the pairing was a right-click
// on each shot in Set up, and Auto only said so. This dialog lists the shots
// with a microphone beside each, guessed in their orders, and starts Follow
// the speaker from there. The right-click stays, for changing one later.

import React, { useState } from 'react';
import { Button, Dialog, Select, t } from '@rutba/office-ui';

/**
 * The shots worth pairing (the scenes made here, but the wide shot and Back
 * soon, which no one speaks into), and a first guess: what is paired already,
 * else the cameras' shots with the microphones in their orders.
 * @param {{ key: string, name: string, own?: boolean, back?: boolean }[]} scenes
 * @param {{ key: string }[]} cameraShots
 * @param {{ id: string }[]} mics
 * @param {Record<string, string>} follow  shot key to microphone id
 */
export function pairChoices(scenes, cameraShots, mics, follow = {}) {
  const shots = scenes.filter((sc) => sc.own && !sc.back && sc.key !== 'wide');
  const ids = new Set(mics.map((m) => m.id));
  const pairs = {};
  for (const sc of shots) if (ids.has(follow[sc.key])) pairs[sc.key] = follow[sc.key];
  if (!Object.keys(pairs).length) cameraShots.forEach((sc, i) => { if (mics[i] && shots.some((x) => x.key === sc.key)) pairs[sc.key] = mics[i].id; });
  return { shots, pairs };
}

/** @param {{ shots: object[], mics: object[], pairs: Record<string, string>, onStart: (pairs: Record<string, string>) => void, onClose: () => void }} p */
export function FollowPairDialog({ shots, mics, pairs: first, onStart, onClose }) {
  const [pairs, setPairs] = useState(first);
  const set = (key, id) => setPairs((p) => { const n = { ...p }; if (id) n[key] = id; else delete n[key]; return n; });
  const any = Object.keys(pairs).length > 0;
  const none = !mics.length || !shots.length;
  return (
    <Dialog title={t('studio.follow-the-speaker')} width={460} className="st-pair-dialog" onClose={onClose} actions={none
      ? <Button primary label={t('common.close')} onClick={onClose} />
      : (
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={t('studio.follow-the-speaker')} className="st-pair-start" disabled={!any} onClick={() => onStart(pairs)} />
        </>
      )}>
      {none ? (
        <p className="st-pair-lead">{!mics.length ? t('studio.follow-pair.follow-speaker-needs-microphone') : t('studio.follow-pair.follow-speaker-needs-shot-each')}</p>
      ) : (
        <>
          <p className="st-pair-lead">{t('studio.follow-pair.choose-microphone-goes')}</p>
          <table className="st-pair">
            <tbody>
              {shots.map((sc) => (
                <tr key={sc.key} data-shot={sc.key}>
                  <td>{sc.name}</td>
                  <td>
                    <Select className="rw-select st-pair-mic" value={pairs[sc.key] || ''} aria-label={t('studio.follow-pair.microphone-for-name', { name: sc.name })} onChange={(e) => set(sc.key, e.target.value)}>
                      <option value="">{t('studio.window.no-microphone')}</option>
                      {mics.map((m) => <option key={m.id} value={m.id}>{m.name}</option>)}
                    </Select>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </>
      )}
    </Dialog>
  );
}
