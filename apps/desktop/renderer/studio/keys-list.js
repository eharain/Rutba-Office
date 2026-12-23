// The keys of the Recorder and Live Broadcast, as one list (S18 point 4): they
// were shown only as small grey hints beside what they do. The list is a
// function, so the dialog and its test read the same keys; the keys themselves
// are handled in window.js ("the keys").

import React from 'react';
import { Button, Dialog, t } from '@rutba/office-ui';

/**
 * Each key and what it does, in the order a person meets them.
 * @param {{ isLive: boolean, stopKey?: string }} p  Live Broadcast or the Recorder; the key that stops a recording from anywhere, once it is known
 * @returns {{ keys: string, what: string, where: string }[]}
 */
export function studioKeys({ isLive, stopKey = '' }) {
  const main = isLive ? t('common.live') : t('common.record');
  return [
    { keys: 'Ctrl+1', what: t('studio.keys-list.open-arrange'), where: t('studio.keys-list.anywhere') },
    { keys: 'Ctrl+2', what: t('studio.keys-list.open-panel-panel', { panel: main }), where: t('studio.keys-list.anywhere') },
    { keys: '1 … 9', what: t('studio.keys-list.put-scene-1'), where: main },
    ...(isLive ? [
      { keys: 'B', what: t('studio.back-soon'), where: main },
      { keys: t('common.space'), what: t('studio.keys-list.take-put-scene'), where: t('studio.keys-list.panel-click-puts', { panel: main }) },
    ] : []),
    { keys: 'Ctrl+Z', what: t('studio.keys-list.undo-change-made-arrange'), where: t('common.arrange') },
    { keys: 'Ctrl+Y', what: t('studio.keys-list.redo-change-made-arrange'), where: t('common.arrange') },
    ...(stopKey ? [{ keys: stopKey, what: t('studio.keys-list.stop-the-recording'), where: t('studio.keys-list.anywhere-while') }] : []),
  ];
}

/** The list, in a dialog opened from the menu or the keys button on the top line. */
export function KeysDialog({ isLive, stopKey, onClose }) {
  return (
    <Dialog title={t('studio.keyboard-keys')} width={440} className="st-keys-dialog" onClose={onClose} actions={<Button primary label={t('common.close')} onClick={onClose} />}>
      <table className="st-keys">
        <tbody>
          {studioKeys({ isLive, stopKey }).map((k) => (
            <tr key={k.keys}><td><kbd>{k.keys}</kbd></td><td>{k.what}</td><td className="st-keys-where">{k.where}</td></tr>
          ))}
        </tbody>
      </table>
    </Dialog>
  );
}
