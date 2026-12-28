// The added voices cannot speak on this computer because Microsoft's Visual
// C++ runtime is not on it (B270): one sentence, and one button that opens
// Microsoft's own page in the person's browser. Shown wherever a voice is
// used, and only when that is the cause: the main process says it, in the
// English of the label here (main/engine-host.js NEEDS_RUNTIME). Office
// downloads and installs nothing itself.

import React from 'react';
import { Button, Icon, msg, t } from '@rutba/office-ui';

export const NEEDS_RUNTIME = msg('read-aloud.runtime-note.added-voices-need');

/** Microsoft's own page for the runtime: the person picks and installs it there. */
export const RUNTIME_PAGE = 'https://learn.microsoft.com/cpp/windows/latest-supported-vc-redist';

/** Whether a refusal from the engine is this one: told by its English, which the bridge keeps beside the words it shows. */
export const needsRuntime = (err) => String(err?.original ?? err?.message ?? err ?? '').includes(NEEDS_RUNTIME);

export function RuntimeNote({ shell, className = '' }) {
  return (
    <span className={`runtime-note${className ? ` ${className}` : ''}`} role="note">
      <style>{NOTE_CSS}</style>
      <Icon name="info" size={14} />
      <span className="runtime-note-words">{t(NEEDS_RUNTIME)}</span>
      <Button className="runtime-note-get" label={t('read-aloud.runtime-note.open-microsofts-download')} onClick={() => shell.shell.openExternal({ url: RUNTIME_PAGE }).catch(() => {})} />
    </span>
  );
}

const NOTE_CSS = `
.runtime-note { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; margin: 4px 0; font-size: 12px; font-weight: 400; color: var(--ink-2); }
.runtime-note-words { flex: 1 1 180px; min-width: 0; }
`;
