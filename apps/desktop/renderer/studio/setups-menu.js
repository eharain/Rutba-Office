// The setups (A4): the button beside the panels and its menu, the saved setups
// newest used first with the one open ticked, then New setup, Duplicate,
// Rename…, Delete…, Reset, then Save to a file…, Open a file…. And the dialog
// that says what was found when a setup file is opened on another computer.
//
// In a new session the menu offers "Save this session as a setup…" and not
// New setup: the two read alike and do opposite things there, one keeping
// what is arranged and the other replacing it with the quick scenes. A new
// session the person arranged is asked about before it is left
// (KeepSessionDialog), and a start with setups saved says where they are
// (SavedSetupsBand).
//
// A session starts clean (D-2026-11-22-11): no saved setup is open, so none is
// ticked, the saved ones are offered to open, and the session is kept by
// saving it as a setup under a name. Reset returns the session to clean.
// Rename and Delete are for a saved setup that is open; nothing else here
// removes one.

import React, { useState } from 'react';
import { Button, Dialog, Icon, Menu, t } from '@rutba/office-ui';
import { menuOrder } from '@rutba/studio/setup';
import { NameDialog, ConfirmDialog } from './parts.js';
import { kindName } from './list.js';
import { setupChoices } from './close-guard.js';

const appWord = (app) => (app === 'broadcast' ? t('studio.live-broadcast') : t('common.recorder'));

/** @param {{ s: object }} p  the studio (window.js) */
export function SetupsButton({ s }) {
  const [menu, setMenu] = useState(null);
  const [ask, setAsk] = useState(null); // 'new' | 'rename' | 'delete' | 'duplicate' | 'keep'
  const { setup, index, busy, saved } = s;
  if (!setup) return null;
  if (busy) {
    // Why the menu is gone, said on the screen and not only in a tip (S18 point 8).
    return <span className="st-setup-btn locked" data-tip={t('studio.setups-menu.setups-changed-not')}><Icon name="lock" size={13} /><span className="st-setup-word">{t('studio.setups-menu.setup')}</span> <b>{setup.name}</b>{s.lockedWhy ? <span className="st-setup-why">{s.lockedWhy}</span> : null}</span>;
  }
  const list = index ? menuOrder(index) : [];
  const items = [
    ...(list.length
      ? list.map((x) => ({ label: x.name, key: appWord(x.app), checked: saved && x.id === setup.id, run: () => s.openSetup(x.id) }))
      : [{ label: t('studio.setups-menu.no-saved-setups'), disabled: true }]),
    '-',
    ...setupChoices(saved).map((what) => (what === 'keep'
      ? { label: t('studio.setups-menu.save-this-session-as-a-setup'), icon: 'save', run: () => setAsk('keep') }
      : { label: t('studio.new-setup'), icon: 'new', run: () => setAsk('new') })),
    { label: t('common.duplicate'), icon: 'duplicate', disabled: !saved, run: () => setAsk('duplicate') },
    { label: t('common.rename-2'), icon: 'textbox', disabled: !saved, run: () => setAsk('rename') },
    { label: t('studio.setups-menu.delete'), icon: 'trash', disabled: !saved, run: () => setAsk('delete') },
    '-',
    { label: t('studio.reset-new-session'), icon: 'refresh', run: s.reset },
    '-',
    { label: t('studio.setups-menu.save-file'), icon: 'save', key: '.rstudio', run: s.saveToFile },
    { label: t('studio.setups-menu.open-a-file'), icon: 'open', run: s.openFromFile },
  ];
  return (
    <>
      <Button className="st-setup-btn" dropdown aria-haspopup="menu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left, y: r.bottom + 4 }); }}>
        <span className="st-setup-word">{t('studio.setups-menu.setup')}</span> <b>{setup.name}</b>
      </Button>
      {menu ? <Menu x={menu.x} y={menu.y} items={items} label={t('studio.setups-menu.setups')} onClose={() => setMenu(null)} /> : null}
      {ask === 'new' ? <NameDialog title={t('studio.new-setup')} label={t('common.name')} value="" okLabel={t('common.create')} onOk={(name) => { setAsk(null); s.newSetupNamed(name); }} onClose={() => setAsk(null)} /> : null}
      {ask === 'keep' ? <NameDialog title={t('studio.setups-menu.save-session-setup')} label={t('common.name')} value="" okLabel={t('common.save')} onOk={(name) => { setAsk(null); s.duplicateNamed(name); }} onClose={() => setAsk(null)} /> : null}
      {ask === 'duplicate' ? <NameDialog title={t('common.duplicate')} label={t('common.name')} value={t('studio.name-copy', { name: setup.name })} okLabel={t('common.duplicate')} onOk={(name) => { setAsk(null); s.duplicateNamed(name); }} onClose={() => setAsk(null)} /> : null}
      {ask === 'rename' ? <NameDialog title={t('common.rename')} label={t('common.name')} value={setup.name} okLabel={t('common.rename')} onOk={(name) => { setAsk(null); s.renameSetup(name); }} onClose={() => setAsk(null)} /> : null}
      {ask === 'delete' ? <ConfirmDialog title={t('studio.delete-name', { name: setup.name })} body={t('studio.setups-menu.setup-holds-go')} okLabel={t('common.delete')} onOk={s.deleteSetup} onClose={() => setAsk(null)} /> : null}
    </>
  );
}

/**
 * Asked before a new session the person arranged is left, since it is written
 * nowhere: save it under a name and go on, go on without it, or stay.
 * `ask` is { then, naming } or null (window.js).
 */
export function KeepSessionDialog({ ask, onName, onSave, onDrop, onClose }) {
  if (!ask) return null;
  if (ask.naming) return <NameDialog title={t('studio.setups-menu.save-session-setup')} label={t('common.name')} value="" okLabel={t('common.save')} onOk={onSave} onClose={onClose} />;
  return (
    <Dialog title={t('studio.setups-menu.keep-this-session')} width={460} className="st-keep-dialog" onClose={onClose} actions={<>
      <Button label={t('common.cancel')} className="st-keep-cancel" onClick={onClose} />
      <Button label={t('shell.dont-save')} className="st-keep-drop" onClick={onDrop} />
      <Button primary label={t('studio.setups-menu.save-setup')} className="st-keep-save" onClick={onName} />
    </>}>
      <p style={{ margin: 0, lineHeight: 1.5 }}>{t('studio.setups-menu.session-not-saved')}</p>
    </Dialog>
  );
}

/** A start with setups saved: a line over the panel saying so, with the setups to open and a way to put the line away. */
export function SavedSetupsBand({ list, onOpen, onClose }) {
  const [menu, setMenu] = useState(null);
  const items = list.map((x) => ({ label: x.name, key: appWord(x.app), run: () => onOpen(x.id) }));
  return (
    <div className="st-band saved" role="status">
      <span className="st-band-words">{t('studio.setups-menu.new-session-saved')}</span>
      <Button className="st-band-open" dropdown aria-haspopup="menu" label={t('studio.setups-menu.open-a-setup')} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left, y: r.bottom + 4 }); }} />
      <span className="st-dock-gap" />
      <button type="button" className="st-band-close" aria-label={t('common.close')} data-tip={t('common.close')} onClick={onClose}><Icon name="close" size={13} /></button>
      {menu ? <Menu x={menu.x} y={menu.y} items={items} label={t('studio.setups-menu.setups')} onClose={() => setMenu(null)} /> : null}
    </div>
  );
}

/** Opening a setup file (the artboard's second half): what was found here, and what was not. */
export function OpenSetupDialog({ s }) {
  const { fileOpening } = s;
  if (!fileOpening) return null;
  const { setup, found, missing, mediaCount, streams } = fileOpening;
  const seen = (rec) => (rec.how === 'size' ? t('studio.setups-menu.found-screen-same') : rec.how === 'title' ? t('studio.setups-menu.found-title') : rec.how === 'program' ? t('studio.setups-menu.found-window-same') : rec.how === 'name' ? t('studio.setups-menu.found-name') : rec.how === 'main' ? t('studio.setups-menu.main-screen-stands') : t('studio.setups-menu.found'));
  return (
    <Dialog title={t('studio.setups-menu.open-a-setup')} width={560} className="st-open-setup" onClose={() => s.setFileOpening(null)} actions={<>
      <Button label={t('common.cancel')} onClick={() => s.setFileOpening(null)} />
      <Button primary label={t('studio.setups-menu.add-setups')} className="st-open-add" onClick={s.addOpenedFile} />
    </>}>
      <h1 className="st-open-title">{setup.name}</h1>
      <p className="st-open-sub">{missing.length ? t('studio.setups-menu.most-found-check') : t('studio.setups-menu.everything-needs-found')}</p>
      <div className="st-open-rows">
        {found.map((rec) => <div className="st-open-row" key={`f-${rec.id}`}><span className="st-open-ok"><Icon name="check" size={13} /></span><span className="st-open-name">{rec.name || kindName(rec.kind)}</span><span className="st-open-how">{seen(rec)}</span></div>)}
        {mediaCount ? <div className="st-open-row"><span className="st-open-ok"><Icon name="check" size={13} /></span><span className="st-open-name">{t('studio.setups-menu.pictures-and-music')}</span><span className="st-open-how">{t('studio.setups-menu.n-files-all', { n: mediaCount })}</span></div> : null}
        {missing.map((rec) => <div className="st-open-row lost" key={`m-${rec.id}`}><span className="st-open-no"><Icon name="info" size={13} /></span><span className="st-open-name">{rec.name || kindName(rec.kind)}<small>{t('studio.setups-menu.not-found-kept')}</small></span></div>)}
        {(streams || []).map((d) => <div className="st-open-row lost" key={`k-${d.id}`}><span className="st-open-no"><Icon name="lock" size={13} /></span><span className="st-open-name">{d.name}<small>{t('studio.setups-menu.key-needed-stream')}</small></span>{s.isLive ? <Button label={t('studio.setups-menu.add-key')} onClick={() => s.setLiveOpen(true)} /> : null}</div>)}
      </div>
    </Dialog>
  );
}
