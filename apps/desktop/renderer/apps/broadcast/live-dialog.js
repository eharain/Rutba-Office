// My streams, and adding one (owner, 6 Nov: "the live stream key entry screen is
// very scary and long it should list the the configured streams and allow
// adding additional").
//
// A list with nothing to fill in: each stream's logo, name, platform and shape,
// and a menu with Change and Remove. Add a stream is its own short screen. The
// key goes to the main process and is kept encrypted by the operating system's
// keystore; this window only ever sees its last four characters again.

import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Dialog, Button, Input, Icon, Menu, t } from '@rutba/office-ui';
import { WatchAccount } from './comments.js';

/** The shape a server address takes, shown in its empty field: not words to translate. */
const SERVER_SHAPE = 'rtmps://…';

/** The platforms, in the order they are offered. */
const PLATFORM_ORDER = ['youtube', 'facebook', 'twitch', 'tiktok', 'instagram', 'linkedin', 'x', 'kick', 'rumble', 'custom'];

/** A platform's name as shown: the service's own, or words for the one that is not a service. */
export const platformName = (id, platforms) => (id === 'custom' ? t('broadcast.live-dialog.rtmp-server') : platforms?.[id]?.name || id);

/**
 * Where a platform's key is found, in its own words: one line, and a link to
 * the page when the platform's help names one. Written from each platform's
 * help page; TikTok's and Rumble's could not be read, so they say only that
 * the address and key come from the platform.
 */
const keyHelp = (platform) => ({
  youtube: { line: t('broadcast.live-dialog.tube-studio-choose-create'), note: t('broadcast.live-dialog.first-time-tube'), link: t('broadcast.live-dialog.open-tube-studio'), url: 'https://studio.youtube.com/' },
  facebook: { line: t('broadcast.live-dialog.facebook-choose-go'), link: t('broadcast.live-dialog.open-facebook-live'), url: 'https://www.facebook.com/live/create' },
  twitch: { line: t('broadcast.live-dialog.twitch-creator-dashboard'), link: t('broadcast.live-dialog.open-creator-dashboard'), url: 'https://dashboard.twitch.tv/settings/stream' },
  tiktok: { line: t('broadcast.live-dialog.server-address-stream-key') },
  instagram: { line: t('broadcast.live-dialog.instagram-com-choose-add'), note: t('broadcast.live-dialog.instagram-gives-new'), link: t('broadcast.live-dialog.open-instagram'), url: 'https://www.instagram.com/' },
  linkedin: { line: t('broadcast.live-dialog.linked-live-studio'), link: t('broadcast.live-dialog.open-live-studio'), url: 'https://www.linkedin.com/video/golive/manage/' },
  x: { line: t('broadcast.live-dialog.x-live-studio'), link: t('broadcast.live-dialog.open-live-studio'), url: 'https://studio.x.com/live' },
  kick: { line: t('broadcast.live-dialog.kick-creator-dashboard'), link: t('broadcast.live-dialog.open-kick-dashboard'), url: 'https://dashboard.kick.com/stream' },
  rumble: { line: t('broadcast.live-dialog.server-address-stream') },
  custom: { line: t('broadcast.live-dialog.server-address-stream-key-streaming') },
}[platform] || { line: '' });

/** The platform's own page for a broadcast, `{ link, url }`, or null where its help names none. */
export const livePage = (platform) => { const { link, url } = keyHelp(platform); return url ? { link, url } : null; };

export function Logo({ platform, platforms, size = 30, muted = false }) {
  const p = platforms?.[platform];
  return <span className="lv-logo" aria-hidden="true" style={{ width: size, height: size, background: muted ? undefined : p?.colour, fontSize: Math.round(size * 0.4) }}>{p?.mark || '?'}</span>;
}

/** The streams in `after` that have a key and had none, or were not there, in `before`. */
export const nowReady = (before, after) => after.filter((d) => d.hasKey && !before.find((x) => x.id === d.id)?.hasKey).map((d) => d.id);

/** Add a stream, or Change one: choose the platform, one line on where the key is, the key, and the rest out of the way. */
export function StreamForm({ shell, toast, platforms, editing, focusKey, first = null, onDone, onCancel, onSaved }) {
  const fresh = !editing;
  // `first`: the platform was chosen already, where Live Broadcast asks where to go live. Only the key is left.
  const [platform, setPlatform] = useState(editing?.platform || first || 'youtube');
  const known = platforms?.[platform];
  const fixed = Boolean(known?.url);
  const [name, setName] = useState(editing?.name || '');
  const [key, setKey] = useState('');
  const [tallKey, setTallKey] = useState('');
  const [shape, setShape] = useState(editing?.shape || (known?.tall ? 'tall' : 'wide'));
  const [url, setUrl] = useState(editing?.url && editing.url !== known?.url ? editing.url : '');
  const [more, setMore] = useState(false);
  const [busy, setBusy] = useState(false);
  const keyLine = useRef(null);
  const label = platformName(platform, platforms);

  useEffect(() => { if (focusKey) keyLine.current?.querySelector('input')?.focus(); }, [focusKey]);

  const pick = (p) => {
    setPlatform(p);
    if (fresh) setShape(platforms?.[p]?.tall ? 'tall' : 'wide');
    setUrl('');
    setMore(false);
  };

  const paste = async (put) => {
    const text = await shell.clipboard.readText().catch(() => '');
    if (text) put(text.trim());
  };

  const help = keyHelp(platform);
  const needsAddress = !fixed && !editing?.url && !url.trim();

  const save = async () => {
    setBusy(true);
    try {
      const address = url.trim() || (fixed ? known.url : undefined);
      let list = await shell.live.saveDestination({
        id: editing?.id,
        platform,
        name: name.trim() || undefined,
        url: address,
        shape: shape === 'both' ? 'wide' : shape,
        key: key.trim() || undefined,
      });
      // Both: the wide one takes this key; the tall one is added beside it with a key of its own, now or later (S67).
      if (shape === 'both') list = await shell.live.saveDestination({ platform, name: t('broadcast.live-dialog.name-tall', { name: name.trim() || label }), url: address, shape: 'tall', key: tallKey.trim() || undefined });
      onSaved?.(editing?.id || null, list);
      onDone();
    } catch (err) {
      toast(err.message, { tone: 'bad', ms: 7000 });
      setBusy(false);
    }
  };

  return (
    <Dialog
      title={fresh && first ? t('broadcast.live-dialog.go-live-platform', { platform: label }) : fresh ? t('broadcast.live-dialog.add-a-stream') : t('broadcast.live-dialog.change-name', { name: editing.name })}
      className="lv-dialog lv-form"
      onClose={onCancel}
      actions={(
        <>
          <Button label={t('common.cancel')} className="lv-cancel" onClick={onCancel} />
          <Button primary label={t('common.save')} className="lv-save" disabled={busy || needsAddress} onClick={save} />
        </>
      )}
    >
      {fresh && !first ? (
        <div className="lv-grid" role="radiogroup" aria-label={t('broadcast.live-dialog.where-to')}>
          {PLATFORM_ORDER.map((p) => (
            <button key={p} type="button" role="radio" aria-checked={p === platform} className={`lv-pt${p === platform ? ' on' : ''}`} data-platform={p} onClick={() => pick(p)}>
              <Logo platform={p} platforms={platforms} size={24} />{platformName(p, platforms)}
            </button>
          ))}
        </div>
      ) : null}
      <p className="lv-help">
        {help.line}
        {help.url ? <>{' '}<a href={help.url} onClick={(e) => { e.preventDefault(); shell.shell.openExternal({ url: help.url }).catch(() => {}); }}>{help.link}</a></> : null}
      </p>
      {help.note ? <p className="lv-pnote" role="note"><Icon name="info" size={14} />{help.note}</p> : null}
      {platform === 'custom' ? null : <p className="lv-pnote lv-order" role="note"><Icon name="info" size={14} />{t('broadcast.live-dialog.open-page-first')}</p>}
      {!fixed ? (
        <label className="lv-field">
          <span>{t('broadcast.live-dialog.server-address')}</span>
          <Input className="lv-url" value={url || (editing?.url || '')} placeholder={SERVER_SHAPE} onChange={(e) => setUrl(e.target.value)} aria-label={t('broadcast.live-dialog.server-address')} />
        </label>
      ) : null}
      <label className="lv-field">
        <span>{editing?.hasKey ? t('broadcast.live-dialog.new-stream-key') : shape === 'both' ? t('broadcast.live-dialog.stream-key-wide') : t('broadcast.live-dialog.stream-key')}</span>
        <span className="lv-keyline" ref={keyLine}>
          <Input className="lv-keyfield" type="password" autoComplete="off" value={key} placeholder={editing?.hasKey ? t('broadcast.live-dialog.leave-empty-keep') : ''} onChange={(e) => setKey(e.target.value)} aria-label={t('broadcast.live-dialog.stream-key')} />
          <Button label={t('common.paste')} className="lv-paste" onClick={() => paste(setKey)} />
        </span>
      </label>
      {shape === 'both' ? (
        <label className="lv-field">
          <span>{t('broadcast.live-dialog.stream-key-tall')}</span>
          <span className="lv-keyline">
            <Input className="lv-keyfield tall" type="password" autoComplete="off" value={tallKey} onChange={(e) => setTallKey(e.target.value)} aria-label={t('broadcast.live-dialog.stream-key-tall')} />
            <Button label={t('common.paste')} className="lv-paste tall" onClick={() => paste(setTallKey)} />
          </span>
          <small className="lv-small">{t('broadcast.live-dialog.tall-needs-key')}</small>
        </label>
      ) : null}
      {fresh ? (
        <label className="lv-field">
          <span>{t('broadcast.live-dialog.name-optional')}</span>
          <Input className="lv-name" value={name} placeholder={t('broadcast.live-dialog.my-platform', { platform: label })} onChange={(e) => setName(e.target.value)} aria-label={t('broadcast.live-dialog.name-optional')} />
        </label>
      ) : (
        <label className="lv-field">
          <span>{t('common.name')}</span>
          <Input className="lv-name" value={name} onChange={(e) => setName(e.target.value)} aria-label={t('common.name')} />
        </label>
      )}
      <div className="lv-field">
        <span>{t('common.shape')}</span>
        <span className="lv-seg" role="radiogroup" aria-label={t('common.shape')}>
          <button type="button" role="radio" aria-checked={shape === 'wide'} className={shape === 'wide' ? 'on' : ''} data-shape="wide" onClick={() => setShape('wide')}>{t('common.wide')}</button>
          <button type="button" role="radio" aria-checked={shape === 'tall'} className={shape === 'tall' ? 'on' : ''} data-shape="tall" onClick={() => setShape('tall')}>{t('common.tall')}</button>
          {fresh ? <button type="button" role="radio" aria-checked={shape === 'both'} className={shape === 'both' ? 'on' : ''} data-shape="both" onClick={() => setShape('both')}>{t('mail.archive.both')}</button> : null}
        </span>
        <small className="lv-small">{shape === 'both' ? t('broadcast.live-dialog.adds-two-streams-one', { platform: label }) : fresh ? t('broadcast.live-dialog.wide-tall-stream') : ''}</small>
      </div>
      {fixed ? (
        more ? (
          <label className="lv-field">
            <span>{t('broadcast.live-dialog.server-address')}</span>
            <Input className="lv-url" value={url} placeholder={known?.url || SERVER_SHAPE} onChange={(e) => setUrl(e.target.value)} aria-label={t('broadcast.live-dialog.server-address')} />
          </label>
        ) : <button type="button" className="lv-more" onClick={() => setMore(true)}>{t('broadcast.live-dialog.show-more-server')}</button>
      ) : null}
      <small className="lv-small">{t('broadcast.live-dialog.kept-encrypted-computer', { platform: label })}</small>
    </Dialog>
  );
}

/**
 * My streams: the list, and the screens it opens. Props are those Go Live's old
 * box had, so the studio window opens it as it did. `onReady` is told of the
 * streams that can go out from now: added with a key, or given the one they
 * waited for. With `start.platform` it is that platform's key and nothing
 * else, and closes once it is saved.
 * @param {{ shell, toast, onClose, onChanged?: (list) => void, onKeyChanged?: (id) => void, onRemoved?: (id) => void, onReady?: (ids: string[]) => void, start?: { add?: boolean, platform?: string, id?: string } }} props
 */
export function LiveDialog({ shell, toast, onClose, onChanged, onKeyChanged, onRemoved, onReady, start = null }) {
  const [list, setList] = useState(null);
  const [platforms, setPlatforms] = useState(null);
  const [screen, setScreen] = useState(start?.add ? { add: true, first: start.platform || null } : null);
  const [menu, setMenu] = useState(null);
  const [removing, setRemoving] = useState(null); // the stream asked about, when removing it would stop it on air
  const started = useRef(false);
  const listRef = useRef(list);
  listRef.current = list;

  const reload = useCallback(async () => {
    const found = await shell.live.destinations().catch(() => null);
    // Not read this time: the bar keeps the streams it had.
    if (!found) { setList((was) => was || []); return []; }
    setList(found);
    onChanged?.(found);
    return found;
  }, [shell, onChanged]);

  useEffect(() => {
    reload().then((found) => {
      if (start?.id && !started.current) {
        started.current = true;
        const d = found.find((x) => x.id === start.id);
        if (d) setScreen({ editing: d, focusKey: true });
      }
    });
    shell.live.platforms().then(setPlatforms).catch(() => setPlatforms(null));
  }, [shell, reload, start]);

  const remove = async (id) => {
    const next = await shell.live.removeDestination({ id }).catch(() => null);
    if (!next) return;
    setList(next);
    onChanged?.(next);
    onRemoved?.(id);
  };
  // A stream that is going out now is asked about first (B152): removing it stops it.
  const askRemove = async (d) => {
    const s = await shell.live.status().catch(() => null);
    if (s?.live && s.destinations?.some((x) => x.id === d.id)) setRemoving(d); else remove(d.id);
  };

  if (removing) {
    return (
      <Dialog title={t('profiles.remove-name', { name: removing.name })} className="lv-ask lv-removing" onClose={() => setRemoving(null)} actions={(
        <>
          <Button label={t('studio.live-bar.keep-going')} className="lv-keep" onClick={() => setRemoving(null)} />
          <Button primary label={t('common.remove')} className="lv-remove-now" onClick={() => { const { id } = removing; setRemoving(null); remove(id); }} />
        </>
      )}>
        <p className="lv-lead">{t('broadcast.live-dialog.stream-part-broadcast')}</p>
      </Dialog>
    );
  }

  if (screen) {
    return (
      <StreamForm shell={shell} toast={toast} platforms={platforms} editing={screen.editing || null} focusKey={screen.focusKey || Boolean(screen.first)} first={screen.first || null}
        onSaved={(id, next) => {
          const ready = nowReady(listRef.current || [], next);
          setList(next);
          onChanged?.(next);
          if (id) onKeyChanged?.(id);
          if (!id || ready.length) onReady?.(ready);
        }}
        onDone={() => (screen.first ? onClose() : setScreen(null))} onCancel={() => (screen.first ? onClose() : setScreen(null))} />
    );
  }

  return (
    <Dialog title={t('common.my-streams')} className="lv-dialog lv-mine" onClose={onClose} actions={<Button primary label={t('common.done')} onClick={onClose} className="lv-done" />}>
      <p className="lv-lead">{t('broadcast.live-dialog.set-once-icons')}</p>
      {list == null ? null : list.length ? (
        <ul className="lv-list">
          {list.map((d) => (
            <li key={d.id} className="lv-dest" data-id={d.id} data-platform={d.platform} data-shape={d.shape}>
              <Logo platform={d.platform} platforms={platforms} />
              <span className="lv-who">
                <b>{d.name}</b>
                <small>{d.hasKey
                  ? `${platformName(d.platform, platforms)} · ${d.shape === 'tall' ? t('common.tall') : t('common.wide')}${d.platform === 'instagram' ? ` · ${t('broadcast.live-dialog.new-key-each')}` : ''}`
                  : `${d.shape === 'tall' ? t('common.tall') : t('common.wide')} · ${t('broadcast.live-dialog.needs-a-key')}`}</small>
              </span>
              {d.hasKey ? null : <Button label={t('common.add-key')} className="lv-addkey" onClick={() => setScreen({ editing: d, focusKey: true })} />}
              <button type="button" className="lv-more-btn" aria-label={t('broadcast.live-dialog.more-for-name', { name: d.name })} title={t('broadcast.live-dialog.more-for-name', { name: d.name })}
                onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setMenu({ x: r.left, y: r.bottom + 2, d }); }}>
                <Icon name="more" size={16} />
              </button>
            </li>
          ))}
        </ul>
      ) : <p className="lv-none">{t('broadcast.live-dialog.nothing-set-yet')}</p>}
      {list?.some((d) => d.platform !== 'custom') ? <p className="lv-pnote lv-order" role="note"><Icon name="info" size={14} />{t('broadcast.live-dialog.open-page-first')}</p> : null}
      <div className="lv-add">
        <Button icon="plus" label={t('broadcast.live-dialog.add-a-stream')} className="lv-add-stream" onClick={() => setScreen({ add: true })} />
      </div>
      {list?.some((d) => d.platform === 'youtube') ? <WatchAccount shell={shell} toast={toast} /> : null}
      {menu ? (
        <Menu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={[
          { label: t('common.change'), icon: 'settings', run: () => setScreen({ editing: menu.d }) },
          { label: t('common.remove'), icon: 'trash', run: () => askRemove(menu.d) },
        ]} />
      ) : null}
    </Dialog>
  );
}

/**
 * What Live Broadcast opens on while there is no stream (S59): the question,
 * and the platforms to answer it with, in the main space. One pressed asks for
 * its key, and that is all.
 * @param {{ platforms: object|null, onPick: (platform: string) => void, onTry?: () => void, onLater: () => void }} props
 */
export function WhereToGo({ platforms, onPick, onTry = null, onLater }) {
  return (
    <section className="lv-where" aria-label={t('broadcast.live-dialog.do-want-go')}>
      <h2>{t('broadcast.live-dialog.do-want-go')}</h2>
      <p>{t('broadcast.live-dialog.choose-one-paste')}</p>
      <div className="lv-where-grid">
        {PLATFORM_ORDER.map((p) => (
          <button key={p} type="button" className="lv-where-pt" data-platform={p} onClick={() => onPick(p)}>
            <Logo platform={p} platforms={platforms} size={34} /><span>{platformName(p, platforms)}</span>
          </button>
        ))}
      </div>
      <div className="lv-where-else">
        {onTry ? <Button icon="play" label={t('broadcast.live-dialog.try-it-first')} className="lv-where-try" title={t('broadcast.live-dialog.same-going-live')} onClick={onTry} /> : null}
        <Button label={t('broadcast.live-dialog.set-picture-first')} className="lv-where-later" onClick={onLater} />
      </div>
    </section>
  );
}

export const LIVE_CSS = `
.lv-where { flex: 1; min-height: 0; overflow: auto; display: flex; flex-direction: column; align-items: center; justify-content: safe center; gap: 6px; padding: 24px; box-sizing: border-box; }
.lv-where h2 { margin: 0; font-size: 22px; font-weight: 600; color: var(--ink); text-align: center; }
.lv-where p { margin: 0 0 14px; max-width: 560px; font-size: 14px; line-height: 1.5; color: var(--ink-2); text-align: center; }
.lv-where-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(136px, 1fr)); gap: 10px; width: min(760px, 100%); }
.lv-where-pt { display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 9px; min-height: 92px; padding: 10px 8px; border: 1px solid var(--line-soft); border-radius: 10px; background: var(--surface); color: var(--ink); font: inherit; font-size: 13.5px; font-weight: 600; cursor: pointer; }
.lv-where-pt:hover { border-color: var(--accent); }
.lv-where-pt .lv-logo { border-radius: 9px; }
.lv-where-else { display: flex; flex-wrap: wrap; justify-content: center; gap: 10px; margin-top: 18px; }
.lv-dialog { width: min(452px, 92vw); }
.lv-lead { margin: 0 0 10px; color: var(--ink-2); font-size: 13px; line-height: 1.5; }
.lv-list { list-style: none; margin: 0; padding: 0; display: grid; gap: 6px; }
.lv-dest { display: flex; align-items: center; gap: 11px; min-height: 52px; padding: 6px 8px 6px 10px; border: 1px solid var(--line-soft); border-radius: 9px; background: var(--surface); }
.lv-logo { flex: none; display: grid; place-items: center; border-radius: 8px; background: var(--n-50, #5e6571); color: #fff; font-weight: 700; }
.lv-who { flex: 1; min-width: 0; display: grid; }
.lv-who b { font-size: 13.5px; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.lv-who small { font-size: 12px; color: var(--ink-2); }
.lv-more-btn { width: 32px; height: 32px; display: grid; place-items: center; border: 0; border-radius: 6px; background: transparent; color: var(--ink-2); cursor: pointer; }
.lv-more-btn:hover { background: var(--hover, rgba(0,0,0,.06)); }
.lv-none { color: var(--ink-3); font-size: 13px; margin: 0; }
.lv-add { display: flex; justify-content: flex-start; margin-top: 10px; }
.lv-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 6px; }
.lv-pt { display: flex; align-items: center; gap: 8px; height: 44px; padding: 0 9px; border: 1px solid var(--line-soft); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; font-size: 13px; cursor: pointer; }
.lv-pt:hover { border-color: var(--line); }
.lv-pt.on { border-color: var(--accent); background: color-mix(in srgb, var(--accent) 12%, var(--surface)); font-weight: 600; }
.lv-help { margin: 12px 0 10px; font-size: 13px; line-height: 1.5; color: var(--ink-2); }
.lv-help a { color: var(--accent); }
.lv-pnote { display: flex; align-items: flex-start; gap: 6px; margin: -4px 0 10px; padding: 6px 8px; border-radius: 6px; background: var(--sunken); font-size: 12.5px; line-height: 1.45; color: var(--ink-2); }
.lv-pnote svg { flex: none; margin-top: 2px; }
.lv-url, .lv-keyfield, .lv-name { height: 34px; padding: 0 10px; border: 1px solid var(--line); border-radius: 7px; box-sizing: border-box; width: 100%; font: inherit; background: var(--surface); color: var(--ink); }
.lv-keyfield { flex: 1; min-width: 0; width: auto; }
.lv-paste, .lv-addkey, .lv-add-stream { border: 1px solid var(--line) !important; }
.lv-form .lv-field { display: flex; flex-direction: column; gap: 4px; margin-bottom: 10px; font-size: 12.5px; color: var(--ink-2); }
.lv-keyline { display: flex; gap: 6px; }
.lv-keyline .rw-input { flex: 1; min-width: 0; }
.lv-seg { display: inline-flex; align-self: flex-start; padding: 2px; gap: 2px; background: var(--n-10, #eceef1); border: 1px solid var(--line-soft); border-radius: 8px; }
.lv-seg button { height: 28px; padding: 0 14px; border: 0; border-radius: 6px; background: transparent; color: var(--ink-2); font: inherit; font-size: 13px; cursor: pointer; }
.lv-seg button.on { background: var(--surface); color: var(--ink); font-weight: 600; box-shadow: 0 1px 2px rgba(15,20,30,.08); }
.lv-small { font-size: 12px; color: var(--ink-3); }
.lv-more { align-self: flex-start; display: block; border: 0; padding: 0; height: 26px; background: transparent; color: var(--accent); font: inherit; font-size: 13px; cursor: pointer; margin-bottom: 4px; }
.st-live-badge { position: absolute; top: 12px; right: 12px; display: inline-flex; align-items: center; gap: 6px; background: #e5484d; color: #fff; font-size: 11.5px; font-weight: 800; letter-spacing: 0.06em; padding: 4px 10px; border-radius: 6px; }
.st-live-badge i { width: 7px; height: 7px; border-radius: 50%; background: #fff; animation: rec-blink 1.2s infinite; }
`;
