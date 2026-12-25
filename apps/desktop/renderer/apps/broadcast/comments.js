// The comments beside the picture, and the sign-in they come with (B133).
//
// Read on this computer from the platform itself (main/live-viewers.js) while a
// broadcast is on: they come and go by themselves. They are shown in this
// window only and are never part of the picture that goes out.

import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Button, Icon, t } from '@rutba/office-ui';

const SAYS = {
  finding: () => t('broadcast.comments.looking-broadcast-tube'),
  reading: () => t('broadcast.comments.nobody-written-yet'),
  resting: () => t('broadcast.comments.tube-lets-rutba'),
  signin: () => t('broadcast.comments.tube-sign-ended'),
};
const WHO = { owner: () => t('common.you'), moderator: () => t('broadcast.comments.moderator'), member: () => t('broadcast.comments.member') };

/** The panel beside On air: nothing at all until there is a broadcast to read from. */
export function LiveComments({ shell }) {
  const [now, setNow] = useState({ comments: [], state: 'off' });
  const [shut, setShut] = useState(false);
  const list = useRef(null);
  const atEnd = useRef(true);
  useEffect(() => {
    let told = false;
    const off = shell.on('live:comments', (next) => { told = true; if (next) setNow(next); });
    shell.live.comments().then((next) => { if (!told && next) setNow(next); }).catch(() => {});
    return off;
  }, [shell]);
  // The newest stays in sight, unless the person has gone back to read an earlier one.
  useLayoutEffect(() => { if (list.current && atEnd.current) list.current.scrollTop = list.current.scrollHeight; }, [now, shut]);

  if (now.state === 'off') return null;
  const title = t('broadcast.comments.comments-tube');
  if (shut) {
    return <button type="button" className="lv-comments-open" aria-label={title} data-tip={title} onClick={() => { atEnd.current = true; setShut(false); }}><Icon name="comment" size={16} />{now.comments.length || null}</button>;
  }
  // What was read stays while it rests, with why no more comes under it.
  const say = now.comments.length && now.state === 'reading' ? null : SAYS[now.state]?.();
  return (
    <aside className="lv-comments" aria-label={title} data-state={now.state}>
      <header><b>{title}</b><Button label={t('common.hide')} className="lv-comments-hide" onClick={() => setShut(true)} /></header>
      <ul ref={list} tabIndex={0} aria-label={title} onScroll={(e) => { const l = e.currentTarget; atEnd.current = l.scrollHeight - l.scrollTop - l.clientHeight < 24; }}>
        {now.comments.map((c) => (
          <li key={c.id} data-who={c.who || undefined}>
            <b dir="auto">{c.name}</b>{WHO[c.who] ? <i>{WHO[c.who]()}</i> : null}{c.paid ? <em>{c.paid}</em> : null}
            <p dir="auto">{c.text}</p>
          </li>
        ))}
      </ul>
      {say ? <p className="lv-comments-say" role="status">{say}</p> : null}
    </aside>
  );
}

/** Under My streams, once one of them is YouTube's: the sign-in that reads viewers and comments. */
export function WatchAccount({ shell, toast }) {
  const [account, setAccount] = useState(null);
  const [busy, setBusy] = useState(false);
  useEffect(() => { shell.live.watchAccount().then(setAccount).catch(() => {}); }, [shell]);
  if (!account?.offered) return null;
  const run = async (what) => {
    setBusy(true);
    try { setAccount(await what()); } catch (err) { toast(err.message, { tone: 'bad', ms: 7000 }); }
    setBusy(false);
  };
  const link = (label, url) => <a href={url} onClick={(e) => { e.preventDefault(); shell.shell.openExternal({ url }).catch(() => {}); }}>{label}</a>;
  const needs = !account.email || account.again;
  return (
    <section className="lv-watch" data-signed={needs ? '0' : '1'}>
      <div>
        <b>{t('broadcast.comments.viewers-comments-tube')}</b>
        <small>{busy ? t('talk.finish-signing-browser') : needs ? t('broadcast.comments.sign-once-show') : t('talk.signed-name', { name: account.email })}</small>
        <small className="lv-watch-links">
          {link(t('broadcast.comments.you-tubes-terms'), 'https://www.youtube.com/t/terms')}
          {link(t('broadcast.comments.googles-privacy'), 'https://www.google.com/policies/privacy')}
          {account.email ? link(t('broadcast.comments.google-account-allows'), 'https://security.google.com/settings/security/permissions') : null}
        </small>
      </div>
      {needs ? <Button label={t('common.sign-in')} className="lv-watch-in" disabled={busy} onClick={() => run(() => shell.live.watchSignIn({}))} /> : null}
      {account.email ? <Button label={t('common.sign-out')} className="lv-watch-out" disabled={busy} onClick={() => run(() => shell.live.watchSignOut())} /> : null}
    </section>
  );
}

export const COMMENTS_CSS = `
.st-stage-row { flex: 1; min-height: 0; display: flex; }
.st-stage-row > .st-stage { min-width: 0; }
.lv-comments { flex: none; width: clamp(200px, 21vw, 320px); display: flex; flex-direction: column; min-height: 0; border-inline-start: 1px solid var(--line-soft); background: var(--surface); color: var(--ink); font-size: 13px; }
.lv-comments header { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding: 6px 8px 6px 12px; border-bottom: 1px solid var(--line-soft); }
.lv-comments ul { flex: 1; min-height: 0; overflow-y: auto; list-style: none; margin: 0; padding: 8px 12px; display: flex; flex-direction: column; gap: 8px; }
.lv-comments li b { font-weight: 600; color: var(--ink-2); font-size: 12px; }
.lv-comments li i, .lv-comments li em { font-style: normal; font-size: 11.5px; margin-inline-start: 6px; color: var(--ink-3); }
.lv-comments li em { color: var(--ink); font-weight: 700; }
.lv-comments li p { margin: 1px 0 0; line-height: 1.4; overflow-wrap: anywhere; }
.lv-comments-say { margin: 0; padding: 8px 12px; color: var(--ink-2); font-size: 12.5px; line-height: 1.45; border-top: 1px solid var(--line-soft); }
.lv-comments-open { flex: none; align-self: flex-start; display: flex; align-items: center; gap: 5px; margin: 12px 8px; min-width: 32px; height: 32px; padding: 0 8px; border: 1px solid var(--line-soft); border-radius: 7px; background: var(--surface); color: var(--ink-2); font: inherit; font-size: 12px; cursor: pointer; }
.lv-watch { display: flex; align-items: center; gap: 8px; margin-top: 14px; padding-top: 12px; border-top: 1px solid var(--line-soft); }
.lv-watch > div { flex: 1; min-width: 0; display: grid; gap: 2px; font-size: 13px; }
.lv-watch b { font-weight: 600; }
.lv-watch small { font-size: 12px; line-height: 1.45; color: var(--ink-2); overflow-wrap: anywhere; }
.lv-watch-links { display: flex; flex-wrap: wrap; gap: 2px 12px; }
.lv-watch-links a { color: var(--accent); }
.lv-watch-in, .lv-watch-out { flex: none; border: 1px solid var(--line) !important; }
`;
