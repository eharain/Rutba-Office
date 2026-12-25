// Viewers and comments in Live Broadcast's window (B133), with Google and
// YouTube stood in for on this computer: the sign-in under My streams, the
// number in the bar and the comments beside the picture coming by themselves
// once the stream is live, and all of it gone when the broadcast ends or the
// person signs out. The stream goes to a local ingest (verify-broadcast-live.js),
// and nothing is asked of a real platform: a request the stand-in does not
// know is refused here. Run alone with RUTBA_VERIFY_ONLY=broadcast-comments.

import fs from 'node:fs';
import path from 'node:path';
import { shell } from 'electron';
import { emptyStack } from '@rutba/studio/stack';
import { seedSetup, restoreSetup, CHECK_SOUNDS } from './verify-studio-seed.js';
import { startIngest } from './verify-broadcast-live.js';
import { letGoOfStudioWindows } from './verify-let-go.js';
import { drawnAs } from './verify-keys.js';

const KEY = 'comments-key-3W8r';
const EMAIL = 'shop@example.com';

/** Google's sign-in and YouTube's answers, for this window's own requests. */
function standInYouTube() {
  const real = { fetch: globalThis.fetch, open: shell.openExternal };
  const seen = { scope: '', asked: [], revoked: [], unknown: [], watching: 7, said: [] };
  const jwt = `x.${Buffer.from(JSON.stringify({ email: EMAIL })).toString('base64url')}.x`;
  const reply = (body) => new Response(JSON.stringify(body), { status: 200, headers: { 'Content-Type': 'application/json' } });
  globalThis.fetch = async (url, init) => {
    const u = new URL(typeof url === 'string' ? url : url.url || String(url));
    if (!/(^|\.)googleapis\.com$/.test(u.hostname)) return real.fetch(url, init);
    if (u.pathname === '/token') return reply({ access_token: 'stand-in', refresh_token: 'stand-in-refresh', expires_in: 3600, id_token: jwt });
    if (u.pathname === '/revoke') { seen.revoked.push(new URLSearchParams(init.body).get('token')); return reply({}); }
    const what = u.pathname.replace('/youtube/v3/', '');
    seen.asked.push(what);
    if (u.href.includes(KEY)) seen.unknown.push('the key was sent');
    if (what === 'liveBroadcasts') return reply({ items: [{ id: 'v', snippet: { liveChatId: 'chat' }, contentDetails: { boundStreamId: 's' } }] });
    if (what === 'liveStreams') return reply({ items: [{ id: 's', cdn: { ingestionInfo: { streamName: KEY } } }] });
    if (what === 'videos') return reply({ items: [{ id: 'v', liveStreamingDetails: { concurrentViewers: String(seen.watching) } }] });
    if (what === 'liveChat/messages') return reply({ items: seen.said.splice(0), nextPageToken: 'n', pollingIntervalMillis: 5000 });
    seen.unknown.push(what);
    return new Response('{}', { status: 404 });
  };
  // The browser: it agrees at once, as a person would on Google's page.
  shell.openExternal = async (href) => {
    const u = new URL(href);
    if (u.hostname !== 'accounts.google.com') { seen.unknown.push(u.hostname); return; }
    seen.scope = u.searchParams.get('scope');
    await real.fetch(`${u.searchParams.get('redirect_uri')}?code=c&state=${encodeURIComponent(u.searchParams.get('state'))}`);
  };
  return { seen, letGo: () => { globalThis.fetch = real.fetch; shell.openExternal = real.open; } };
}

const message = (id, name, text, who = {}) => ({ id, snippet: { type: 'textMessageEvent', displayMessage: text, publishedAt: new Date().toISOString() }, authorDetails: { displayName: name, ...who } });

export async function verifyBroadcastComments(h, { dir }) {
  const { open, check, until, wait, errorsIn } = h;
  const ok = (p) => p.then(() => true).catch(() => false);
  const google = standInYouTube();
  const { seen: asked } = google;
  let js = null;
  let kept = null;
  let ingest = null;
  try {
    ingest = await startIngest();
    const win = await open('broadcast');
    js = (code) => win.webContents.executeJavaScript(code);
    const q = (sel) => `document.querySelector(${JSON.stringify(sel)})`;
    const click = (sel) => js(`(${q(sel)}?.click(), 1)`);
    const there = (sel, what, ms = 8000) => ok(until(() => js(`Boolean(${q(sel)})`), what, ms));
    const gone = (sel, what, ms = 8000) => ok(until(() => js(`!${q(sel)}`), what, ms));
    const capture = async (name) => {
      if (!process.env.RUTBA_VERIFY_CAPTURE) return;
      win.webContents.invalidate();
      await wait(700);
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, name), (await win.webContents.capturePage()).toPNG());
    };
    for (const d of await js(`window.rutbaOffice.live.destinations()`)) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`);
    await js(`window.rutbaOffice.live.saveDestination(${JSON.stringify({ platform: 'youtube', name: 'Shop', url: `rtmp://127.0.0.1:${ingest.port}/live2`, key: KEY, shape: 'wide' })})`);
    fs.mkdirSync(path.join(dir, 'comment-recordings'), { recursive: true });
    kept = await seedSetup(js, { app: 'broadcast', stack: { ...emptyStack(), sounds: CHECK_SOUNDS(true) }, studio: { size: 720, fps: 30, countdown: 0, folder: path.join(dir, 'comment-recordings'), liveCopy: false, minimise: false, shot: 'program', shotTimer: 0 } });
    await win.webContents.reload();
    await there('.lv-bar .lv-cfg', 'the bar', 15000);

    // A build with no client for YouTube: nothing about it in My streams.
    await js(`window.rutbaOffice.oauth.setClientId({ provider: 'youtube', clientId: '' })`);
    await click('.lv-cfg');
    await there('.lv-mine .lv-dest', 'My streams');
    await wait(400);
    const without = await js(`Boolean(${q('.lv-watch')})`);
    await click('.lv-done');
    await gone('.lv-mine', 'My streams closed');
    await js(`window.rutbaOffice.oauth.setClientId({ provider: 'youtube', clientId: '1-check.apps.googleusercontent.com' })`);
    await click('.lv-cfg');
    const offered = await there('.lv-watch .lv-watch-in', 'the sign-in');
    const links = await js(`[...document.querySelectorAll('.lv-watch a')].map((a) => a.href)`);
    await capture('live-watch-offered.png');
    await click('.lv-watch-in');
    const signed = await there('.lv-watch[data-signed="1"] .lv-watch-out', 'signed in');
    const says = await js(`${q('.lv-watch')}?.textContent || ''`);
    await capture('live-watch-signed.png');
    check('broadcast comments: My streams offers the YouTube sign-in only in a build that has one, says that it only reads, links the terms and the privacy policy, asks to read and nothing more, and shows whose account it is',
      !without && offered && links.some((l) => l.includes('youtube.com/t/terms')) && links.some((l) => l.includes('privacy')) && signed && says.includes(EMAIL) && /youtube\.readonly/.test(asked.scope) && !/force-ssl|upload/.test(asked.scope),
      JSON.stringify({ without, offered, links, signed, scope: asked.scope }));
    await click('.lv-done');
    await gone('.lv-mine', 'My streams closed');

    const quiet = { panel: await js(`Boolean(${q('.lv-comments')})`), asked: asked.asked.length };
    const widthOf = () => js(`(() => { const s = ${q('.st-stage')}; const c = ${q('.st-air canvas')}; return { comments: ${q('.lv-comments')}?.clientWidth || 0, stage: s.clientWidth, over: s.scrollWidth - s.clientWidth, picture: Math.round(c?.getBoundingClientRect().width || 0), page: document.documentElement.scrollWidth - window.innerWidth }; })()`);
    asked.said.push(message('m1', 'Ann', 'Is the blue one still there?'), message('m2', 'Rutba shop', 'Yes, three left', { isChatOwner: true }));
    await js(`(() => { const t = ${q('.lv-tile')}; if (t && t.dataset.state !== 'on') t.querySelector('.lv-tile-go').click(); })()`);
    await ok(until(() => js(`${q('.lv-go')}?.disabled === false`), 'Go live ready', 15000));
    await click('.lv-go');
    const number = await ok(until(() => js(`/7/.test(${q('.st-viewers')}?.textContent || '')`), 'the number', 30000));
    const came = await ok(until(() => js(`document.querySelectorAll('.lv-comments li').length === 2`), 'the comments', 15000));
    const panel = await js(`({ text: ${q('.lv-comments')}?.textContent || '', who: [...document.querySelectorAll('.lv-comments li')].map((l) => l.dataset.who || '') })`);
    const wide = await widthOf();
    await capture('live-comments.png');
    check('broadcast comments: nothing is asked and no panel is there before a stream is live; then the number is in the bar and the comments are beside the picture, by themselves, with YouTube named and the key never sent',
      !quiet.panel && quiet.asked === 0 && number && came && panel.text.includes(drawnAs('Comments from YouTube')) && panel.text.includes('three left') && panel.who.join() === ',owner' && asked.unknown.length === 0,
      JSON.stringify({ quiet, number, came, panel, unknown: asked.unknown }));
    check('broadcast comments: with the comments open the picture is at least twice as wide as they are and nothing runs off the side',
      wide.over <= 0 && wide.page <= 0 && wide.comments > 0 && wide.picture >= wide.comments * 2, JSON.stringify(wide));

    await click('.lv-comments-hide');
    const hidden = await gone('.lv-comments', 'the comments hidden');
    asked.said.push(message('m3', 'Bea', 'مرحبا'));
    const counted = await ok(until(() => js(`/3/.test(${q('.lv-comments-open')}?.textContent || '')`), 'the count with a new one', 20000));
    await click('.lv-comments-open');
    const again = await ok(until(() => js(`document.querySelectorAll('.lv-comments li').length === 3`), 'shown again', 5000));
    check('broadcast comments: the panel can be hidden and opened, and a comment that comes meanwhile is counted and there', hidden && counted && again, JSON.stringify({ hidden, counted, again }));

    // Signing out while live: the number and the comments go, the broadcast does not.
    await click('.lv-cfg');
    await there('.lv-watch-out', 'Sign out');
    await click('.lv-watch-out');
    const out = await there('.lv-watch[data-signed="0"]', 'signed out');
    const emptied = await gone('.lv-comments', 'no comments') && await gone('.st-viewers', 'no number');
    const live = await js(`window.rutbaOffice.live.status().then((s) => s.live)`);
    check('broadcast comments: Sign out withdraws the permission at Google and takes the number and the comments away, and the broadcast goes on',
      out && emptied && live && asked.revoked.join() === 'stand-in-refresh', JSON.stringify({ out, emptied, live, revoked: asked.revoked }));

    await click('.lv-watch-in');
    await there('.lv-watch[data-signed="1"]', 'signed in again');
    await click('.lv-done');
    const back = await there('.lv-comments', 'the comments back during the broadcast', 20000);
    await js(`window.rutbaOffice.live.stop()`);
    const ended = await gone('.lv-comments', 'gone at the end') && await gone('.st-viewers', 'no number at the end');
    const n = asked.asked.length;
    await wait(1500);
    check('broadcast comments: signed in during a broadcast they come by themselves, and when it ends they go and nothing more is asked', back && ended && asked.asked.length === n, JSON.stringify({ back, ended, before: n, after: asked.asked.length }));

    const complaints = await errorsIn(win);
    check('broadcast comments: none of that reported an error', complaints.length === 0, complaints.join(' | ') || 'nothing reported');
  } catch (err) {
    check('broadcast comments: the check ran to the end', false, err?.message || String(err));
  } finally {
    if (js) {
      await js(`window.rutbaOffice.live.stop()`).catch(() => {});
      await js(`window.rutbaOffice.live.watchSignOut()`).catch(() => {});
      await js(`window.rutbaOffice.oauth.setClientId({ provider: 'youtube', clientId: '' })`).catch(() => {});
      for (const d of (await js(`window.rutbaOffice.live.destinations()`).catch(() => [])) || []) await js(`window.rutbaOffice.live.removeDestination({ id: ${JSON.stringify(d.id)} })`).catch(() => {});
      if (kept) await restoreSetup(js, kept).catch(() => {});
    }
    google.letGo();
    ingest?.cut();
    ingest?.server.close();
    letGoOfStudioWindows();
  }
}
