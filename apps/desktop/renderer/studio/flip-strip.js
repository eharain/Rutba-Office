// The strip under On air for a web page source (owner, 5 Nov: "user able to flip
// next and previous product from web CMS group as the display live").
//
//   Previous · 3 of 12 · Blue lawn kurta · Next
//
// The strip speaks the store's show-page contract (consumer's show-deck.ts):
// messages, never keys, so the page's Space never meets Live Broadcast's Space
// for Take. Page Up and Page Down do the same, so a presentation clicker works.
// A page that does not report its state is sent the arrow keys instead, and the
// strip then has only Previous and Next. A flip is on air at once: the page is
// one page, shared by Next and On air, and the strip says so.
//
// A page that says how many pictures its item has also gets two smaller buttons
// for the pictures of the item shown (S49). An older page says nothing of them
// and the strip is as it was.
//
// A source with several addresses (S86) has Previous and Next through all of
// them: "3 of 12" is then the address, with the page's name, and what the page
// says of its own items stands under it. Left and Right turn it too, while
// nothing else in the window has the keyboard.
//
// Also the box Set up › Add › Web page opens.

import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Button, Dialog, Field, Icon, t } from '@rutba/office-ui';
import { addressName, hasMoreInside, readAddresses } from './web-list.js';
import { AddressBox, Refused } from './web-list-props.js';

/** What the strip offers for a page's state, and its list of addresses: pure, so a check can read it. */
export function flipOffer(state, list = null) {
  const offer = pageOffer(state);
  if (!offer.show || !(list?.count > 1)) return offer;
  return {
    ...offer,
    list: { at: list.at, count: list.count, name: list.name },
    canPrevious: list.others || (!offer.unavailable && hasMoreInside(state, -1)),
    canNext: list.others || (!offer.unavailable && hasMoreInside(state, 1)),
  };
}

function pageOffer(state) {
  if (!state || state.status === 'off') return { show: false };
  if (state.status === 'unavailable') return { show: true, unavailable: true, canPrevious: false, canNext: false };
  const reported = Boolean(state.reported);
  const count = reported ? state.count : 0;
  const index = reported ? state.index : 0;
  const empty = reported && count === 0;
  const pictures = reported && Number.isInteger(state.pictures) ? state.pictures : null;
  return {
    show: true,
    unavailable: false,
    reported,
    empty,
    index,
    count,
    title: reported ? state.title : '',
    canPrevious: !empty && (!reported || state.loop || index > 0),
    canNext: !empty && (!reported || state.loop || index < count - 1),
    // The page takes the picture messages. They go round, so one other picture is enough for both ways.
    takesPictures: pictures !== null,
    picture: pictures ? Math.min(state.picture || 0, pictures - 1) : 0,
    pictures: pictures || 0,
    canPicture: !empty && pictures > 1,
  };
}

/**
 * Which way a key turns the page: 'next', 'previous' or null. Page Up and Page Down do so wherever nobody is typing, as a
 * clicker sends them. Left and Right turn a list of addresses only: they belong to whatever has the keyboard, so they do
 * when that is the strip, or nothing. A source with one address has the keys it had before lists.
 */
export function turnKey(e, strip, list) {
  const el = e.target;
  if (el?.tagName === 'INPUT' || el?.tagName === 'TEXTAREA' || el?.isContentEditable) return null;
  if (e.key === 'PageDown') return 'next';
  if (e.key === 'PageUp') return 'previous';
  if (!list || e.defaultPrevented || (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') || e.ctrlKey || e.altKey || e.metaKey || e.shiftKey) return null;
  if (el?.tagName !== 'BODY' && !strip?.contains(el)) return null;
  return e.key === 'ArrowRight' ? 'next' : 'previous';
}

function Strip({ item, web, primary }) {
  const offer = flipOffer(web.stateOf(item), web.listOf?.(item));
  const flip = (verb) => web.flip(item, verb);
  const strip = useRef(null);
  const sound = web.stateOf(item)?.sound;
  useEffect(() => {
    if (!primary) return undefined;
    const onKey = (e) => {
      const way = turnKey(e, strip.current, Boolean(offer.list));
      if (!way) return;
      e.preventDefault();
      if (way === 'next' ? offer.canNext : offer.canPrevious) web.next(item, way);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [primary, offer.canNext, offer.canPrevious, Boolean(offer.list), web, item]);
  if (!offer.show) return null;
  return (
    <div ref={strip} className="st-flip" role="group" aria-label={t('studio.flip-strip.flip-the-page')} data-id={item.id} data-status={offer.unavailable ? 'unavailable' : 'ready'} data-reported={offer.reported ? '1' : '0'}>
      <button type="button" className="st-flip-btn st-flip-prev" disabled={!offer.canPrevious} title={t('common.previous')} onClick={() => web.next(item, 'previous')}>
        <Icon name="chevronLeft" size={14} />{t('common.previous')} <kbd>PgUp</kbd> {/* words-ok: a key's name */}
      </button>
      <div className="st-flip-now" aria-live="polite">
        {offer.list ? (
          <>
            <small className="st-flip-at">{t('studio.flip-strip.n-of-count', { n: offer.list.at + 1, count: offer.list.count })}</small>
            <b className="st-flip-page">{offer.list.name}</b>
          </>
        ) : null}
        {offer.unavailable ? <b className="wn">{t('studio.not-available')}</b>
          : offer.reported ? (
            <>
              <small>{offer.empty ? t('studio.flip-strip.nothing-show-group') : t('studio.flip-strip.n-of-count', { n: offer.index + 1, count: offer.count })}</small>
              <b>{offer.title}</b>
              {offer.takesPictures ? (
                <span className="st-flip-pics">
                  <button type="button" className="st-flip-pic st-flip-pic-prev" disabled={!offer.canPicture} title={t('studio.flip-strip.previous-picture')} aria-label={t('studio.flip-strip.previous-picture')} onClick={() => flip('previousPicture')}><Icon name="chevronLeft" size={14} /></button>
                  <small>{offer.pictures ? t('studio.flip-strip.picture-n-count', { n: offer.picture + 1, count: offer.pictures }) : t('studio.flip-strip.no-pictures')}</small>
                  <button type="button" className="st-flip-pic st-flip-pic-next" disabled={!offer.canPicture} title={t('studio.flip-strip.next-picture')} aria-label={t('studio.flip-strip.next-picture')} onClick={() => flip('nextPicture')}><Icon name="chevronRight" size={14} /></button>
                </span>
              ) : null}
            </>
          ) : null}
      </div>
      <button type="button" className="st-flip-btn st-flip-next" disabled={!offer.canNext} title={t('common.next')} onClick={() => web.next(item, 'next')}>
        {t('common.next')} <kbd>PgDn</kbd> {/* words-ok: a key's name */}<Icon name="chevronRight" size={14} />
      </button>
      <button type="button" className={`st-flip-sound${sound ? ' on' : ''}`} title={sound ? t('studio.flip-strip.turn-pages-sound') : t('studio.flip-strip.turn-pages')} onClick={() => web.sound(item, !sound)}>
        <Icon name="speaker" size={16} />
      </button>
    </div>
  );
}

/**
 * The strip for every web page on air.
 * @param {object} p
 * @param {object} p.stack  the stack on air
 * @param {import('./web-source.js').WebSources} p.web  media.web
 */
export function FlipStrip({ stack, web }) {
  const pages = stack.items.filter((it) => it.on && it.kind === 'web' && it.live);
  if (!pages.length) return null;
  return (
    <div className="st-flips">
      {pages.map((it, i) => <Strip key={it.id} item={it} web={web} primary={i === 0} />)}
      <span className="st-flip-note">{t('studio.flip-strip.flip-goes-air')}</span>
    </div>
  );
}

/** The height of the strip and its note while a page says nothing of itself; a page with more to say makes it taller. */
const STRIP_HEIGHT = 84;

/**
 * The strip's place under the picture. While the setup has a web page the room is kept, whether the scene
 * showing has the page or not, so that the controls under it stay where they are as scenes change (B272).
 * @param {{ stack: object, web: object }} p
 */
export function FlipSlot({ stack, web }) {
  const slot = useRef(null);
  const [height, setHeight] = useState(STRIP_HEIGHT);
  const kept = stack.items.some((it) => it.kind === 'web' && it.live);
  // As tall as the strip has been: it does not shrink from one page to the next.
  useLayoutEffect(() => {
    const now = Math.ceil(slot.current?.firstElementChild?.offsetHeight || 0);
    if (now > height) setHeight(now);
  });
  return <div ref={slot} className="st-flip-slot" data-kept={kept ? '1' : undefined} style={kept ? { minHeight: height } : undefined}><FlipStrip stack={stack} web={web} /></div>;
}

/**
 * Add › Web page: the address, pasted, or several. https only; the store's Product Groups
 * screen has a copy button for each group's show address.
 * @param {{ onAdd: (o: { url: string, refs: string[], name: string }) => void, onClose: () => void, allowLoopback?: boolean }} p
 */
export function WebPageDialog({ onAdd, onClose, allowLoopback = false }) {
  const [text, setText] = useState('');
  const { urls, refused } = readAddresses(text, { allowLoopback });
  const ok = urls.length > 0;
  const add = () => { if (ok) onAdd({ url: urls[0], refs: urls, name: addressName(urls[0]) }); };
  return (
    <Dialog title={t('studio.flip-strip.add-web-page')} className="st-web-dialog" onClose={onClose} actions={(
      <>
        <Button label={t('common.cancel')} onClick={onClose} />
        <Button primary label={t('common.add')} className="st-web-add" disabled={!ok} onClick={add} />
      </>
    )}>
      <Field label={t('common.address')} hint={t('studio.flip-strip.page-starts-https')}>
        <AddressBox value={text} onChange={setText} onEnter={add} autoFocus />
      </Field>
      <div className="st-col-note">{t('studio.web-list.several-one-line')}</div>
      <Refused refused={refused} />
    </Dialog>
  );
}

export const FLIP_CSS = `
.st-flips { display: flex; flex-direction: column; align-items: center; gap: 4px; flex: none; }
.st-flip { display: flex; align-items: center; gap: 12px; padding: 8px 10px; background: var(--surface); border: 1px solid var(--line-soft); border-radius: 12px; }
.st-flip-btn { height: 44px; padding: 0 16px; border-radius: 8px; border: 1px solid var(--line); background: var(--surface); font: inherit; font-size: 14px; font-weight: 600; color: var(--ink); display: inline-flex; align-items: center; gap: 8px; cursor: pointer; }
.st-flip-btn:disabled { opacity: 0.45; cursor: default; }
.st-flip-next:not(:disabled) { background: var(--accent); border-color: var(--accent); color: #fff; }
.st-flip-btn kbd { display: inline-grid; place-items: center; height: 18px; padding: 0 5px; border-radius: 4px; background: var(--n-10, #eceef1); font-size: 10.5px; font-weight: 700; color: var(--ink-2); font-family: inherit; }
.st-flip-next:not(:disabled) kbd { background: rgba(255,255,255,0.25); color: #fff; }
.st-flip-now { display: flex; flex-direction: column; align-items: center; min-width: 220px; max-width: 360px; }
.st-flip-now small { font-size: 12px; color: var(--ink-2); }
.st-flip-now b { font-size: 14px; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.st-flip-pics { display: inline-flex; align-items: center; gap: 8px; margin-top: 2px; }
.st-flip-pic { width: 28px; height: 24px; padding: 0; border-radius: 6px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); display: inline-grid; place-items: center; cursor: pointer; }
.st-flip-pic:disabled { opacity: 0.45; cursor: default; }
.st-flip-now b.wn { color: #8a4b05; }
.st-flip-sound { width: 36px; height: 36px; border-radius: 8px; border: 1px solid var(--line); background: var(--surface); color: var(--ink-3); display: grid; place-items: center; cursor: pointer; }
.st-flip-sound.on { color: var(--accent); border-color: var(--accent); }
.st-flip-note { font-size: 12px; color: var(--ink-3); }
.st-web-dialog { width: min(480px, 92vw); }
.st-web-url { height: 34px; padding: 0 10px; border: 1px solid var(--line); border-radius: 7px; box-sizing: border-box; width: 100%; font: inherit; background: var(--surface); color: var(--ink); }
`;
