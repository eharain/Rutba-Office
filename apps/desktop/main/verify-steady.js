// What keeps a window check steady beside other lanes (2.28.0).
//
// Eleven checks failed once each in the 2.27.0 gate while other lanes ran, and
// passed alone (D-2026-11-24-01). In none of them was the window slow: the
// wait that gave up had its whole 15 seconds. The check's own press or key
// had no effect at all, in one of three ways:
//
//   - a menu or the ribbon's KeyTips, which the window puts away when it loses
//     the keyboard or is resized, were put away from outside the check in the
//     middle of its keys (02.0035, 02.0040, 01.0087 and the three after it);
//   - a handle was read where it stood a moment before the sheet came to rest,
//     and the drag began beside it (08.0010 and the two after it, 09.0237);
//   - a file being read took longer than a fixed wait (12.0135).
//
// So a check here says what it saw, and tries again only on that evidence:
//
//   - outside(): what reached the page from outside the check (the window lost
//     the keyboard, or was resized). steadily() runs a step again, at most
//     three times, only when one of those was seen during a try that failed. A
//     try that fails with nothing seen is the window's own fault and fails at
//     once, and the check's detail says how many tries it took and what was seen.
//   - still(): a point read until two readings a moment apart agree.
//   - pressWatch() and pressLanded(): what took the next press of the mouse, so
//     a drag is tried again only when its press landed beside the handle. A
//     press that landed on the handle and did nothing fails.
//   - releaseWatch() and strayReleases(): where the page heard the button let
//     go during a drag. A drag that stopped half way (07.0152, 23 Dec 2026)
//     says in its detail whether a release the check never sent ended it.
//   - entryWatch() and entryHeard(): what the page saw while a cell was typed
//     into. An entry lost in a gate (B122: one in a run, never the same cell,
//     and not brought about since) says in the check's detail whether F2 came,
//     whether the editor opened, and whether the page had lost the keyboard
//     when it went. It is a record only: nothing is tried again on it.
//
// None of this passes a window that does the wrong thing: every try is judged
// by the same test as before, and the tries are in the detail.

/**
 * Bring a window's page to the front of the keyboard. Off the desktop the
 * window itself is never activated: that would take the keyboard from
 * whoever is working at the machine, and from a window of another lane's
 * check beside it, which the page there sees as a blur from outside (B64).
 * The page needs no activation to take synthetic input: sendInputEvent and
 * insertText reach a page whose window is not the desktop's. Watched on a
 * display of its own (RUTBA_WINDOW_DISPLAY=secondary or above) the window is
 * brought forward too, as a person watching expects.
 */
export function raise(win) {
  if (process.env.RUTBA_WINDOW_DISPLAY !== 'offscreen') win.focus();
  win.webContents.focus();
}

/** Begin noting, in a window's page, what reaches it from outside a check: 'blur' (the window, not a field) and 'resize'. */
export const outside = (js) => js(`(() => {
  if (window.__rutbaOutside) return window.__rutbaOutside.length;
  const seen = window.__rutbaOutside = [];
  window.addEventListener('blur', (e) => { if (e.target === window) seen.push('blur'); });
  window.addEventListener('resize', () => seen.push('resize'));
  return 0;
})()`);

/** What has been noted since the first `from` of them. */
export const outsideSince = (js, from) => js(`(window.__rutbaOutside || []).slice(${Number(from) || 0})`);

/**
 * Run `attempt` (async, answering an object with `ok`) and, when it fails with
 * something from outside seen in the page during it, run it again: at most
 * `tries` times. Answers the last try's answer with `tries` (how many were
 * made) and `seen` (what came from outside during the tries that failed).
 *
 * @param {(code: string) => Promise<any>} js runs code in the window's page
 * @param {(n: number) => Promise<{ ok: boolean }>} attempt
 */
export async function steadily(js, attempt, { tries = 3 } = {}) {
  const seen = [];
  let last = { ok: false };
  for (let n = 1; n <= tries; n++) {
    const from = await outside(js).catch(() => 0);
    last = await attempt(n);
    if (last?.ok) return { ...last, tries: n, seen };
    const during = await outsideSince(js, from).catch(() => []);
    if (!during.length) return { ...last, tries: n, seen };
    seen.push(...during);
  }
  return { ...last, tries, seen };
}

/**
 * A point read until it stands still: `read` (async, answering { x, y } or
 * null) asked every `gap` ms until two readings in a row agree within a pixel,
 * for at most `limit` ms. Answers the last reading either way.
 */
export async function still(read, wait, { gap = 120, limit = 4000 } = {}) {
  const started = Date.now();
  let was = await read();
  for (let n = 0; n < Math.ceil(limit / gap); n++) {
    await wait(gap);
    const now = await read();
    if (was && now && Math.abs(now.x - was.x) <= 1 && Math.abs(now.y - was.y) <= 1) return now;
    was = now;
    if (Date.now() - started > limit) break;
  }
  return was;
}

/**
 * Note what takes the next press of the mouse in the page: whether it was the
 * handle (`selector`, or something inside it), and the class of what it was.
 */
export const pressWatch = (js, selector) => js(`(() => {
  window.__rutbaPressed = null;
  window.addEventListener('mousedown', (e) => {
    const n = e.target;
    const el = n && typeof n.closest === 'function' ? n : null;
    window.__rutbaPressed = {
      handle: Boolean(el && el.closest(${JSON.stringify(selector)})),
      took: String((el && el.getAttribute('class')) || (n && n.tagName) || 'nothing').slice(0, 60),
    };
  }, { capture: true, once: true });
  return 1;
})()`);

/** What took the press noted by pressWatch, `{ handle, took }`: null when no press reached the page. */
export const pressLanded = (js) => js(`window.__rutbaPressed ?? null`);

/** Begin noting, in a window's page, every release of the mouse the browser itself brings it, and where. */
export const releaseWatch = (js) => js(`(() => {
  if (window.__rutbaReleases) { window.__rutbaReleases.length = 0; return 1; }
  const seen = window.__rutbaReleases = [];
  window.addEventListener('mouseup', (e) => { if (e.isTrusted) seen.push({ x: Math.round(e.clientX), y: Math.round(e.clientY) }); }, true);
  return 1;
})()`);

/** The releases noted since releaseWatch. */
export const releasesHeard = (js) => js(`(window.__rutbaReleases || []).slice()`);

/** Of the releases a drag's page heard, those that are not where the check let go (`to`): the check sent none of them. */
export const strayReleases = (heard, to) => (heard || []).filter((r) => Math.abs(r.x - Math.round(to.x)) > 1 || Math.abs(r.y - Math.round(to.y)) > 1);

/**
 * Begin noting, in a sheet window's page, what happens to the next entry: a
 * trusted 'F2' or 'Enter' arriving, the cell's 'editor' opening and 'gone', the
 * page's own 'blur' and 'focus' (the window, not a field). Each with the
 * milliseconds since this was asked.
 */
export const entryWatch = (js) => js(`(() => {
  const at = performance.now();
  if (window.__rutbaEntry) { window.__rutbaEntry.at = at; window.__rutbaEntry.seen.length = 0; return 1; }
  const watch = window.__rutbaEntry = { at, seen: [] };
  const say = (what) => { if (watch.seen.length < 40) watch.seen.push(what + ' ' + Math.round(performance.now() - watch.at)); };
  for (const type of ['blur', 'focus']) window.addEventListener(type, (e) => { if (e.target === window) say(type); });
  window.addEventListener('keydown', (e) => { if (e.isTrusted && (e.key === 'F2' || e.key === 'Enter')) say(e.key); }, true);
  let open = Boolean(document.querySelector('.sh-editor'));
  new MutationObserver(() => {
    const now = Boolean(document.querySelector('.sh-editor'));
    if (now !== open) { open = now; say(now ? 'editor' : 'gone'); }
  }).observe(document.body, { childList: true, subtree: true });
  return 1;
})()`);

/** What has been noted since entryWatch, in order. */
export const entryHeard = (js) => js(`(window.__rutbaEntry?.seen || []).slice()`);

/** Whether a drag that did nothing may be tried again: its press reached nothing, or landed beside the handle. */
export const missed = (landed) => !landed || landed.handle !== true;
