// The sizes of the Recorder's and Live Broadcast's pictures (B151): the
// picture keeps at least half the width of the window at every size the window
// may have, the scenes give way first, and nothing under the picture lies on
// anything else. Used by the checks of both apps; `win` is put back as it was.

const MEASURE = `(() => {
  const box = (sel) => { const el = [...document.querySelectorAll(sel)].find((n) => n.offsetParent !== null || n.getClientRects().length); if (!el) return null; const r = el.getBoundingClientRect(); return { l: Math.round(r.left), t: Math.round(r.top), r: Math.round(r.right), b: Math.round(r.bottom), w: Math.round(r.width), h: Math.round(r.height) }; };
  const stage = document.querySelector('.st-stage[data-room]');
  const label = (n) => { const r = n.querySelector('.st-scene-name')?.getBoundingClientRect(); return Boolean(r && r.width > 8 && r.height > 8); };
  return {
    window: [innerWidth, innerHeight], dir: document.documentElement.dir || 'ltr', level: stage?.dataset.room, tight: stage?.dataset.tight === '1',
    bar: box('.st-livebar'), stage: box('.st-stage[data-room]'), dock: box('.st-dock'), picture: box('.st-air') || box('.st-share .st-frame'), next: box('.st-next'), take: box('.st-take'),
    scenes: box('.st-scenes-area'), under: box('.st-stage[data-room] > .st-under-frame'), strip: box('.st-scenes'), named: [...document.querySelectorAll('.st-scenes .st-scene[data-scene]')].every(label), wider: document.documentElement.scrollWidth > innerWidth,
  };
})()`;

const over = (a, b) => Boolean(a && b && a.l < b.r - 1 && b.l < a.r - 1 && a.t < b.b - 1 && b.t < a.b - 1);

/** What is wrong with one measurement, in words; empty when nothing is. */
export function roomFaults(m) {
  const faults = [];
  if (!m.picture) return ['no picture'];
  if (m.picture.w < m.window[0] / 2 - 1) faults.push(`the picture is ${m.picture.w} of ${m.window[0]}`);
  if (Math.abs(m.picture.w / m.picture.h - 16 / 9) > 0.03) faults.push('the picture is not 16 by 9');
  if (m.wider) faults.push('the window scrolls sideways');
  if (!m.named) faults.push('a scene has no name to read');
  if (m.strip && m.strip.w < 240) faults.push(`the scenes have ${m.strip.w} px of the width`);
  for (const [name, a, b] of [['the picture and Next', m.picture, m.next], ['the picture and Take', m.picture, m.take], ['Next and Take', m.next, m.take], ['the picture and the scenes', m.picture, m.scenes], ['Next and the scenes', m.next, m.scenes], ['Take and the scenes', m.take, m.scenes], ['Take and the streams bar', m.take, m.bar], ['the picture and the streams bar', m.picture, m.bar]]) if (over(a, b)) faults.push(`${name} lie on each other`);
  // Only a panel that says it is too short for its parts may have some of them out of sight, to scroll to.
  if (!m.tight && m.scenes && (m.scenes.b > m.stage.b + 1 || over(m.scenes, m.dock))) faults.push('the scenes run out of the panel');
  return faults;
}

/** What is wrong with the scenes of the Set up panel (B154): a label or a mark under a card's menu, or the words of Save as scene cut off. */
export const setupSceneFaults = (js, { menus = true } = {}) => js(`(() => {
  const faults = [];
  const over = (a, b) => a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom;
  const wraps = [...document.querySelectorAll('.st-scene-wrap')];
  if (${menus} && !wraps.length) faults.push('no scenes with a menu');
  for (const wrap of wraps) {
    const more = wrap.querySelector('.st-scene-more').getBoundingClientRect();
    for (const n of wrap.querySelectorAll('.st-tag, .st-lost-mark')) if (over(more, n.getBoundingClientRect())) faults.push('the menu covers ' + (n.textContent || 'the mark'));
  }
  const save = document.querySelector('.st-scene-save');
  const words = document.createRange();
  if (!save) faults.push('no Save as scene');
  else {
    words.selectNodeContents(save);
    const w = words.getBoundingClientRect();
    const b = save.getBoundingClientRect();
    if (w.left < b.left || w.right > b.right || w.top < b.top || w.bottom > b.bottom || save.scrollWidth > save.clientWidth || save.scrollHeight > save.clientHeight) faults.push('Save as scene is cut off');
    // The row scrolls when the scenes are many: the card stands beside it, cut by nothing and lying on no scene (S70).
    const row = save.closest('.st-scenes-beside').getBoundingClientRect();
    const strip = document.querySelector('.st-scenes-beside > .st-scenes').getBoundingClientRect();
    if (over(b, strip)) faults.push('Save as scene lies on the row of scenes: ' + Math.round(b.left) + ' to ' + Math.round(b.right) + ', the row ' + Math.round(strip.left) + ' to ' + Math.round(strip.right));
    if (b.left < row.left - 1 || b.right > row.right + 1 || b.left < 0 || b.right > innerWidth + 1) faults.push('Save as scene runs out of its row: ' + Math.round(b.left) + ' to ' + Math.round(b.right) + ' in ' + Math.round(row.left) + ' to ' + Math.round(row.right));
    for (const x of [w.left + 2, w.right - 2]) if (!save.contains(document.elementFromPoint(x, (w.top + w.bottom) / 2))) faults.push('something lies on Save as scene');
  }
  return { faults, window: [innerWidth, innerHeight], tags: [...document.querySelectorAll('.st-scene-wrap .st-tag')].map((n) => n.textContent) };
})()`);

/**
 * Measure a studio window at the two sizes people have and the smallest one.
 * @param {{ win: import('electron').BrowserWindow, js: (code: string) => Promise<any>, wait: (ms: number) => Promise<void>, setNext?: (on: boolean) => Promise<any> }} p
 * @returns {Promise<{ lines: string[], faults: string[] }>}
 */
export async function measureStudioRoom({ win, js, wait, setNext = null }) {
  const was = win.getSize();
  const dirWas = await js(`document.documentElement.dir || ''`);
  // The size a person sees, what the window draws in, which a frameless window's own size is not quite.
  // A size the window did not take is a fault: a measurement of the wrong window says nothing.
  const inside = () => js('[innerWidth, innerHeight]');
  const settle = async (right) => {
    for (let n = 0; n < 20; n += 1) { if (right(await inside())) return ''; await wait(100); }
    return `the window stayed at ${(await inside()).join(' x ')} (${win.getSize().join(' x ')}${win.isMaximized() ? ', maximised' : ''}${win.isFullScreen() ? ', full screen' : ''})`;
  };
  const drawn = async (w, h) => {
    // What the frame takes is not the same before and after the first change of size, so it is put right and asked again.
    let stayed = '';
    for (let turn = 0; turn < 3; turn += 1) {
      const [ow, oh] = win.getSize();
      const [iw, ih] = await inside();
      win.setSize(w + ow - iw, h + oh - ih);
      stayed = await settle(([a, b]) => a === w && b === h);
      if (!stayed) return '';
    }
    return stayed;
  };
  const smallest = async () => {
    const [w, h] = win.getMinimumSize();
    win.setSize(w, h);
    return settle(([a, b]) => Math.abs(a - w) <= 20 && Math.abs(b - h) <= 20);
  };
  const lines = [];
  const faults = [];
  try {
    for (const next of setNext ? [false, true] : [false]) {
      if (setNext) await setNext(next);
      for (const dir of ['ltr', 'rtl']) {
        await js(`document.documentElement.dir = '${dir}', 1`);
        for (const [name, put] of [['1056 x 648', () => drawn(1056, 648)], ['1366 x 728', () => drawn(1366, 728)], ['1440 x 900', () => drawn(1440, 900)], ['the smallest', smallest]]) {
          const stayed = await put();
          await wait(450);
          const m = await js(MEASURE);
          const wrong = stayed ? [stayed] : roomFaults(m);
          const said = `${name}${next ? ', Next' : ''}, ${dir}`;
          lines.push(`${said}: window ${m.window.join(' x ')}, picture ${m.picture?.w} x ${m.picture?.h}${m.next ? `, next ${m.next.w} x ${m.next.h}` : ''}, scenes ${m.level} ${m.scenes?.h} of ${m.under?.h} in ${m.stage?.h}, strip ${m.strip?.w} x ${m.strip?.h}${m.tight ? ' (scrolls)' : ''}`);
          if (wrong.length) faults.push(`${said}: ${wrong.join('; ')}`);
        }
      }
    }
  } finally {
    await js(`document.documentElement.dir = ${JSON.stringify(dirWas)}, 1`).catch(() => {});
    win.setSize(...was);
    if (setNext) await setNext(false).catch(() => {});
  }
  return { lines, faults };
}
