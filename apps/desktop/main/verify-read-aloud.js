// Read Aloud in Documents and Presentations, pressed in the window. Its bar
// is a strip over the page or the slide, as wide as that column and one row
// high, and the page keeps its width: it once stood as a column beside the
// page, half the window wide. In Documents the sentence being read is shown
// on the page, and Forward a Sentence moves what is shown to the next one.
// That sentence is the selection, so a key pressed while listening would
// put itself in the sentence's place: the words stay as they are, Space
// pauses and reads on, and Escape stops. A click in the page makes the caret
// the person's own: what they type next stops the reading and goes there.
// A Windows voice reads the document's sentences as one utterance and the
// bar follows it by itself; a PDF begins with its first page and reads the
// rest from the file behind it (B181).
// Run alone with RUTBA_VERIFY_ONLY=read-aloud. With an added voice that this
// computer makes slowly, the bar says so and has the system's voice one press
// away: RUTBA_VERIFY_ONLY=read-aloud-voice, with RUTBA_GATE_PACKS set.
//
// No sound comes out of the speakers. The system's voice is spoken at volume
// 0 (a muted page would speak nothing and say nothing of where it is), and
// the window is muted while an added voice may play.

import fs from 'node:fs';
import path from 'node:path';
import { buildDocx } from '@rutba/ooxml/build';
import { buildPptx } from '@rutba/presentation';
import pdfWriter from '@rutba/pdf';
import { GATE_VOICE, GATE_PACKS_ENV } from './gate-packs.js';
import { labelKeyed } from './verify-keys.js';

const SENTENCES = ['The first sentence is read here.', 'A second one follows it.', 'The next paragraph holds the third.'];

function kit({ wait }, dir) {
  const root = path.join(dir, 'read-aloud');
  fs.mkdirSync(root, { recursive: true });

  const tools = (wc) => {
    const js = (code) => wc.executeJavaScript(code);
    const tab = (label) => js(`((list) => list.find((t) => ${labelKeyed(label)}(t)) || list.find((t) => t.textContent.trim() === ${JSON.stringify(label)}))([...document.querySelectorAll('.rw-tab')])?.click(), 1`);
    const ribbon = (label) => js(`(() => { const b = ((list) => list.find((n) => ${labelKeyed(label)}(n)) || list.find((n) => n.textContent.trim() === ${JSON.stringify(label)}))([...document.querySelectorAll('.rw-ribbon .rw-btn')]); if (!b) return 'no button'; b.click(); return 'clicked'; })()`);
    // The bar's own buttons, by the tooltip's key or its English words.
    const inBar = (label) => js(`(() => { const b = ((list) => list.find((n) => ${labelKeyed(label, { tip: true })}(n)) || list.find((n) => (n.title || n.dataset.tip || n.getAttribute('aria-label') || '') === ${JSON.stringify(label)}))([...document.querySelectorAll('.read-aloud-bar button')]); if (!b) return 'no button'; b.click(); return 'clicked'; })()`);
    const box = (sel) => js(`(() => { const r = document.querySelector(${JSON.stringify(sel)})?.getBoundingClientRect(); return r ? { x: Math.round(r.left), y: Math.round(r.top), w: Math.round(r.width), h: Math.round(r.height) } : null; })()`);
    const capture = async (name) => {
      if (!process.env.RUTBA_VERIFY_CAPTURE) return;
      wc.invalidate();
      await wait(500);
      fs.writeFileSync(path.join(process.env.RUTBA_VERIFY_CAPTURE, name), (await wc.capturePage()).toPNG());
    };
    // From here on what this window hands the system's voice is said without a sound, and written down as it goes.
    // An added voice's sound goes to the speakers through a gain of nothing, so it plays its length and is not heard.
    // Muting the page instead would not do: a muted page's system voice ends at once, and the reading with it.
    const quiet = () => js(`(() => {
      if (window.__said) return true;
      window.__said = [];
      const speak = SpeechSynthesis.prototype.speak;
      SpeechSynthesis.prototype.speak = function (u) {
        u.volume = 0;
        const row = { text: u.text, where: document.querySelector('.read-aloud-where')?.textContent || '', marks: [] };
        window.__said.push(row);
        for (const kind of ['start', 'boundary', 'end']) u.addEventListener(kind, (e) => row.marks.push([kind, Math.round(performance.now()), e.charIndex]));
        return speak.call(this, u);
      };
      const connect = AudioNode.prototype.connect;
      window.__hushed = 0;
      AudioNode.prototype.connect = function (to, ...rest) {
        if (!(to instanceof AudioDestinationNode)) return connect.call(this, to, ...rest);
        const none = this.context.createGain();
        none.gain.value = 0;
        connect.call(none, to);
        connect.call(this, none);
        window.__hushed += 1;
        return to;
      };
      return true;
    })()`);
    const said = () => js('window.__said || []');
    return { js, tab, ribbon, inBar, box, capture, quiet, said };
  };
  // A strip: over its column from edge to edge, one row high, and the column under it as wide as before.
  const strip = (bar, column, before) => Boolean(bar && column && before) && bar.h <= 48 && Math.abs(bar.w - column.w) <= 2 && Math.abs(column.w - before.w) <= 2 && bar.y <= column.y;
  return { root, tools, strip };
}

/**
 * @param {object} h the harness: open, check, until, wait, press, errorsIn
 * @param {{ dir: string }} args where the files are made (a folder of this block's own is made in it)
 */
export async function verifyReadAloudDocuments({ open, check, until, wait, press, errorsIn }, { dir }) {
  const { root, tools, strip } = kit({ wait }, dir);
  try {
    const file = path.join(root, 'read.docx');
    fs.writeFileSync(file, buildDocx({ styles: true, paragraphs: [{ text: `${SENTENCES[0]} ${SENTENCES[1]}` }, { text: SENTENCES[2] }] }));
    const win = await open('word', file);
    const { js, tab, ribbon, inBar, box, capture, quiet, said } = tools(win.webContents);
    await quiet();
    await until(() => js(`Boolean(document.querySelector('.wd-page [data-block="1"]'))`), 'the paragraphs', 8000);
    const before = await box('.wd-scroll');
    await tab('Review');
    const pressed = await until(async () => (await ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button', 5000).then(() => true).catch(() => false);
    await until(() => js(`Boolean(document.querySelector('.read-aloud-bar'))`), 'the bar', 5000).catch(() => {});
    await inBar('Pause');
    await wait(300);
    const bar = await box('.read-aloud-bar');
    const column = await box('.wd-scroll');
    await capture('read-aloud-01-documents.png');
    check('read-aloud: in Documents the bar is a strip over the page, and the page keeps its width', pressed && strip(bar, column, before),
      JSON.stringify({ pressed, bar, column, before }));

    // What the page shows as being read: the words selected on it, drawn where they stand.
    const shown = () => js(`(() => {
      const sel = window.getSelection();
      const text = sel && sel.rangeCount ? sel.toString() : '';
      const r = sel && sel.rangeCount ? sel.getRangeAt(0).getBoundingClientRect() : null;
      const where = document.querySelector('.read-aloud-where')?.textContent || '';
      const marked = [...document.querySelectorAll('.wd-reading')].map((n) => n.textContent).join('');
      return { text, drawn: Boolean(r && r.width > 0 && r.height > 0), inPage: Boolean(sel && sel.anchorNode && document.querySelector('.wd-page')?.contains(sel.anchorNode)), where, marked };
    })()`);
    const at = (s) => Number((/\d+/.exec(s.where) || [0])[0]);
    const reads = (s) => s.drawn && s.inPage && at(s) >= 1 && s.text.trim() === SENTENCES[at(s) - 1];
    await until(async () => reads(await shown()), 'the first sentence shown', 5000).catch(() => {});
    const first = await shown();
    await inBar('Forward a sentence');
    await inBar('Pause');
    // The bar counts on at once and the page shows the sentence a moment after: the wait is for the page.
    await until(async () => { const s = await shown(); return at(s) !== at(first) && reads(s); }, 'the next sentence shown', 5000).catch(() => {});
    const second = await shown();
    await capture('read-aloud-02-sentence.png');
    check('read-aloud: Documents shows the sentence being read on the page, and Forward a Sentence shows the next', reads(first) && reads(second) && at(second) === at(first) + 1,
      JSON.stringify({ first, second }));
    // A key pressed while listening. The page has the keyboard and the sentence is selected on it,
    // which is told first: keys sent to a page that held neither would prove nothing.
    const words = () => js(`[...document.querySelectorAll('.wd-page [data-block]')].map((b) => b.textContent).join('\\n')`);
    const reading = () => js(`Boolean(((list) => list.find((n) => ${labelKeyed('Pause', { tip: true })}(n)) || list.find((n) => (n.title || n.dataset.tip || n.getAttribute('aria-label') || '') === 'Pause'))([...document.querySelectorAll('.read-aloud-bar button')]))`);
    await js(`document.querySelector('.wd-page')?.focus(), 1`);
    const held = await shown();
    const keyboard = await js(`document.activeElement === document.querySelector('.wd-page')`);
    const wordsBefore = await words();
    await press(win.webContents, 'x', { char: true });
    await press(win.webContents, 'Backspace');
    // Space reads on, and is seen to: by then the two keys before it have been taken too.
    await press(win.webContents, ' ', { char: true });
    const readOn = await until(() => reading(), 'Space to read on', 4000).then(() => true).catch(() => false);
    await press(win.webContents, ' ', { char: true });
    const paused = await until(async () => !(await reading()), 'Space to pause', 4000).then(() => true).catch(() => false);
    await wait(400);
    const wordsAfter = await words();
    await capture('read-aloud-02b-key.png');
    check('read-aloud: a key pressed while Documents reads leaves the words as they are, and Space pauses and reads on',
      keyboard && reads(held) && wordsBefore.includes(SENTENCES[1]) && wordsAfter === wordsBefore && readOn && paused,
      JSON.stringify({ keyboard, held, readOn, paused, wordsBefore, wordsAfter }));
    await inBar('Stop reading');
    const gone = await until(() => js(`!document.querySelector('.read-aloud-bar')`), 'the bar to close', 4000).then(() => true).catch(() => false);
    const after = await box('.wd-scroll');
    check('read-aloud: Stop Reading takes the bar away and the page is as it was', gone && Boolean(after) && Math.abs(after.w - before.w) <= 2 && Math.abs(after.h - before.h) <= 2, JSON.stringify({ gone, before, after }));
    // Escape, with the keyboard in the page, stops the reading as the bar's own button does. The
    // reading is paused first: one left to run would come to its end and take the bar away itself.
    await ribbon('Read Aloud');
    await until(() => js(`Boolean(document.querySelector('.read-aloud-bar'))`), 'the bar again', 5000).catch(() => {});
    await inBar('Pause');
    await until(async () => !(await reading()), 'the reading paused', 4000).catch(() => {});
    await wait(600);
    const again = await js(`Boolean(document.querySelector('.read-aloud-bar'))`) && !(await reading());
    await js(`document.querySelector('.wd-page')?.focus(), 1`);
    await press(win.webContents, 'Escape');
    const stopped = await until(() => js(`!document.querySelector('.read-aloud-bar')`), 'Escape to stop the reading', 4000).then(() => true).catch(() => false);
    check('read-aloud: Escape in the page stops the reading in Documents', again && stopped, JSON.stringify({ again, stopped }));
    // A click in the words, then a letter: the reading stops and the letter is typed where the click was.
    await ribbon('Read Aloud');
    await until(() => js(`Boolean(document.querySelector('.read-aloud-bar'))`), 'the bar a third time', 5000).catch(() => {});
    await inBar('Pause');
    await until(async () => !(await reading()), 'the reading paused again', 4000).catch(() => {});
    const spot = await js(`(() => { const r = document.querySelector('.wd-page [data-block="1"]')?.getBoundingClientRect(); return r ? { x: Math.round(r.left + 40), y: Math.round(r.top + r.height / 2) } : null; })()`);
    const third = () => js(`document.querySelector('.wd-page [data-block="1"]')?.textContent || ''`);
    const thirdBefore = await third();
    if (spot) {
      win.webContents.sendInputEvent({ type: 'mouseDown', x: spot.x, y: spot.y, button: 'left', clickCount: 1 });
      win.webContents.sendInputEvent({ type: 'mouseUp', x: spot.x, y: spot.y, button: 'left', clickCount: 1 });
      await wait(300);
      await press(win.webContents, 'q', { char: true });
    }
    const typed = await until(async () => { const s = await third(); return s.length === thirdBefore.length + 1 && s.includes('q'); }, 'the letter typed at the click', 5000).then(() => true).catch(() => false);
    const closed = await until(() => js(`!document.querySelector('.read-aloud-bar')`), 'the reading to stop for the edit', 4000).then(() => true).catch(() => false);
    const first2 = await js(`document.querySelector('.wd-page [data-block="0"]')?.textContent || ''`);
    check('read-aloud: a click in the page and a letter typed stop the reading in Documents, and the letter goes where the click was',
      Boolean(spot) && thirdBefore === SENTENCES[2] && typed && closed && first2 === `${SENTENCES[0]} ${SENTENCES[1]}`,
      JSON.stringify({ spot, thirdBefore, thirdAfter: await third(), typed, closed, first2 }));
    // Left to itself, a Windows voice has every sentence in one utterance, so there is no long quiet between two,
    // and the bar follows it from the first to the last by the words it says it has come to (B181).
    if (process.platform === 'win32') {
      const second2 = 'It is read to the end by itself.';
      const whole = path.join(root, 'whole.docx');
      fs.writeFileSync(whole, buildDocx({ styles: true, paragraphs: [{ text: `${SENTENCES[0]} ${second2}` }, { text: '---' }, { text: SENTENCES[2] }] }));
      const win2 = await open('word', whole);
      const w = tools(win2.webContents);
      await w.quiet();
      await until(() => w.js(`Boolean(document.querySelector('.wd-page [data-block="2"]'))`), 'the paragraphs to read whole', 8000);
      await w.js(`(() => { window.__where = []; setInterval(() => { const s = document.querySelector('.read-aloud-where')?.textContent || ''; if (s && window.__where[window.__where.length - 1] !== s) window.__where.push(s); }, 40); return 1; })()`);
      await w.tab('Review');
      await until(async () => (await w.ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button to read whole', 5000).catch(() => {});
      const started = await until(async () => (await w.said()).some((u) => u.marks.some(([kind]) => kind === 'boundary')), 'the voice to begin', 20000).then(() => true).catch(() => false);
      const ended = await until(() => w.js(`!document.querySelector('.read-aloud-bar')`), 'the reading to come to its end', 40000).then(() => true).catch(() => false);
      const spoke = await w.said();
      const where = await w.js('window.__where');
      const numbers = where.map((s) => Number((/\d+/.exec(s) || [0])[0]));
      check('read-aloud: a Windows voice reads the sentences of Documents as one utterance, a line of marks left out, and the bar follows it to the end',
        started && ended && spoke.length === 1 && [SENTENCES[0], second2, SENTENCES[2]].every((s) => spoke[0].text.includes(s)) && !spoke[0].text.includes('---') && numbers.join() === '1,2,3',
        JSON.stringify({ started, ended, where, spoke }));
    }
    const errors = await errorsIn(win);
    check('read-aloud: Documents reported nothing', !errors.length, errors.join(' | '));
  } catch (err) {
    check('read-aloud: the Documents checks ran', false, err?.stack || String(err));
  }
}

/**
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the files are made
 */
export async function verifyReadAloudPresentations({ open, check, until, wait, errorsIn }, { dir }) {
  const { root, tools, strip } = kit({ wait }, dir);
  try {
    const file = path.join(root, 'read.pptx');
    fs.writeFileSync(file, buildPptx({ title: 'Read', slides: [{ layout: 'title', title: SENTENCES[0] }, { layout: 'title', title: SENTENCES[1] }] }));
    const win = await open('slides', file);
    const { js, tab, ribbon, box, capture, quiet } = tools(win.webContents);
    await quiet();
    await until(() => js(`document.querySelectorAll('.sl-thumb').length >= 2`), 'the slides', 8000);
    const before = await box('.sl-stage');
    await tab('Review');
    const pressed = await until(async () => (await ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button', 5000).then(() => true).catch(() => false);
    // The button opens a short menu: this slide, its notes, or both.
    const chose = await until(() => js(`(() => { const m = ((list) => list.find((n) => ${labelKeyed('This slide')}(n)) || list.find((n) => n.textContent.trim() === 'This slide'))([...document.querySelectorAll('.rw-menu button')]); if (!m) return false; m.click(); return true; })()`), 'This slide', 4000).then(() => true).catch(() => false);
    await until(() => js(`Boolean(document.querySelector('.read-aloud-bar'))`), 'the bar', 5000).catch(() => {});
    await wait(300);
    const bar = await box('.read-aloud-bar');
    const column = await box('.sl-stage');
    await capture('read-aloud-03-presentations.png');
    check('read-aloud: in Presentations the bar is a strip over the slide, and the slide keeps its width', pressed && chose && strip(bar, column, before),
      JSON.stringify({ pressed, chose, bar, column, before }));
    const errors = await errorsIn(win);
    check('read-aloud: Presentations reported nothing', !errors.length, errors.join(' | '));
  } catch (err) {
    check('read-aloud: the Presentations checks ran', false, err?.stack || String(err));
  }
}

/**
 * A PDF is read from its first page while the pages after it are still being read from the file (B181).
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the file is made
 */
export async function verifyReadAloudPdf({ open, check, until, wait, errorsIn }, { dir }) {
  const { root, tools } = kit({ wait }, dir);
  const PAGES = 40;
  try {
    const file = path.join(root, 'read.pdf');
    const doc = new pdfWriter.PdfDocument({ title: 'Read', created: '2026-12-24T09:00:00Z' });
    for (let n = 1; n <= PAGES; n++) doc.addPage(null).text(`Words on page ${n}.`, 72, 110, { font: 'Helvetica', size: 14 });
    fs.writeFileSync(file, doc.toBuffer());
    const win = await open('pdf', file);
    const { js, ribbon, quiet, said, inBar, capture } = tools(win.webContents);
    await quiet();
    await until(() => js(`document.querySelectorAll('.pdf-page canvas[data-drawn]').length > 0`), 'the first page drawn', 20000);
    const pressed = await until(async () => (await ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button of a PDF', 5000).then(() => true).catch(() => false);
    const began = await until(async () => (await said()).length > 0, 'the voice to be given the first page', 10000).then(() => true).catch(() => false);
    const first = (await said())[0] || null;
    await inBar('Pause');
    const where = () => js(`document.querySelector('.read-aloud-where')?.textContent || ''`);
    const count = (s) => Number((/(\d+)\D*$/.exec(s) || [0, 0])[1]);
    const all = await until(async () => count(await where()) === PAGES, 'the words of every page', 20000).then(() => true).catch(() => false);
    await capture('read-aloud-04-pdf.png');
    check('read-aloud: a PDF is read from its first page before the pages after it are read from the file, and they follow',
      pressed && began && first.text.includes('page 1.') && !first.text.includes(`page ${PAGES}.`) && count(first.where) < PAGES && all,
      JSON.stringify({ pressed, began, first, where: await where() }));
    await inBar('Stop reading');
    const errors = await errorsIn(win);
    check('read-aloud: the PDF app reported nothing', !errors.length, errors.join(' | '));
  } catch (err) {
    check('read-aloud: the PDF checks ran', false, err?.stack || String(err));
  }
}

/**
 * An added voice that this computer makes slower than it plays: the bar says so while the first sound is waited
 * for, and has the system's voice one press away; the voice changes on that press and not before (B181).
 * @param {object} h the harness: open, check, until, wait, errorsIn
 * @param {{ dir: string }} args where the file is made
 */
export async function verifyReadAloudVoice({ open, check, until, wait, errorsIn }, { dir }) {
  const { root, tools } = kit({ wait }, dir);
  let js = null;
  const keys = ['readAloud.work', 'readAloud.voices'];
  let kept = null;
  try {
    if (!process.env[GATE_PACKS_ENV]) { check(`read-aloud: ${GATE_PACKS_ENV} names the folder of signed packs`, false, 'not set'); return; }
    const file = path.join(root, 'slow.docx');
    fs.writeFileSync(file, buildDocx({ styles: true, paragraphs: Array.from({ length: 12 }, (_, i) => ({ text: `Paragraph ${i + 1} has one sentence of some length in it. Then it has another, which is as long.` })) }));
    const before = await open('home');
    const settings = (code) => before.webContents.executeJavaScript(code);
    kept = await settings(`Promise.all(${JSON.stringify(keys)}.map((key) => window.rutbaOffice.store.get({ key, fallback: null })))`);
    // As if this voice had been measured here before: four seconds of work for each second of sound.
    await settings(`window.rutbaOffice.store.set({ key: 'readAloud.work', value: { [${JSON.stringify(GATE_VOICE)}]: 4 } })`);
    js = settings;
    const win = await open('word', file);
    // Muted until the window's own silence is in place.
    win.webContents.setAudioMuted(true);
    const w = tools(win.webContents);
    if ((await w.quiet()) !== true) throw new Error('the window could not be made silent');
    win.webContents.setAudioMuted(false);
    await until(() => w.js(`Boolean(document.querySelector('.wd-page [data-block="3"]'))`), 'the paragraphs for the slow voice', 8000);
    await w.tab('Review');
    await until(async () => (await w.ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button for the slow voice', 5000).catch(() => {});
    const option = `added:${GATE_VOICE}`;
    const PICK = `[...document.querySelectorAll('.read-aloud-bar select')].find((s) => [...s.options].some((o) => o.value === ${JSON.stringify(option)}))`;
    const offered = await until(() => w.js(`Boolean(${PICK})`), 'the added voice in the bar', 30000).then(() => true).catch(() => false);
    if (offered) await w.js(`(() => { const s = ${PICK}; Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(s, ${JSON.stringify(option)}); s.dispatchEvent(new Event('change', { bubbles: true })); return 1; })()`);
    const look = () => w.js(`({ slow: document.querySelector('.read-aloud-slow')?.textContent || null, button: document.querySelector('.read-aloud-use-system')?.textContent.trim() || null, voice: (${PICK})?.value ?? null, said: window.__said.length, hushed: window.__hushed, bar: document.querySelector('.read-aloud-bar')?.textContent.slice(-160) ?? null })`);
    const told = await until(async () => { const l = await look(); return Boolean(l.slow && l.button); }, 'the bar to say the voice is slow here', 8000).then(() => true).catch(() => false);
    const slow = await look();
    await wait(1500);
    const later = await look();
    await w.capture('read-aloud-05-slow.png');
    check('read-aloud: with an added voice this computer makes slowly, the bar says so and offers the system voice, and the voice stays the one chosen',
      offered && told && slow.voice === option && later.voice === option && later.said === slow.said, JSON.stringify({ offered, told, slow, later }));
    await w.js(`document.querySelector('.read-aloud-use-system')?.click(), 1`);
    const changed = await until(async () => { const l = await look(); return l.voice === '' && !l.slow && !l.button && l.said > later.said; }, 'the system voice to read on', 8000).then(() => true).catch(() => false);
    check('read-aloud: one press changes to the system voice, which reads on, and the bar says no more of it', changed, JSON.stringify(await look()));
    await w.inBar('Stop reading');
    // Without Microsoft's Visual C++ runtime (B270; the run is told Windows' libraries are in an empty folder), the bar
    // says so, with one button, while the system's voice reads; the runtime there again, the window coming to the
    // front is enough. The button is not pressed: it opens the person's own browser.
    const none = path.join(root, 'no-libraries');
    fs.mkdirSync(none, { recursive: true });
    const NOTE = `(() => { const n = document.querySelectorAll('.read-aloud-bar .runtime-note'); return { notes: n.length, buttons: n[0]?.querySelectorAll('button').length || 0, wide: n[0] ? n[0].scrollWidth > n[0].clientWidth + 1 : false, offered: Boolean(${PICK}), said: window.__said.length }; })()`;
    const saidBefore = (await w.js(NOTE)).said;
    let missing = null;
    process.env.RUTBA_CHECK_LIBRARIES = none;
    try {
      await until(async () => (await w.ribbon('Read Aloud')) === 'clicked', 'the Read Aloud button without the runtime', 5000).catch(() => {});
      await until(async () => { const n = await w.js(NOTE); return n.notes && n.said > saidBefore; }, 'the note in the bar', 15000).catch(() => {});
      missing = await w.js(NOTE);
      await w.capture('read-aloud-06-runtime.png');
    } finally {
      delete process.env.RUTBA_CHECK_LIBRARIES;
    }
    check('read-aloud: without the Visual C++ runtime the bar says so once, with one button, offers no added voice, and the system voice reads',
      missing?.notes === 1 && missing.buttons === 1 && !missing.wide && !missing.offered && missing.said > saidBefore, JSON.stringify(missing));
    await w.js(`window.dispatchEvent(new Event('focus')), 1`);
    const mended = await until(async () => { const n = await w.js(NOTE); return n.notes === 0 && n.offered; }, 'the note to go', 15000).then(() => true).catch(() => false);
    check('read-aloud: with the runtime there the note goes and the added voice is offered, with no restart', mended, JSON.stringify(await w.js(NOTE)));
    await w.inBar('Stop reading');
    const errors = [...(await errorsIn(win)), ...(await errorsIn(before))];
    check('read-aloud: nothing went wrong with the slow voice', !errors.length, errors.join(' | '));
  } catch (err) {
    check('read-aloud: the checks with an added voice ran', false, err?.stack || String(err));
  } finally {
    if (js && kept) for (const [i, key] of keys.entries()) await js(`window.rutbaOffice.store.set({ key: ${JSON.stringify(key)}, value: ${JSON.stringify(kept[i] ?? {})} })`).catch(() => {});
  }
}
