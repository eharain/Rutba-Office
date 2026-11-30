// What a click hit, said in a few words (S31): "the Save button", "cell L1",
// "the Find box". While a screen is recorded the shell asks the window that
// was pressed in (globalThis.__rutbaDescribeHit), and the recording's log
// says what each click hit, so a dry run is checked as text.
//
// Only the name of what was pressed is said: a control's label, a menu
// item's, a tab's, a cell's address. Never what is in a box or a cell, nor
// a document's words: a click on a page's text is said as a click, no more.
//
// An app with a part of its own that the page cannot name (Sheets' cells,
// drawn on one layer) adds a describer that is asked first.

import { t } from '@rutba/office-ui/messages';

const describers = new Set();

/** Ask `fn(element, x, y)` first; it answers words or null. Answers the way to take it away. */
export function addHitDescriber(fn) {
  describers.add(fn);
  return () => describers.delete(fn);
}

/** How far up from what was pressed a named control is looked for. */
const REACH = 6;

/** The longest name said; a longer one is cut. */
const LONGEST = 60;

const ROLE_OF_TAG = { BUTTON: 'button', A: 'link', SELECT: 'combobox', TEXTAREA: 'textbox', SUMMARY: 'button' };
const INPUT_ROLES = { checkbox: 'checkbox', radio: 'radio', range: 'slider', button: 'button', submit: 'button', reset: 'button', color: 'button', file: 'button' };

/** The kinds of control said, by their role. */
const KINDS = new Set(['button', 'link', 'menuitem', 'menuitemcheckbox', 'menuitemradio', 'tab', 'option', 'checkbox', 'radio', 'switch', 'combobox', 'textbox', 'searchbox', 'slider', 'spinbutton', 'treeitem']);

function roleOf(el) {
  const role = String(el.getAttribute?.('role') || '').trim().split(/\s+/)[0];
  if (role) return role;
  if (el.tagName === 'INPUT') return INPUT_ROLES[String(el.getAttribute?.('type') || 'text').toLowerCase()] || 'textbox';
  return ROLE_OF_TAG[el.tagName] || null;
}

const tidy = (s) => {
  const words = String(s || '').replace(/\s+/g, ' ').trim();
  return words.length > LONGEST ? `${words.slice(0, LONGEST - 1).trim()}…` : words;
};

/** A control's name: its label, its title or tip, and for a button, link, tab or item the words on it. Never what is typed in a box. */
function nameOf(el, role, doc) {
  const aria = el.getAttribute?.('aria-label');
  if (aria && aria.trim()) return tidy(aria);
  const by = el.getAttribute?.('aria-labelledby');
  if (by && doc?.getElementById) {
    const words = by.split(/\s+/).map((id) => doc.getElementById(id)?.textContent || '').join(' ');
    if (words.trim()) return tidy(words);
  }
  const tip = el.getAttribute?.('title') || el.getAttribute?.('data-tip');
  if (tip && tip.trim()) return tidy(tip);
  const typedIn = role === 'textbox' || role === 'searchbox' || role === 'combobox' || role === 'spinbutton' || role === 'slider';
  if (typedIn) {
    const label = el.labels?.[0]?.textContent;
    if (label && label.trim()) return tidy(label);
    const hint = el.getAttribute?.('placeholder');
    return hint && hint.trim() ? tidy(hint) : '';
  }
  return tidy(el.textContent);
}

/** The words for a control of a kind, by its name. */
function said(role, name) {
  switch (role) {
    case 'button': return name ? t('hit-describe.the-name-button', { name }) : t('hit-describe.a-button');
    case 'link': return name ? t('hit-describe.the-name-link', { name }) : t('hit-describe.a-link');
    case 'menuitem':
    case 'menuitemcheckbox':
    case 'menuitemradio': return name ? t('hit-describe.name-menu', { name }) : t('hit-describe.a-menu-item');
    case 'tab': return name ? t('hit-describe.the-name-tab', { name }) : t('hit-describe.a-tab');
    case 'checkbox':
    case 'switch': return name ? t('hit-describe.name-tick-box', { name }) : t('hit-describe.a-tick-box');
    case 'radio':
    case 'option': return name ? t('hit-describe.the-choice-name', { name }) : t('hit-describe.a-choice');
    case 'combobox': return name ? t('hit-describe.the-name-list', { name }) : t('hit-describe.a-list');
    case 'slider': return name ? t('hit-describe.the-name-slider', { name }) : t('hit-describe.a-slider');
    default: return name ? t('hit-describe.the-name-box', { name }) : t('hit-describe.a-box');
  }
}

/**
 * What a press on `el` hit, in words, or null when it is nothing named (a
 * page's text, a blank part of the window). The app's own describers are
 * asked first.
 */
export function describeElement(el, x = 0, y = 0, doc = globalThis.document) {
  if (!el) return null;
  for (const fn of describers) {
    try {
      const words = fn(el, x, y);
      if (typeof words === 'string' && words.trim()) return tidy(words);
    } catch { /* a describer that fails says nothing */ }
  }
  let at = el;
  for (let i = 0; at && i < REACH; i++, at = at.parentElement) {
    const role = roleOf(at);
    if (role && KINDS.has(role)) return said(role, nameOf(at, role, doc));
  }
  return null;
}

/** What is at (x, y) of this page, in words, or null. */
export function describeHit(x, y, doc = globalThis.document) {
  if (!doc?.elementFromPoint) return null;
  return describeElement(doc.elementFromPoint(Number(x) || 0, Number(y) || 0), x, y, doc);
}

/** Let the shell ask this window what a press hit while the screen is recorded. */
export function installHitDescriber(win = globalThis) {
  win.__rutbaDescribeHit = (x, y) => describeHit(x, y, win.document);
}
