// The registry's words in the window's language.
//
// The app names, their taglines, the kinds of file and the New templates
// live in @rutba/office-formats/registry, which the main process and the
// installer read too — Windows is told the file types in English — so they
// stay English there. They are marked for the catalogue here, each written
// out as msg() needs it, and the window's own copy of the registry is put
// into its language once, as language.js settles it, before any app reads it.
//
// App names are the exception (D-2026-11-14-21): an app is branded by its
// English name in every language, so a localized name never stands alone.
// The registry's name and short name stay English here; a pack's own word
// for an app is kept beside them as `local`, for a sentence that needs one.
// A short label (a button, a tab, a title) shows the English name alone:
// brandName() turns a pack's word for an app back into its English name, for
// the shared places that draw one (the title bar, the tray).

import { APPS, WRITABLE, NEW_DOCUMENTS } from '@rutba/office-formats/registry';
import { msg, t } from '@rutba/office-ui';

/** Every word of the registry a window shows, marked for the catalogue. */
export const REGISTRY_WORDS = [
  msg('registry.rutba-mail'), msg('common.mail'), msg('registry.every-account-every'),
  msg('registry.rutba-documents'), msg('common.documents'), msg('common.document'), msg('registry.documents-open-same'),
  msg('registry.rutba-worksheets'), msg('common.worksheets'), msg('common.workbook-2'), msg('registry.real-formulas-real'),
  msg('common.rutba-presentations'), msg('common.presentations'), msg('common.presentation-2'), msg('registry.slides-survive-round'),
  msg('registry.rutba-pictures'), msg('common.pictures'), msg('registry.viewer-opens-before'),
  msg('registry.rutba-image'), msg('common.image'), msg('registry.crop-correct-annotate'),
  msg('registry.rutba-video'), msg('common.video'), msg('registry.trim-export-without'),
  msg('registry.rutba-recorder'), msg('common.recorder'), msg('registry.record-screen-camera'),
  msg('registry.rutba-talk'), msg('common.talk'), msg('registry.messages-calls-contacts'),
  msg('registry.rutba-data-files'), msg('common.data-files'), msg('common.databases'), msg('registry.tables-relationships'),
  msg('registry.rutba-calendar'), msg('common.calendar'), msg('registry.days-computer'),
  msg('registry.rutba-contacts'), msg('common.contacts'), msg('registry.everyone-write-one'),
  msg('common.word-document-docx'), msg('registry.open-document-text'), msg('registry.rich-text-rtf'), msg('common.pdf-document-pdf'), msg('registry.plain-text-txt'),
  msg('registry.markdown-md'), msg('registry.web-page-html'), msg('registry.worksheet-xlsx'), msg('registry.open-document'),
  msg('registry.comma-separated'), msg('registry.tab-separated-values'), msg('registry.presentation-pptx'),
  msg('registry.open-document-presentation'), msg('registry.png-image-png'), msg('registry.jpeg-image-jpg'), msg('registry.web-p-image'),
  msg('common.rutba-video-project'), msg('common.rutba-image-project'), msg('common.web-m-video'), msg('common.mp4-video-mp4'), msg('registry.email-message-eml'), msg('registry.mbox-archive-mbox'),
  msg('registry.calendar-ics'), msg('registry.v-card-vcf'),
  msg('common.pictures-and-pdfs'), msg('common.images'), msg('registry.video-and-audio'), msg('registry.mail-files'), msg('common.calendars'), msg('common.address-books'),
  msg('common.all-files'), msg('registry.all-supported-files'),
  msg('common.blank-document'), msg('common.letter'), msg('common.report'), msg('common.blank-worksheet'), msg('registry.budget'), msg('common.invoice'),
  msg('common.blank-presentation'), msg('common.pitch-deck'),
];

/** Each app's English name and short name, as the registry has them before any language. */
const BRAND = Object.fromEntries(Object.entries(APPS).map(([k, a]) => [k, { name: a.name, short: a.short }]));

/** A pack's own words for each app, by key: { short, name }, each '' when the pack has none. Filled as the registry is put into the window's language. */
const LOCAL = {};

const same = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();

/**
 * A pack's own word for an app, or '' when there is none: no pack, an
 * English one, or a pack that left the name as it is. With no pack the
 * translation system answers the key's name ("data files"), which is the
 * English name in other letters, not a local word.
 */
export function localAppWord(english) {
  const shown = t(english);
  return shown && !same(shown, english) ? shown : '';
}

/**
 * The English name of an app, for a short label that was given a pack's word
 * for it, or the key's name with no pack (a window titled with
 * t('common.worksheets')); any other text as it is. With `key`, only that
 * app's names are looked for, so a window's own title is the only text that
 * can change. D-2026-11-14-21: on a button, tab or other short label the
 * English name alone.
 */
export function brandName(text, key = null) {
  if (typeof text !== 'string' || !text) return text;
  // Read from what was settled once, never asked of the translation system here: this runs as windows draw.
  const apps = key ? (BRAND[key] ? [[key, BRAND[key]]] : []) : Object.entries(BRAND);
  for (const [k, b] of apps) {
    if (same(text, b.name) || (LOCAL[k]?.name && same(text, LOCAL[k].name))) return b.name;
    if (same(text, b.short) || (LOCAL[k]?.short && same(text, LOCAL[k].short))) return b.short;
  }
  return text;
}

/**
 * An app's name in a sentence: the English name, with the pack's own word
 * beside it in brackets only when asked (`withLocal`), where the sentence
 * needs one, and only when the pack has one.
 */
export function appInSentence(key, { withLocal = false } = {}) {
  const b = BRAND[key];
  if (!b) return '';
  const local = withLocal ? LOCAL[key]?.short || '' : '';
  return local ? `${b.short} (${local})` : b.short;
}

/** The window's copy of the registry, its words put into the window's language; app names stay English. */
export function registryInLanguage() {
  for (const [k, app] of Object.entries(APPS)) {
    const b = BRAND[k];
    app.name = b.name;
    app.short = b.short;
    LOCAL[k] = { short: localAppWord(b.short), name: localAppWord(b.name) };
    app.local = LOCAL[k].short;
    for (const key of ['noun', 'tagline']) if (app[key]) app[key] = t(app[key]);
  }
  for (const list of Object.values(WRITABLE)) for (const w of list) w.label = t(w.label);
  for (const d of NEW_DOCUMENTS) d.label = t(d.label);
}

/** A dialog's file filters, their names in the window's language. */
export const filtersInLanguage = (filters) => filters.map((f) => ({ ...f, name: t(f.name) }));
