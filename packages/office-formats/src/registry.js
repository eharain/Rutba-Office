// One list of what the suite opens, used by four things that otherwise drift:
// the Open dialog's filters, the installer's file associations, the launcher's
// "open with" menu, and the Save As type list.
//
// Keeping them in one table is the difference between a suite that claims to
// open .odt on its download page and one that actually offers it in the dialog.

import { KINDS } from './sniff.js';

/**
 * Where the product lives. One definition, because these appear in the About
 * dialog, the Help menu, the launcher's footer, the installer metadata and the
 * README, and a stale URL in any of them is a support request.
 */
export const SITE = {
  home: 'https://rutba.tech',
  // Opened from About, Help > Contact Us and the Feedback buttons, so every
  // installed copy depends on it: rutba.tech/contact must always answer, and so
  // must office.rutba.io/contact, which copies before 2.30 open. The office
  // site's `npm run check:facts` fails if that older page goes (management repo,
  // portal/apps/office).
  contact: 'https://rutba.tech/contact',
  // Where the version check asks for an announcement (main/announce.js).
  announcements: 'https://office.rutba.io',
  help: 'https://office.rutba.io/help',
  source: 'https://github.com/eharain/Rutba-Office',
  releases: 'https://github.com/eharain/Rutba-Office/releases',
  company: 'https://tech-style.co',
};

/** @typedef {'mail'|'word'|'sheets'|'slides'|'pdf'|'pictures'|'image'|'video'|'recorder'|'broadcast'|'talk'|'base'|'calendar'|'contacts'} AppKey */

export const APPS = {
  mail: {
    key: 'mail',
    name: 'Rutba Mail',
    short: 'Mail',
    tagline: 'Every account, every archive, one inbox',
    accent: '#3b7de0',
    icon: 'mail',
  },
  // The names are plurals, like Worksheets, Contacts and Pictures: the place
  // where everything of a kind lives. Mail and Calendar stay singular, each
  // the one place for all of its kind. This was Rutba Word, and Presentation,
  // until 1.29.0. The keys stay as they were — `word`, `slides` — because the
  // taskbar identities, the file associations and people's pins are keyed by
  // them, and a rename must not undo any of that.
  word: {
    key: 'word',
    name: 'Rutba Documents',
    short: 'Documents',
    noun: 'document',
    tagline: 'Documents that open the same everywhere',
    accent: '#2b5fd9',
    icon: 'word',
  },
  sheets: {
    key: 'sheets',
    name: 'Rutba Worksheets',
    short: 'Worksheets',
    noun: 'workbook',
    tagline: 'Real formulas, real recalculation',
    accent: '#0f9d58',
    icon: 'sheets',
  },
  slides: {
    key: 'slides',
    name: 'Rutba Presentations',
    short: 'Presentations',
    noun: 'presentation',
    tagline: 'Slides that survive the round trip',
    accent: '#d9534f',
    icon: 'slides',
  },
  // The suite's tenth app: reading a PDF and putting its pages in order
  // (renderer/apps/pdf, docs/PDF.md). It owns .pdf; Pictures still shows a
  // PDF met in a folder of pictures.
  pdf: {
    key: 'pdf',
    name: 'Rutba PDF',
    short: 'PDF',
    noun: 'PDF',
    tagline: 'Read, rotate, reorder, split and merge',
    accent: '#b3261e',
    icon: 'pdf',
  },
  pictures: {
    key: 'pictures',
    name: 'Rutba Pictures',
    short: 'Pictures',
    tagline: 'A viewer that opens before you blink',
    accent: '#7b5cd6',
    icon: 'pictures',
  },
  image: {
    key: 'image',
    name: 'Rutba Image',
    short: 'Image',
    tagline: 'Crop, correct, annotate, export',
    accent: '#e08b2b',
    icon: 'image',
  },
  video: {
    key: 'video',
    name: 'Rutba Video',
    short: 'Video',
    tagline: 'Trim and export without a render farm',
    accent: '#c2408f',
    icon: 'video',
  },
  // Recording: the screen, the camera and the voice made into one picture
  // (owner, 2026-10-19: "split the recording tool out"). It opens no kind of
  // file, so it claims none.
  recorder: {
    key: 'recorder',
    name: 'Rutba Recorder',
    short: 'Recorder',
    tagline: 'Record your screen, camera and voice as one video',
    accent: '#e03b4c',
    icon: 'record',
  },
  // Going live, the Recorder's studio with several cameras' shots switched
  // (D-2026-11-03-01: "my problem is recorder dose not say it clearly its
  // purpose from name it feels like a recording app").
  broadcast: {
    key: 'broadcast',
    name: 'Rutba Live Broadcast',
    short: 'Live Broadcast',
    tagline: 'Go live with your cameras, screen and sound',
    accent: '#ea580c',
    icon: 'broadcast',
  },
  calendar: {
    key: 'calendar',
    name: 'Rutba Calendar',
    short: 'Calendar',
    tagline: 'Your days, on this computer',
    accent: '#1a9f7a',
    icon: 'calendar',
  },
  contacts: {
    key: 'contacts',
    name: 'Rutba Contacts',
    short: 'Contacts',
    tagline: 'Everyone you write to, in one book',
    accent: '#5d6d7e',
    icon: 'contacts',
  },
  // Messages and calls with contacts who have both said yes (D-2026-10-20-11, -12).
  talk: {
    key: 'talk',
    name: 'Rutba Talk',
    short: 'Talk',
    tagline: 'Messages and calls with your contacts',
    accent: '#0891b2',
    icon: 'talk',
  },
  // Tables, relationships, queries, forms and reports in one SQLite file
  // (D-2026-10-20-17). Named Data Files by the owner, 2026-10-21 (D-2026-10-21-09).
  base: {
    key: 'base',
    name: 'Rutba Data Files',
    short: 'Data Files',
    tagline: 'Tables, relationships and queries in one file',
    accent: '#8e2a52',
    icon: 'base',
  },
};

/**
 * The two sets the suite is in (D-2026-11-05-17): Office for documents, mail
 * and calls, Studio for pictures, video and going live. Home, Choose apps,
 * the installer's two pages, the Window menu and the macOS menu all read
 * this, so the names and the order are the same in each. Which apps are on
 * until chosen is a separate matter (OFF_UNTIL_CHOSEN): Talk and Data Files
 * are in Office and wait to be chosen, Pictures is in Studio and is on.
 */
export const APP_GROUPS = [
  { id: 'office', apps: ['mail', 'calendar', 'contacts', 'talk', 'word', 'sheets', 'slides', 'pdf', 'base'] },
  { id: 'studio', apps: ['pictures', 'image', 'video', 'recorder', 'broadcast'] },
];

/** The apps in the launcher's order: Office's, then Studio's. */
export const APP_ORDER = APP_GROUPS.flatMap((g) => g.apps);

/**
 * Which apps a person wants (owner, 2026-10-20: "since the number of
 * applications have grown we should let users to choose what they wanted to
 * install and what not"). An app left out has no tile, no template and
 * claims no file types; it stays installed and is turned on again from
 * Choose apps. Kept as what was turned off, so an app a later version adds
 * appears for everyone, except an app listed in OFF_UNTIL_CHOSEN, which
 * a person turns on themselves.
 */
export const APPS_CHOICE_KEY = 'apps.choice';

/**
 * The basic Office apps come with every copy; the further apps, and every app
 * shipped from here, are added by choice, and AI Tools is an add-on (owner,
 * 2026-10-20: "we should have all we shipping new as an optional install
 * basic office apps and others optional and lets also make ai as an optional
 * add on"). A copy that ran before keeps what it had (the main process's
 * defaults.js settles that on its first start).
 */
export const OFF_UNTIL_CHOSEN = ['image', 'video', 'recorder', 'broadcast', 'talk', 'base'];
/**
 * An app split out of another: on wherever that one is chosen, until it is
 * turned off itself (Live Broadcast was the Recorder's Go Live).
 */
export const FOLLOWS = { broadcast: 'recorder' };
export const ADDONS = ['ai'];

/** The add-ons added, from the stored choice. */
export function addonsChosen(choice) {
  return ADDONS.filter((a) => Array.isArray(choice?.addons) && choice.addons.includes(a));
}

/** The apps chosen, in order, from the stored choice ({ off, on }) or none made yet. */
export function chosenApps(choice) {
  const off = new Set(Array.isArray(choice?.off) ? choice.off : []);
  const on = new Set(Array.isArray(choice?.on) ? choice.on : []);
  const picked = APP_ORDER.filter((k) => (OFF_UNTIL_CHOSEN.includes(k) ? on.has(k) || (FOLLOWS[k] && on.has(FOLLOWS[k]) && !off.has(k)) : !off.has(k)));
  // Nothing at all would leave a launcher with nothing in it: every app, then.
  return picked.length ? picked : APP_ORDER.filter((k) => !OFF_UNTIL_CHOSEN.includes(k));
}

/** The choice to store for a set of chosen apps and add-ons. */
export function choiceFor(keys, addons = []) {
  const want = new Set(keys);
  return {
    off: APP_ORDER.filter((k) => (!OFF_UNTIL_CHOSEN.includes(k) || FOLLOWS[k]) && !want.has(k)),
    on: APP_ORDER.filter((k) => OFF_UNTIL_CHOSEN.includes(k) && want.has(k)),
    addons: ADDONS.filter((a) => addons.includes(a)),
  };
}

/** Extensions each app claims, in the order a dialog should show them. */
export const APP_EXTENSIONS = {
  // `markdown` alongside `md`: GitHub accepts both for a README, and an editor
  // that claims one and not the other is the default for half your files.
  word: ['docx', 'docm', 'dotx', 'doc', 'dot', 'wri', 'odt', 'rtf', 'txt', 'md', 'markdown', 'html', 'htm'],
  sheets: ['xlsx', 'xlsm', 'xltx', 'xls', 'xlt', 'ods', 'csv', 'tsv'],
  slides: ['pptx', 'pptm', 'potx', 'ppsx', 'ppt', 'pps', 'pot', 'odp'],
  pdf: ['pdf'],
  pictures: ['jpg', 'jpeg', 'png', 'gif', 'webp', 'avif', 'heic', 'heif', 'jxr', 'wdp', 'dng', 'cr2', 'nef', 'arw', 'orf', 'rw2', 'raf', 'bmp', 'tif', 'tiff', 'ico', 'cur', 'svg', 'qoi', 'pbm', 'pgm', 'ppm', 'pnm', 'pam', 'tga', 'pcx', 'hdr', 'psd', 'psb', 'emf', 'wmf', 'pdf'],
  image: ['rimg', 'jpg', 'jpeg', 'png', 'webp', 'bmp', 'gif', 'avif', 'tif', 'tiff', 'ico', 'cur', 'svg', 'qoi', 'pbm', 'pgm', 'ppm', 'pnm', 'pam', 'tga', 'pcx', 'hdr', 'psd', 'psb'],
  video: ['rvid', 'mp4', 'm4v', 'mov', 'webm', 'mkv', 'ogv', 'mp3', 'm4a', 'wav', 'flac', 'ogg'],
  // A setup of the Recorder and Live Broadcast, with its pictures and music (packages/studio/src/setup.js).
  recorder: ['rstudio'],
  mail: ['eml', 'emlx', 'msg', 'mbox', 'pst', 'ost', 'olm'],
  calendar: ['ics'],
  contacts: ['vcf', 'csv'],
  base: ['rbase'],
};

/** Formats we can write. Everything else is read-only, and says so. */
export const WRITABLE = {
  word: [
    { kind: 'docx', label: 'Word Document (.docx)' },
    { kind: 'odt', label: 'OpenDocument Text (.odt)' },
    { kind: 'rtf', label: 'Rich Text (.rtf)' },
    { kind: 'pdf', label: 'PDF Document (.pdf)' },
    { kind: 'txt', label: 'Plain Text (.txt)' },
    { kind: 'md', label: 'Markdown (.md)' },
    { kind: 'html', label: 'Web Page (.html)' },
  ],
  sheets: [
    { kind: 'xlsx', label: 'Worksheet (.xlsx)' },
    { kind: 'ods', label: 'OpenDocument Spreadsheet (.ods)' },
    { kind: 'csv', label: 'Comma Separated Values (.csv)' },
    { kind: 'tsv', label: 'Tab Separated Values (.tsv)' },
    { kind: 'pdf', label: 'PDF Document (.pdf)' },
  ],
  slides: [
    { kind: 'pptx', label: 'Presentation (.pptx)' },
    { kind: 'odp', label: 'OpenDocument Presentation (.odp)' },
    { kind: 'pdf', label: 'PDF Document (.pdf)' },
  ],
  pdf: [{ kind: 'pdf', label: 'PDF Document (.pdf)' }],
  image: [
    { kind: 'rimg', label: 'Rutba Image Project (.rimg)' },
    { kind: 'png', label: 'PNG Image (.png)' },
    { kind: 'jpeg', label: 'JPEG Image (.jpg)' },
    { kind: 'webp', label: 'WebP Image (.webp)' },
    { kind: 'bmp', label: 'Bitmap Image (.bmp)' },
    { kind: 'tiff', label: 'TIFF Image (.tif)' },
    { kind: 'ico', label: 'Icon (.ico)' },
  ],
  video: [
    { kind: 'rvid', label: 'Rutba Video Project (.rvid)' },
    { kind: 'webm', label: 'WebM Video (.webm)' },
    { kind: 'mp4', label: 'MP4 Video (.mp4)' },
  ],
  mail: [
    { kind: 'eml', label: 'Email Message (.eml)' },
    { kind: 'mbox', label: 'Mbox Archive (.mbox)' },
  ],
  calendar: [{ kind: 'ics', label: 'Calendar (.ics)' }],
  contacts: [{ kind: 'vcf', label: 'vCard (.vcf)' }],
};

const TITLES = {
  word: 'Documents',
  sheets: 'Worksheets',
  slides: 'Presentations',
  pdf: 'PDF documents',
  pictures: 'Pictures and PDFs',
  image: 'Images',
  video: 'Video and audio',
  recorder: 'Rutba Studio setups',
  mail: 'Mail files',
  calendar: 'Calendars',
  contacts: 'Address books',
  base: 'Databases',
};

/**
 * The old formats an app opens and saves on as its own, offered in its Open
 * dialog but not claimed from Windows: a .dbf a mapping program opens, say,
 * stays that program's to open on a double-click.
 */
export const OLD_EXTENSIONS = {
  sheets: ['wk1', 'wks', 'wk3', 'wk4', 'slk', 'dif', 'dbf', 'mdb', 'accdb'],
  // Any SQLite database opens in Databases; only its own .rbase is claimed.
  base: ['sqlite', 'sqlite3', 'db'],
};

/** Electron `dialog.showOpenDialog` filters for one app, or for everything. */
export function openFilters(appKey, { apps = null } = {}) {
  if (appKey && APP_EXTENSIONS[appKey]) {
    return [
      { name: TITLES[appKey], extensions: [...APP_EXTENSIONS[appKey], ...(OLD_EXTENSIONS[appKey] || [])] },
      { name: 'All files', extensions: ['*'] },
    ];
  }
  // `apps`: the apps installed (docs/APP-PACKS.md); the kinds of file of one not there are not offered.
  const keep = ([k]) => !apps || apps.includes(k);
  const all = [...new Set([...Object.entries(APP_EXTENSIONS).filter(keep).flatMap(([, e]) => e), ...Object.entries(OLD_EXTENSIONS).filter(keep).flatMap(([, e]) => e)])];
  return [
    { name: 'All supported files', extensions: all },
    ...Object.entries(APP_EXTENSIONS).filter(keep).map(([k, exts]) => ({ name: TITLES[k], extensions: exts })),
    { name: 'All files', extensions: ['*'] },
  ];
}

/** Filters for Save As, given the app doing the saving. */
export function saveFilters(appKey) {
  return (WRITABLE[appKey] || []).map((w) => ({
    name: w.label,
    extensions: [KINDS[w.kind]?.ext.replace('.', '') || w.kind],
  }));
}

/**
 * Extensions that are a second name for a kind rather than a kind of their own.
 * Mirrors the alias list in sniff.js, which is where a file's identity is
 * decided; this is only about what the operating system should call it.
 */
const EXTENSION_ALIASES = {
  markdown: 'md',
  htm: 'html',
  jpeg: 'jpeg',
  jpe: 'jpeg',
  tif: 'tiff',
  m4v: 'mp4',
  emlx: 'eml',
  mbx: 'mbox',
};

/**
 * File associations for electron-builder. Every extension the suite can open
 * is claimed, so double-clicking works for the formats we advertise — and only
 * for those.
 */
export function fileAssociations({ apps = null } = {}) {
  const seen = new Set();
  const out = [];
  for (const [appKey, exts] of Object.entries(APP_EXTENSIONS)) {
    // Only the apps chosen, when a choice is given.
    if (apps && !apps.includes(appKey)) continue;
    for (const ext of exts) {
      // Pictures claims the pictures; Image claims only its own project.
      if (appKey === 'image' && ext !== 'rimg') continue;
      if (seen.has(ext)) continue;
      seen.add(ext);
      // A kind's canonical extension, or the one it is also known by: `.markdown`
      // is `md`, `.htm` is `html`, and both need a real name and MIME type or
      // the operating system offers to open them with "MARKDOWN file".
      const kind = Object.entries(KINDS).find(([, d]) => d.ext === `.${ext}`)?.[0] ?? EXTENSION_ALIASES[ext];
      out.push({
        ext,
        // The app that opens it, so the installer can give the type that
        // app's icon: a person reads the icon before the name, and every
        // type wearing the suite's one mark looked like one kind of file.
        app: appKey,
        name: KINDS[kind]?.label || `${ext.toUpperCase()} file`,
        description: KINDS[kind]?.label || `${ext.toUpperCase()} file`,
        mimeType: KINDS[kind]?.mime || 'application/octet-stream',
        role: 'Editor',
      });

    }
  }
  return out;
}

/** The template list the launcher offers under New. */
export const NEW_DOCUMENTS = [
  { app: 'word', kind: 'docx', label: 'Blank document', template: 'blank' },
  { app: 'word', kind: 'docx', label: 'Letter', template: 'letter' },
  { app: 'word', kind: 'docx', label: 'Report', template: 'report' },
  { app: 'sheets', kind: 'xlsx', label: 'Blank worksheet', template: 'blank' },
  { app: 'sheets', kind: 'xlsx', label: 'Budget', template: 'budget' },
  { app: 'sheets', kind: 'xlsx', label: 'Invoice', template: 'invoice' },
  { app: 'slides', kind: 'pptx', label: 'Blank presentation', template: 'blank' },
  { app: 'slides', kind: 'pptx', label: 'Pitch deck', template: 'pitch' },
];
