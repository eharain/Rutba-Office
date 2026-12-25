// The icon set.
//
// Drawn here rather than fetched: an office suite that will not open a document
// until a font has downloaded is not one anybody can rely on, and the whole
// point of this build is that it works with the network off.
//
// One grid (24), one stroke weight, one join style — which is what makes a set
// of icons look like a set rather than a collection.

import React from 'react';

const P = (d, extra) => ({ d, ...extra });

const PATHS = {
  // apps
  mail: [P('M3 7a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'), P('m3.5 7.5 8.5 6 8.5-6')],
  calendar: [P('M4 6a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2z'), P('M4 10h16'), P('M8 2v4M16 2v4'), P('M8 14h3M13 14h3M8 17h3')],
  contacts: [P('M5 4a1 1 0 0 1 1-1h12a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1z'), P('M12 12a3 3 0 1 0 0-6 3 3 0 0 0 0 6z'), P('M7 18c1-2.5 3-3.5 5-3.5s4 1 5 3.5')],
  word: [P('M6 3h8l4 4v14a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M14 3v5h4'), P('M8 13h7M8 17h5')],
  sheets: [P('M4 5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1z'), P('M4 9h16M4 14h16M10 4v16M15 4v16')],
  slides: [P('M3 5a1 1 0 0 1 1-1h16a1 1 0 0 1 1 1v9a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z'), P('M12 15v5M8 20h8')],
  pictures: [P('M4 5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1z'), P('m5 16 4-4 3 3 3.5-3.5L20 16'), P('M15 8.5h.01', { strokeWidth: 2.4 })],
  image: [P('M4 5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1z'), P('M9 4v16M4 9h16'), P('m14 15 3-3 3 3')],
  video: [P('M3 7a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'), P('m16 10 5-3v10l-5-3z')],
  home: [P('m4 11 8-7 8 7'), P('M6 10v9a1 1 0 0 0 1 1h10a1 1 0 0 0 1-1v-9')],

  // file and document
  file: [P('M6 3h8l4 4v14a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M14 3v5h4')],
  // Page Movement: one page under another, and pages side by side.
  pagesDown: [P('M5 3h11a1 1 0 0 1 1 1v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M5 13h11a1 1 0 0 1 1 1v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1v-5a1 1 0 0 1 1-1z'), P('M20.5 8v8m-2-2 2 2 2-2')],
  pagesAcross: [P('M4 3h6a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M14 3h6a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1h-6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M8 20.5h8m-2-2 2 2-2 2')],
  folder: [P('M3 7a1 1 0 0 1 1-1h5l2 2h9a1 1 0 0 1 1 1v9a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z')],
  folderOpen: [P('M3 7a1 1 0 0 1 1-1h5l2 2h8a1 1 0 0 1 1 1v1'), P('M3 9h18l-2.2 8.3a1 1 0 0 1-1 .7H4a1 1 0 0 1-1-1z')],
  save: [P('M5 4h11l3 3v13a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z'), P('M8 4v5h7V4M8 20v-6h8v6')],
  open: [P('M4 6a1 1 0 0 1 1-1h5l2 2h7a1 1 0 0 1 1 1v3'), P('M3 12h18l-2 7H5z')],
  new: [P('M6 3h8l4 4v14a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M14 3v5h4'), P('M12 11v6M9 14h6')],
  print: [P('M7 9V4h10v5'), P('M5 9h14a1 1 0 0 1 1 1v6h-4v4H8v-4H4v-6a1 1 0 0 1 1-1z')],
  pdf: [P('M6 3h8l4 4v14a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M14 3v5h4'), P('M8 17v-4h1.5a1.2 1.2 0 0 1 0 2.4H8M13 17v-4h1.6c1 0 1.6.8 1.6 2s-.6 2-1.6 2z')],
  export: [P('M12 3v11'), P('m8 7 4-4 4 4'), P('M5 15v4a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-4')],
  import: [P('M12 14V3'), P('m8 10 4 4 4-4'), P('M5 15v4a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-4')],

  // editing
  undo: [P('M9 10H5V6'), P('M5 10a8 8 0 1 1 2 8')],
  redo: [P('M15 10h4V6'), P('M19 10a8 8 0 1 0-2 8')],
  cut: [P('M6 4l12 14M18 4L6 18'), P('M7 20a2 2 0 1 0 0-4 2 2 0 0 0 0 4zM17 20a2 2 0 1 0 0-4 2 2 0 0 0 0 4z')],
  // Talk: a speech bubble; a call: a handset; the microphone muted: struck through.
  talk: [P('M4 6a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2h-8l-4 4v-4H6a2 2 0 0 1-2-2z'), P('M8 9h8M8 12h5')],
  base: [P('M4 6c0-1.7 3.6-3 8-3s8 1.3 8 3-3.6 3-8 3-8-1.3-8-3z'), P('M4 6v12c0 1.7 3.6 3 8 3s8-1.3 8-3V6'), P('M4 12c0 1.7 3.6 3 8 3s8-1.3 8-3')],
  phone: [P('M5 4h3.5l1.8 4.5-2.3 1.4a11 11 0 0 0 6.1 6.1l1.4-2.3L20 15.5V19a1 1 0 0 1-1 1A16 16 0 0 1 4 5a1 1 0 0 1 1-1z')],
  micOff: [P('M12 3a3 3 0 0 0-3 3v5a3 3 0 0 0 5.1 2.1M15 9.3V6a3 3 0 0 0-5.6-1.5'), P('M19 11a7 7 0 0 1-1.2 3.9M5 11a7 7 0 0 0 10.6 6M12 18v3'), P('M4 4l16 16')],
  copy: [P('M9 9h10a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V10a1 1 0 0 1 1-1z'), P('M5 15H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v1')],
  paste: [P('M9 4h6v3H9z'), P('M8 5H6a1 1 0 0 0-1 1v14a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V6a1 1 0 0 0-1-1h-2')],
  bold: [P('M7 4h6a4 4 0 0 1 0 8H7zM7 12h7a4 4 0 0 1 0 8H7z')],
  italic: [P('M15 4h-5M14 20H9M13 4 10 20')],
  underline: [P('M7 4v7a5 5 0 0 0 10 0V4M6 20h12')],
  strike: [P('M5 12h14'), P('M8 8a3.5 3.5 0 0 1 3.5-3h1A3.5 3.5 0 0 1 16 8M8 16a3.5 3.5 0 0 0 3.5 3h1a3.5 3.5 0 0 0 3.5-3')],
  alignLeft: [P('M4 6h16M4 11h10M4 16h14M4 21h8')],
  alignCenter: [P('M4 6h16M7 11h10M5 16h14M8 21h8')],
  alignRight: [P('M4 6h16M10 11h10M6 16h14M12 21h8')],
  alignJustify: [P('M4 6h16M4 11h16M4 16h16M4 21h16')],
  // A pilcrow over the way its lines run.
  textLtr: [P('M11 3v11M15 3v11M17 3h-7a3 3 0 0 0 0 6h1'), P('M5 19h14'), P('m16 16 3 3-3 3')],
  textRtl: [P('M11 3v11M15 3v11M17 3h-7a3 3 0 0 0 0 6h1'), P('M19 19H5'), P('m8 16-3 3 3 3')],
  listBullet: [P('M9 6h11M9 12h11M9 18h11'), P('M5 6h.01M5 12h.01M5 18h.01', { strokeWidth: 2.4 })],
  listNumber: [P('M10 6h10M10 12h10M10 18h10'), P('M4 8V4l-1 .7M3.5 12h2l-2 3h2')],
  link: [P('M10 13a4 4 0 0 0 5.7 0l2.6-2.6a4 4 0 1 0-5.7-5.7L11.4 6'), P('M14 11a4 4 0 0 0-5.7 0l-2.6 2.6a4 4 0 0 0 5.7 5.7L12.6 18')],
  table: [P('M4 5h16v14H4z'), P('M4 10h16M4 15h16M10 5v14')],
  rowAbove: [P('M4 11h16v9H4z'), P('M4 15.5h16M12 11v9'), P('M12 2v6M9 5h6')],
  rowBelow: [P('M4 4h16v9H4z'), P('M4 8.5h16M12 4v9'), P('M12 16v6M9 19h6')],
  colLeft: [P('M11 4h9v16h-9z'), P('M15.5 4v16M11 12h9'), P('M2 12h6M5 9v6')],
  colRight: [P('M4 4h9v16H4z'), P('M8.5 4v16M4 12h9'), P('M16 12h6M19 9v6')],
  mergeCells: [P('M3 5h18v14H3z'), P('M12 5v3M12 16v3'), P('m6 10 2 2-2 2M18 10l-2 2 2 2')],
  splitCells: [P('M3 5h18v14H3z'), P('M12 5v14'), P('m8 10-2 2 2 2M16 10l2 2-2 2')],
  pen: [P('M4 20h4L19 9l-4-4L4 16z'), P('m13 7 4 4')],
  eraser: [P('M7 20h13'), P('m4 15 9-9a2 2 0 0 1 3 0l3 3a2 2 0 0 1 0 3l-8 8H8z'), P('m9 10 5 5')],
  picture: [P('M4 5h16v14H4z'), P('m5 16 4-4 3 3 3.5-3.5L20 16')],
  shape: [P('M12 3 3 20h18z')],
  textbox: [P('M4 6h16v12H4z'), P('M9 9h6M12 9v6')],
  find: [P('M11 18a7 7 0 1 0 0-14 7 7 0 0 0 0 14z'), P('m20 20-4-4')],
  formula: [P('M6 20c2 0 2.5-1 3-4l2-8c.5-3 1-4 3-4'), P('M6 8h9')],
  sum: [P('M17 5H7l6 7-6 7h10')],
  filter: [P('M4 5h16l-6 7v6l-4 2v-8z')],
  // A slicer's Clear Filter (the funnel crossed) and Multi-Select (ticked lines).
  filterClear: [P('M3 5h13l-5 6v5l-3 2v-7z'), P('m15.5 14.5 5 5M20.5 14.5l-5 5')],
  multiSelect: [P('M10 6h10M10 12h10M10 18h10'), P('m3.5 6 1.5 1.5L7.5 5M3.5 12l1.5 1.5 2.5-2.5M3.5 18l1.5 1.5 2.5-2.5')],
  sort: [P('M7 5v14M4 16l3 3 3-3'), P('M17 19V5M14 8l3-3 3 3')],
  chart: [P('M4 20V9M10 20V4M16 20v-7M22 20H2')],
  freeze: [P('M4 5h16v14H4z'), P('M4 10h16M9 5v14', { strokeDasharray: '3 2' })],

  // media
  crop: [P('M6 2v14a1 1 0 0 0 1 1h14'), P('M2 6h14a1 1 0 0 1 1 1v14')],
  rotate: [P('M20 11a8 8 0 1 0-2 6'), P('M20 5v6h-6')],
  flip: [P('M12 3v18'), P('M8 7 4 12l4 5zM16 7l4 5-4 5z')],
  zoomIn: [P('M11 18a7 7 0 1 0 0-14 7 7 0 0 0 0 14z'), P('m20 20-4-4M11 8v6M8 11h6')],
  zoomOut: [P('M11 18a7 7 0 1 0 0-14 7 7 0 0 0 0 14z'), P('m20 20-4-4M8 11h6')],
  play: [P('m7 4 13 8-13 8z')],
  pause: [P('M8 4h3v16H8zM13 4h3v16h-3z')],
  stop: [P('M6 6h12v12H6z')],
  skipBack: [P('M18 5v14L8 12z'), P('M6 5v14')],
  skipForward: [P('M6 5v14l10-7z'), P('M18 5v14')],
  scissors: [P('m8 8 10 10M18 8 8 18'), P('M6 8a2 2 0 1 0 0-4 2 2 0 0 0 0 4zM6 20a2 2 0 1 0 0-4 2 2 0 0 0 0 4z')],
  volume: [P('M5 9v6h4l5 4V5L9 9z'), P('M17 9a4 4 0 0 1 0 6')],
  sliders: [P('M4 7h10M18 7h2M4 17h4M12 17h8'), P('M16 7a2 2 0 1 0 0-.01M10 17a2 2 0 1 0 0-.01')],
  wand: [P('m5 19 9-9'), P('M14 5V3M17.5 6.5 19 5M19 10h2M6 5 4.5 3.5M9 3v2'), P('m13 11 3-3 5 5-3 3z')],
  // text recognition: a page's words, and a table, in a scanner's frame
  scanText: [P('M4 8V5a1 1 0 0 1 1-1h3M16 4h3a1 1 0 0 1 1 1v3M20 16v3a1 1 0 0 1-1 1h-3M8 20H5a1 1 0 0 1-1-1v-3'), P('M8 9h8M8 12h8M8 15h5')],
  // a till roll with its torn foot, in the same frame
  scanReceipt: [P('M4 8V5a1 1 0 0 1 1-1h3M16 4h3a1 1 0 0 1 1 1v3M20 16v3a1 1 0 0 1-1 1h-3M8 20H5a1 1 0 0 1-1-1v-3'), P('M8.5 7h7v10l-1.2-1-1.1 1-1.2-1-1.2 1-1.1-1-1.2 1z'), P('M10.5 10h3M10.5 12.5h3')],
  scanTable: [P('M4 8V5a1 1 0 0 1 1-1h3M16 4h3a1 1 0 0 1 1 1v3M20 16v3a1 1 0 0 1-1 1h-3M8 20H5a1 1 0 0 1-1-1v-3'), P('M8 8h8v8H8zM8 12h8M12 8v8')],
  contrast: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M12 3v18a9 9 0 0 0 0-18z', { fill: 'currentColor', stroke: 'none' })],

  // mail
  send: [P('m21 3-9 18-2.5-7.5L2 11z'), P('M21 3 9.5 13.5')],
  reply: [P('M9 8V4L2 11l7 7v-4c6 0 9 2 11 5-1-7-4-11-11-11z')],
  replyAll: [P('M12 8V4l-7 7 7 7v-4c5 0 8 2 10 5-1-7-4-11-10-11z'), P('M6 4 1 11l5 7')],
  forward: [P('M15 8V4l7 7-7 7v-4c-6 0-9 2-11 5 1-7 4-11 11-11z')],
  inbox: [P('M4 13h5l1 3h4l1-3h5'), P('M5 5h14l2 8v6a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1v-6z')],
  trash: [P('M4 7h16M10 4h4M9 7v12M15 7v12'), P('M6 7l1 13a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1l1-13')],
  archive: [P('M3 5h18v4H3z'), P('M5 9v10a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V9M10 13h4')],
  flag: [P('M5 21V4'), P('M5 5h13l-2.5 4L18 13H5z')],
  attach: [P('M20 11l-8.5 8.5a5 5 0 0 1-7-7L13 4a3.5 3.5 0 0 1 5 5l-8.5 8.5a2 2 0 0 1-3-3L15 6')],
  refresh: [P('M20 12a8 8 0 1 1-2.3-5.6'), P('M20 4v5h-5')],
  spam: [P('M12 3 3 20h18z'), P('M12 9v5M12 17h.01', { strokeWidth: 2.2 })],

  // ui
  close: [P('M6 6l12 12M18 6 6 18')],
  minimize: [P('M5 12h14')],
  maximize: [P('M5 5h14v14H5z')],
  restore: [P('M8 8h11v11H8z'), P('M5 16V5h11')],
  chevronDown: [P('m6 9 6 6 6-6')],
  chevronRight: [P('m9 6 6 6-6 6')],
  chevronLeft: [P('m15 6-6 6 6 6')],
  chevronUp: [P('m6 15 6-6 6 6')],
  more: [P('M6 12h.01M12 12h.01M18 12h.01', { strokeWidth: 2.4 })],
  plus: [P('M12 5v14M5 12h14')],
  minus: [P('M5 12h14')],
  check: [P('m5 13 4 4L19 7')],
  settings: [P('M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z'), P('M19.4 15a1.6 1.6 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.6 1.6 0 0 0-2.7 1.1V21a2 2 0 1 1-4 0v-.1A1.6 1.6 0 0 0 7.5 19l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.6 1.6 0 0 0-1.1-2.7H3a2 2 0 1 1 0-4h.1A1.6 1.6 0 0 0 4.6 7.5l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.6 1.6 0 0 0 1.8.3H9a1.6 1.6 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.6 1.6 0 0 0 2.7 1.1l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.6 1.6 0 0 0-.3 1.8V9a1.6 1.6 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.6 1.6 0 0 0-1.5 1z')],
  info: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M12 11v5M12 8h.01', { strokeWidth: 2.2 })],
  sun: [P('M12 17a5 5 0 1 0 0-10 5 5 0 0 0 0 10z'), P('M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4')],
  moon: [P('M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.5 10.5z')],
  grid: [P('M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z')],
  list: [P('M8 6h12M8 12h12M8 18h12'), P('M4 6h.01M4 12h.01M4 18h.01', { strokeWidth: 2.4 })],
  clock: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M12 7v5l3 2')],
  // Insert > QR Code: three finder squares and a scatter of modules.
  qrcode: [P('M4 4h6v6H4zM14 4h6v6h-6zM4 14h6v6H4z'), P('M14 14h2v2h-2zM18 14h2M14 19v1M18 18h2v2h-2z')],
  pin: [P('M12 17v5'), P('M9 3h6l-.8 6.2L17 12v2H7v-2l2.8-2.8z')],
  star: [P('m12 3 2.6 5.6 6 .8-4.4 4.2 1.1 6L12 16.8 6.7 19.6l1.1-6L3.4 9.4l6-.8z')],
  lock: [P('M6 11h12v9a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1z'), P('M8.5 11V8a3.5 3.5 0 0 1 7 0v3')],
  eye: [P('M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6-10-6-10-6z'), P('M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z')],
  eyeOff: [P('M9.9 5.2A10.6 10.6 0 0 1 12 5c6.5 0 10 7 10 7a17 17 0 0 1-2.6 3.5'), P('M6.6 6.6C3.7 8.4 2 12 2 12s3.5 7 10 7a9.7 9.7 0 0 0 5.4-1.6'), P('M9.9 9.9a3 3 0 0 0 4.2 4.2'), P('m3 3 18 18')],
  download: [P('M12 3v12'), P('m8 11 4 4 4-4'), P('M5 19h14')],
  globe: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M3 12h18'), P('M12 3a14 14 0 0 1 0 18 14 14 0 0 1 0-18z')],
  shield: [P('M12 3 5 6v6c0 4.5 3 7.5 7 9 4-1.5 7-4.5 7-9V6z'), P('m9 12 2 2 4-4')],
  // Remove location: a map pin struck through.
  locationOff: [P('M17.6 14.9C15.8 18.3 12 21.5 12 21.5S5.5 16 5.5 10.3a6.5 6.5 0 0 1 1.3-3.9'), P('M9.2 4.4A6.5 6.5 0 0 1 18.5 10.3c0 .7-.1 1.4-.3 2.1'), P('M10.4 8.7a2.5 2.5 0 0 0 3.2 3.4'), P('m3 3 18 18')],
  heart: [P('M12 20s-7-4.4-7-9.5A4 4 0 0 1 12 8a4 4 0 0 1 7 2.5C19 15.6 12 20 12 20z')],

  // Image: turning, marks, resizing and tone
  rotateLeft: [P('M4 11a8 8 0 1 1 2 6'), P('M4 5v6h6')],
  flipVertical: [P('M3 12h18'), P('M7 8 12 4l5 4zM7 16l5 4 5-4z')],
  mkRect: [P('M4 6h16v12H4z')],
  mkRounded: [P('M8 6h8a4 4 0 0 1 4 4v4a4 4 0 0 1-4 4H8a4 4 0 0 1-4-4v-4a4 4 0 0 1 4-4z')],
  mkEllipse: [P('M12 18.5c4.7 0 8.5-2.9 8.5-6.5S16.7 5.5 12 5.5 3.5 8.4 3.5 12s3.8 6.5 8.5 6.5z')],
  mkArrow: [P('M5 19 18 6'), P('M10 6h8v8')],
  mkLine: [P('M5 19 19 5')],
  // The Image editor's Pencil (a sharpened pencil, apart from the Pen) and its Curve tool (a line bent once).
  pencil: [P('M15.5 4.5l4 4L9 19H5v-4z'), P('m5 15 4 4'), P('m13.5 6.5 4 4')],
  mkBend: [P('M4 18C7 6 17 6 20 18'), P('M4 18h0M20 18h0', { strokeWidth: 3.4 })],
  // A signature written over its line, and a mark for redaction: a bar over a line of words.
  signature: [P('M3 20h18'), P('M4 15c2-4 3.5-8 5-8 1.6 0-.8 8 1 8 1.4 0 2-3 3.2-3 1 0 .8 2 2 2 .8 0 1.6-.8 2.8-1.6')],
  redact: [P('M4 9h16v6H4z', { fill: 'currentColor' }), P('M4 5h7M15 5h5M4 19h9M17 19h3')],
  formField: [P('M3 8h18v8H3z'), P('M7 10.5v3')],

  mkText: [P('M5 6V4h14v2'), P('M12 4v16'), P('M9 20h6')],
  mkResize: [P('M4 9V4h5'), P('M20 15v5h-5'), P('m4 4 6 6'), P('m20 20-6-6'), P('M14 4h6v6M10 20H4v-6', { strokeDasharray: '2 2.2' })],
  mkLevels: [P('M3 19h18'), P('M5 19v-3M8 19v-7M11 19v-10M14 19v-6M17 19v-9M20 19v-4')],
  mkCurve: [P('M4 4v16h16'), P('M4 20C9 20 9 6 20 5')],
  mkInvert: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M12 3a9 9 0 0 0 0 18z', { fill: 'currentColor', stroke: 'none' }), P('M12 8v8')],
  mkSepia: [P('M4 5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1z'), P('m5 16 4-4 3 3 3.5-3.5L20 16'), P('M4 9h16', { strokeDasharray: '1.5 2' })],
  mkStraighten: [P('M3 17h18'), P('m5 14 14-5'), P('M7 17a6 6 0 0 0-.6-2.6')],
  // Presentation: the transition gallery, one small picture of each effect
  trNone: [P('M4 6h16v12H4z'), P('m6 16 12-8')],
  trCut: [P('M2.5 7h8v10h-8zM13.5 7h8v10h-8z')],
  trFade: [P('M4 6h16v12H4z'), P('M9 6v12M13 6v12M17 6v12', { strokeDasharray: '1.2 2.2' })],
  trPush: [P('M4 11h16v9H4z'), P('M12 3v6'), P('m9 6 3-3 3 3')],
  trWipe: [P('M4 6h16v12H4z'), P('M13 6v12'), P('M16 6l4 4M16 11l4 4', { strokeWidth: 1.2 })],
  trSplit: [P('M4 6h16v12H4z'), P('M12 6v12'), P('m9 10-2 2 2 2M15 10l2 2-2 2')],
  trUncover: [P('M3 9h12v10H3z'), P('M9 9V5h12v10h-6')],
  trCover: [P('M9 5h12v10H9z'), P('M9 9H3v10h12v-4')],
  trBars: [P('M4 6h16v12H4z'), P('M4 9h10M4 12h14M4 15h7')],
  trShape: [P('M4 6h16v12H4z'), P('M12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z')],
  // the Animation Pane's triggers: a click starts it
  mouse: [P('M12 3a5 5 0 0 1 5 5v8a5 5 0 0 1-10 0V8a5 5 0 0 1 5-5z'), P('M12 7v3')],
  trDissolve: [P('M4 6h16v12H4z'), P('M8 9h.01M12 11h.01M16 9h.01M9 14h.01M15 14h.01M12 15.5h.01', { strokeWidth: 2.4 })],
  // the recorder: record, the screen, a window, a region, the camera, the microphone, the computer's sound
  record: [P('M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z'), P('M12 16a4 4 0 1 0 0-8 4 4 0 0 0 0 8z', { fill: 'currentColor' })],
  // A dot sending out waves on both sides: Live Broadcast.
  broadcast: [P('M12 14a2 2 0 1 0 0-4 2 2 0 0 0 0 4z', { fill: 'currentColor' }), P('M8.5 8.5a5 5 0 0 0 0 7M15.5 8.5a5 5 0 0 1 0 7'), P('M5.6 5.6a9 9 0 0 0 0 12.8M18.4 5.6a9 9 0 0 1 0 12.8')],
  // Video's introductions: captions, scenes, a brand kit, a teleprompter, the pointer.
  captions: [P('M3 6a1 1 0 0 1 1-1h16a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z'), P('M10.5 10a2.4 2.4 0 1 0 0 4'), P('M17 10a2.4 2.4 0 1 0 0 4')],
  scenes: [P('M3 7a1 1 0 0 1 1-1h11a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z'), P('M19 7.5v9M22 9v6')],
  brand: [P('M12 3a9 9 0 1 0 0 18c1.1 0 1.9-.8 1.9-1.8 0-.5-.2-.9-.5-1.2a1.7 1.7 0 0 1 1.3-3H17a4 4 0 0 0 4-4c0-4.4-4-8-9-8z'), P('M7.5 11.5h.01M9.5 7.5h.01M14.5 7.5h.01M16.8 11h.01')],
  prompter: [P('M4 6h11M4 10h11M4 14h7'), P('M19 5v14'), P('m16 16 3 3 3-3')],
  pointer: [P('M5 3l14 7-6.2 1.8L10.8 18z'), P('m13 12 5 5')],
  screen: [P('M3 5a1 1 0 0 1 1-1h16a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z'), P('M9 21h6M12 17v4')],
  window: [P('M3 5a1 1 0 0 1 1-1h16a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z'), P('M3 8.5h18'), P('M6 6.25h.01M8.5 6.25h.01', { strokeWidth: 2.2 })],
  region: [P('M4 8V5a1 1 0 0 1 1-1h3M16 4h3a1 1 0 0 1 1 1v3M20 16v3a1 1 0 0 1-1 1h-3M8 20H5a1 1 0 0 1-1-1v-3'), P('M9 9h6v6H9z', { strokeDasharray: '2 2' })],
  camera: [P('M3 8a2 2 0 0 1 2-2h2l1.5-2h7L17 6h2a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'), P('M12 16.5a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7z')],
  cameraOff: [P('M3 8a2 2 0 0 1 2-2h2l1.5-2h7L17 6h2a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'), P('M12 16.5a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7z'), P('M4 3l16 18')],
  mic: [P('M12 3a3 3 0 0 1 3 3v6a3 3 0 0 1-6 0V6a3 3 0 0 1 3-3z'), P('M5.5 11a6.5 6.5 0 0 0 13 0'), P('M12 17.5V21M9 21h6')],
  speaker: [P('M4 9.5h3.5L12 6v12l-4.5-3.5H4z'), P('M15.5 9a4 4 0 0 1 0 6M18 6.5a7.5 7.5 0 0 1 0 11')],
  headphones: [P('M4 15v-3a8 8 0 0 1 16 0v3'), P('M4 15h3v5H4zM17 15h3v5h-3z')],
  // the Image app's layers
  layers: [P('m12 3 9 5-9 5-9-5z'), P('m3 12.5 9 5 9-5'), P('m3 16.5 9 5 9-5')],
  unlock: [P('M6 11h12v9a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1z'), P('M8.5 11V8a3.5 3.5 0 0 1 6.8-1.2')],
  layerUp: [P('M5 13h10v7H5z'), P('M9 9h10v7', { strokeDasharray: '2 2' }), P('M17 3v5M14.5 5.5 17 3l2.5 2.5')],
  layerDown: [P('M9 4h10v7H9z'), P('M5 8v7h10', { strokeDasharray: '2 2' }), P('M7 21v-5M4.5 18.5 7 21l2.5-2.5')],
  layerTop: [P('M6 11h12v9H6z'), P('M12 2v6M9 5l3-3 3 3'), P('M4 9h16')],
  layerBottom: [P('M6 4h12v9H6z'), P('M12 22v-6M9 19l3 3 3-3'), P('M4 15h16')],
  groupObj: [P('M3 3h4M17 3h4v4M21 17v4h-4M7 21H3v-4M3 7V3', {}), P('M7 7h6v6H7zM11 11h6v6h-6z')],
  ungroupObj: [P('M4 4h7v7H4z'), P('M13 13h7v7h-7z'), P('M14 6h4v4M6 14v4h4', { strokeDasharray: '2 2' })],
  wordArt: [P('M4 19 9 5h1l5 14'), P('M6.2 13.5h6.6'), P('M15 8c2-2 4-1.5 5 0'), P('M15 12c2-2 4-1.5 5 0')],
  mkCanvas: [P('M7 7h10v10H7z'), P('M3 3h4M3 3v4M21 3h-4M21 3v4M3 21h4M3 21v-4M21 21h-4M21 21v-4')],
  mkTrim: [P('M8 8h8v8H8z'), P('M4 4l3 3M20 4l-3 3M4 20l3-3M20 20l-3-3')],
  // Image's tools: selections, painting, cloning and transforming.
  move: [P('M12 3v18M3 12h18'), P('m9 6 3-3 3 3M9 18l3 3 3-3M6 9l-3 3 3 3M18 9l3 3-3 3')],
  marquee: [P('M4 5h16v14H4z', { strokeDasharray: '3 2.4' })],
  marqueeEllipse: [P('M12 5c4.4 0 8 3.1 8 7s-3.6 7-8 7-8-3.1-8-7 3.6-7 8-7z', { strokeDasharray: '3 2.4' })],
  lasso: [P('M7.2 15.6C5.2 14.5 4 12.9 4 11c0-3.9 3.6-7 8-7s8 3.1 8 7-3.6 7-8 7c-1.1 0-2.2-.2-3.1-.5'), P('M9 15.5a2 2 0 1 0 0 4 2 2 0 0 0 0-4z'), P('M8.4 19.4 7 22')],
  eyedropper: [P('M16.5 3.5a2.1 2.1 0 0 1 3 3L17 9l1 1-1.5 1.5-5-5L13 5l1 1z'), P('m11.5 8.5-7 7V19h3.5l7-7')],
  brush: [P('M18.4 3.6a1.9 1.9 0 0 1 2.7 2.7l-8.9 9.1-2.7-2.7z'), P('M9.2 13.4c-2.2-.3-3.9 1.3-4 3.6-.1 1.4-.9 2.3-2.2 2.7 3.6 1.3 7.2.4 8-2.3.4-1.3-.3-3.2-1.8-4z')],
  bucket: [P('m11 3.5 8 8-7 7a2 2 0 0 1-2.8 0L4.5 13.8a2 2 0 0 1 0-2.8z'), P('M5 12h13.5'), P('M20.5 15.5s1.8 2.2 1.8 3.4a1.8 1.8 0 0 1-3.6 0c0-1.2 1.8-3.4 1.8-3.4z'), P('M9.5 5 7.5 3')],
  polygon: [P('M5 9.5 12.5 4 20 10l-3 9.5H7z'), P('M5 8a1.5 1.5 0 1 0 0 3 1.5 1.5 0 0 0 0-3z', { fill: 'currentColor' })],
  gradient: [P('M4 4h16v16H4z'), P('M9 4v16'), P('M13.5 4v16', { strokeDasharray: '2.2 1.8' }), P('M17.5 4v16', { strokeDasharray: '1 2.6' })],
  cloneStamp: [P('M9 13V9.5a3 3 0 1 1 6 0V13'), P('M5 13h14v4H5z'), P('M7 20.5h10')],
  heal: [P('m10.4 3.6 10 10a2.8 2.8 0 0 1 0 4l-2.8 2.8a2.8 2.8 0 0 1-4 0l-10-10a2.8 2.8 0 0 1 0-4l2.8-2.8a2.8 2.8 0 0 1 4 0z'), P('M10.5 12h.01M12 10.5h.01M12 13.5h.01M13.5 12h.01', { strokeWidth: 2.2 })],
  transform: [P('M6 6h12v12H6z'), P('M4 4h4v4H4zM16 4h4v4h-4zM16 16h4v4h-4zM4 16h4v4H4z')],
  perspective: [P('M7.5 5h9l3.5 14H4z'), P('M6.3 3.8h2.4v2.4H6.3zM15.3 3.8h2.4v2.4h-2.4zM18.8 17.8h2.4v2.4h-2.4zM2.8 17.8h2.4v2.4H2.8z')],
  mask: [P('M4 5h16v14H4z'), P('M12 8.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7z')],
  swap: [P('M7 3.5 4 6.5l3 3'), P('M4 6.5h10a4 4 0 0 1 4 4V12'), P('m17 20.5 3-3-3-3'), P('M20 17.5H10a4 4 0 0 1-4-4V12')],
  selectAll: [P('M4 4h16v16H4z', { strokeDasharray: '3 2.4' }), P('m8.5 12 2.5 2.5 4.5-5')],
  deselect: [P('M4 4h16v16H4z', { strokeDasharray: '3 2.4' }), P('m9 9 6 6M15 9l-6 6')],
  invertSelection: [P('M4 4h16v16H4z', { strokeDasharray: '3 2.4' }), P('M8 8h8v8H8z'), P('M8 16 16 8')],
  duplicate: [P('M8 8h12v12H8z'), P('M4 16V4h12'), P('M14 11v6M11 14h6')],
  // A folded gallery's own: styles (a letter and its lines), a theme (a page of colour), its variants.
  styles: [P('M3 17 7.5 5 12 17'), P('M4.8 13h5.4'), P('M15 7h6M15 11h6M15 15h6M3 21h18')],
  theme: [P('M4 4h16v16H4z'), P('M4 15h16'), P('M8 18h.01M12 18h.01M16 18h.01', { strokeWidth: 2.6 }), P('M9 11.5 12 6l3 5.5M10 10h4')],
  variants: [P('M3 5h8v6H3zM13 5h8v6h-8zM3 13h8v6H3zM13 13h8v6h-8z')],
  // The ribbons' own: one picture a command, as Office has, where one
  // picture used to stand for several (a wand for highlight, shading and
  // text effects; chevrons for grow and shrink).
  fontGrow: [P('M3 19 8.5 5 14 19'), P('M5.2 14h6.6'), P('m16 10.5 3-3 3 3')],
  fontShrink: [P('M3 19 8.5 5 14 19'), P('M5.2 14h6.6'), P('m16 7.5 3 3 3-3')],
  changeCase: [P('M2.5 18 7 6l4.5 12'), P('M4.2 14h5.6'), P('M17 18.2a3.2 3.2 0 1 1 0-6.4 3.2 3.2 0 0 1 0 6.4z'), P('M20.2 11.5V18')],
  clearFormat: [P('M3 17 7.5 5 12 17'), P('M4.8 13h5.4'), P('m15.5 12.5 3-3 3.5 3.5-6 6h-3l-1.5-1.5a1.4 1.4 0 0 1 0-2z'), P('m14.6 14.4 4.5 4.5')],
  fontColour: [P('M6.5 15 12 3l5.5 12'), P('M8.4 11h7.2'), P('M4 19.5h16', { strokeWidth: 3 })],
  highlighter: [P('m15 3.5 5.5 5.5-7.8 7.8H8.2v-4.5z'), P('m8.2 16.8-2.7 2.7'), P('M3.5 21h17', { strokeWidth: 2.2 })],
  textEffects: [P('M3 19 8.5 5 14 19'), P('M5.2 14h6.6'), P('M18.5 3.5v4M16.5 5.5h4'), P('M19.5 11v2.5M18.2 12.2h2.6')],
  pilcrow: [P('M13 4v16M17 4v16'), P('M19.5 4H10a4 4 0 0 0 0 8h3')],
  lineSpacing: [P('M6 4v16'), P('m3 7 3-3 3 3'), P('m3 17 3 3 3-3'), P('M12 6h9M12 12h9M12 18h9')],
  borders: [P('M4 4h16v16H4z', { strokeDasharray: '2 2.4' }), P('M12 4v16M4 12h16', { strokeDasharray: '2 2.4' }), P('M3.5 20h17', { strokeWidth: 2.2 })],
  subscript: [P('m4 6 8 10M12 6l-8 10'), P('M15.5 15.6a1.9 1.9 0 1 1 3.4 1.1L15.5 21h4')],
  superscript: [P('m4 9 8 10M12 9l-8 10'), P('M15.5 4.6a1.9 1.9 0 1 1 3.4 1.1L15.5 10h4')],
  indentLess: [P('M3 5h18M11 10h10M11 14h10M3 19h18'), P('m7 9-3 3 3 3')],
  indentMore: [P('M3 5h18M11 10h10M11 14h10M3 19h18'), P('m4 9 3 3-3 3')],
  listMulti: [P('M4 6h.01M7 12h.01M10 18h.01', { strokeWidth: 2.6 }), P('M8 6h12M11 12h9M14 18h6')],
  alignTop: [P('M4 4h16'), P('M8.5 7.5h7v9h-7z')],
  alignMiddle: [P('M3.5 12h5M15.5 12h5'), P('M8.5 7h7v10h-7z')],
  alignBottom: [P('M4 20h16'), P('M8.5 7.5h7v9h-7z')],
  replace: [P('M4 8h11'), P('m12 5 3 3-3 3'), P('M20 16H9'), P('m12 13-3 3 3 3')],
  comment: [P('M4 5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1h-8l-5 4v-4H5a1 1 0 0 1-1-1z'), P('M8 9h8M8 12h5')],
  note: [P('M4 4h16v10l-6 6H4z'), P('M14 20v-6h6')],
  header: [P('M5 3h14a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M4 8h16'), P('M8 12h8M8 15h8M8 18h5')],
  footer: [P('M5 3h14a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z'), P('M4 16h16'), P('M8 7h8M8 10h8M8 13h5')],
  chartColumn: [P('M4 20h16'), P('M6.5 20v-7h3v7M10.5 20V7h3v13M14.5 20v-10h3v10')],
  chartBar: [P('M4 4v16'), P('M4 6.5h7v3H4M4 10.5h13v3H4M4 14.5h10v3H4')],
  chartLine: [P('M4 4v16h16'), P('m7 15 4-5 3 3 5-6')],
  chartPie: [P('M11 4.1A8 8 0 1 0 19.9 13H11z'), P('M14 2.5A7.6 7.6 0 0 1 21.5 10H14z')],
  chartArea: [P('M4 4v16h16'), P('M4 20v-6l4.5-4 4 3 7.5-6v13z')],
  chartScatter: [P('M4 4v16h16'), P('M8.5 14.5h.01M11.5 10.5h.01M15 13h.01M17.5 7.5h.01M9.5 8h.01', { strokeWidth: 2.8 })],
  bucketFill: [P('m11 3.5 8 8-7 7a2 2 0 0 1-2.8 0L4.5 13.8a2 2 0 0 1 0-2.8z'), P('M5 12h13.5'), P('M20.5 14.5s1.6 2 1.6 3.1a1.6 1.6 0 0 1-3.2 0c0-1.1 1.6-3.1 1.6-3.1z')],
  mathTrig: [P('M4 7.5h16'), P('M9 7.5v11.5'), P('M15 7.5v8.5a3 3 0 0 0 3 3h1')],
  financial: [P('M3 6.5h18v11H3z'), P('M12 9.5a2.5 2.5 0 1 0 0 5 2.5 2.5 0 0 0 0-5z'), P('M6.5 10v4M17.5 10v4')],
  logical: [P('M4 12h5l3-6h8M12 18h8M9 12l3 6'), P('m17 3.5 3 2.5-3 2.5M17 15.5l3 2.5-3 2.5')],
};

/**
 * @param {{ name: string, size?: number, className?: string, style?: object, title?: string }} props
 */
export function Icon({ name, size = 16, className, style, title, strokeWidth = 1.7 }) {
  const paths = PATHS[name];
  if (!paths) return null;
  return React.createElement(
    'svg',
    {
      viewBox: '0 0 24 24',
      width: size,
      height: size,
      className,
      style,
      fill: 'none',
      stroke: 'currentColor',
      strokeWidth,
      strokeLinecap: 'round',
      strokeLinejoin: 'round',
      'aria-hidden': title ? undefined : 'true',
      role: title ? 'img' : undefined,
      focusable: 'false',
      'data-icon': name,
    },
    title ? React.createElement('title', null, title) : null,
    paths.map((p, i) => React.createElement('path', { key: i, ...p }))
  );
}

export const iconNames = Object.keys(PATHS);

/**
 * An icon as a standalone SVG document — Insert → Icons draws it to a
 * picture from this. `colour` is the stroke, `#RRGGBB`; `size` the
 * document's own width and height.
 */
export function iconSvg(name, { colour = '#000000', strokeWidth = 1.7, size = 24 } = {}) {
  const paths = PATHS[name];
  if (!paths) return null;
  const stroke = /^#[0-9a-f]{6}$/i.test(colour) ? colour : '#000000';
  const attr = (k) => k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`);
  const body = paths.map(({ d, ...extra }) => `<path d="${d}"${Object.entries(extra).map(([k, v]) => ` ${attr(k)}="${v}"`).join('')}/>`).join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="${size}" height="${size}" fill="none" stroke="${stroke}" stroke-width="${strokeWidth}" stroke-linecap="round" stroke-linejoin="round">${body}</svg>`;
}

export default Icon;
