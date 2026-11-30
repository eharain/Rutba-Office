// The picture in Image, on paper.
//
// What prints is the picture as it stands, every layer and edit drawn, the
// same as an export would write: the window hands those bytes to the main
// process, which holds them for the print window to draw.
//
// The sizes (B13). Fit to the page makes the picture as large as the sheet
// takes, its shape kept, but no larger than its own size, so a small picture
// is not blown up and printed soft. Fill the page makes it as large as the
// sheet takes whatever its size. Actual size prints it at its own size, its
// pixels at the pixels to the inch the file says it was made at (96 when it
// says nothing): on one sheet when it fits, and cut across as many as it
// needs when it does not, to be laid edge to edge. The photo sizes (10 by 15
// cm and the rest) print it at that size, as a print shop would.

import { tn } from '@rutba/office-ui/messages';
import { pageHtml, pictureSheets, posterSheets, photoSheet, tilesFor, MOST_TILES, PHOTO_SIZES_MM } from '../../print-page.js';

/** The sizes the print dialog offers, in the order it offers them. */
export const IMAGE_PRINT_SIZES = ['fit', 'fill', 'actual', ...Object.keys(PHOTO_SIZES_MM)];

/** How many sheets the picture takes at this size on this paper. */
export function imageSheets({ width, height, ppi = null, size = 'fit', options = {} } = {}) {
  return size === 'actual' ? tilesFor({ width, height, ppi, options }).sheets : 1;
}

/**
 * The page for the picture. `url` is where the main process holds its bytes,
 * `width` and `height` its pixels, `ppi` the pixels to the inch its file says,
 * `size` one of IMAGE_PRINT_SIZES. Throws, saying how many sheets, when its
 * own size would take more sheets than anyone means.
 */
export function imagePrintHtml({ url, width, height, ppi = null, name = '', size = 'fit', options = {}, lang = 'en', dir = 'ltr' } = {}) {
  if (size === 'actual') {
    const poster = posterSheets({ url, width, height, ppi, options });
    if (poster.tooMany) {
      throw new Error(tn(poster.sheets, 'image.print.actual-size-picture', { most: MOST_TILES }));
    }
    return pageHtml({ title: name, options, css: poster.css, body: poster.body, lang, dir });
  }
  if (PHOTO_SIZES_MM[size]) {
    const photo = photoSheet({ url, width, height, size, options });
    return pageHtml({ title: name, options, css: photo.css, body: photo.body, lang, dir });
  }
  const sheet = pictureSheets({ pictures: [{ url, name, width, height, ppi }], perPage: 1, enlarge: size === 'fill', options });
  return pageHtml({ title: name, options, css: sheet.css, body: sheet.body, lang, dir });
}
