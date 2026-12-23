// Words a person is asked to approve must be words they can see. This is the
// one rule for what an AI app gives: whatever does not show, or shows in
// another order than it is sent, is refused, so that what is read before the
// press is what goes.
//
// Urdu, Arabic, Persian and emoji write with a few characters of that kind
// (the joiners, the direction marks, the variation selectors). One on its own
// is kept; two or more together are not, except where an emoji is made so.

/** The three flags written with tag characters: England, Scotland and Wales. */
const FLAGS = /\u{1F3F4}\u{E0067}\u{E0062}(?:\u{E0065}\u{E006E}\u{E0067}|\u{E0073}\u{E0063}\u{E0074}|\u{E0077}\u{E006C}\u{E0073})\u{E007F}/gu;
/** An emoji's own join: shown as a picture (U+FE0F), then joined to the next picture. */
const EMOJI_JOIN = /(?<=\p{Extended_Pictographic})\uFE0F\u200D(?=\p{Extended_Pictographic})/gu;
/** Kept one at a time. */
const SINGLY = '\\u061C\\u180B-\\u180D\\u180F\\u200C-\\u200F\\uFE00-\\uFE0F';
/** Controls (a tab and a new line aside), line separators and the characters that turn words round. */
const CONTROLS = /[\u0000-\u0008\u000B-\u001F\u007F-\u009F\u2028\u2029\u202A-\u202E\u2066-\u2069\uFFF9-\uFFFB]/u;
/** Every other character that is there and draws nothing. */
const NOTHING_DRAWN = new RegExp(`(?![${SINGLY}])\\p{Default_Ignorable_Code_Point}`, 'u');
const RUN = new RegExp(`[${SINGLY}]{2,}`, 'u');

const unseenInText = (value) => {
  const shown = value.replace(/\r\n/g, '\n').replace(FLAGS, '*').replace(EMOJI_JOIN, '*');
  const found = shown.match(CONTROLS) || shown.match(NOTHING_DRAWN) || shown.match(RUN);
  return found ? `U+${found[0].codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}` : null;
};

/** The first character in `value` that would not be seen, as "U+200B", or null. Lists and records are looked through, names too. */
export function unseenIn(value) {
  if (typeof value === 'string') return unseenInText(value);
  if (!value || typeof value !== 'object') return null;
  for (const [key, inside] of Object.entries(value)) {
    const found = unseenInText(key) || unseenIn(inside);
    if (found) return found;
  }
  return null;
}

/** Refused, with the reason, where `value` holds anything that would not be seen. */
export function refuseUnseen(value) {
  const found = unseenIn(value);
  if (!found) return;
  throw Object.assign(new Error(`The words hold characters that do not show, or change the order words are shown in (${found}), so nothing was done with them. Take them out: the person has to see exactly what they approve.`), { refusal: true });
}
