// What the picture sent back to the guests may take while a broadcast goes out.
// Both go up the same line. WebRTC makes that picture smaller by itself when the
// line is full, but only once it is full, and by then the broadcast has been
// lowered and takes minutes to climb back. So the picture is kept modest from
// the moment the broadcast is on air, not only once it is short of room:
// measured with three guests on a line that fell to 4000 kb/s, making it small
// after the broadcast had been lowered gained nothing. The guests' sound is
// left as it is.
//
// Rules only: handed what the broadcast says of itself (live:status). The
// meeting's own connections do the sending (meeting/mesh.js, fit).

/**
 * The most the picture to each guest takes while a broadcast is on air, in
 * kb/s: a picture 640 wide, enough to see oneself in the programme. On a busy
 * computer the encoder sends up to twice what it is asked for, so three guests
 * at 500 still took over 2500 of the line, and at 250 about 1000.
 */
export const ON_AIR = 250;

/** The most the guests' picture may take, or null for no limit. */
export const feedLimit = (status) => (status?.live ? ON_AIR : null);
