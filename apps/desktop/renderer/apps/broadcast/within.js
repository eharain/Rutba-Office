// A wait with an end to it (B235). A picture encoder on the graphics chip can
// fail to answer when it is asked to finish, and gives no error either: the end
// of a broadcast must not wait on it.

/** `promise`, waited for no longer than `ms`. True when it was done in time, however it ended. */
export function within(promise, ms) {
  let timer;
  const late = new Promise((resolve) => { timer = setTimeout(() => resolve(false), ms); });
  const done = Promise.resolve(promise).then(() => true, () => true);
  return Promise.race([done, late]).finally(() => clearTimeout(timer));
}
