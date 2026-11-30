// Where presses and shortcuts are listened for while a window records
// (ipc.js, capture.pointer): Office's own app windows, the ones the window
// manager opened (windows.js, isAppWindow), and in each only while it is on
// screen. A helper window Office keeps hidden (a print being laid out, a
// picture of an equation, a web page read for a picture, a notice) is never
// listened to, and neither is an app window while it is hidden or minimized:
// nothing that reaches such a window is a press anyone saw in the recording.
//
// Kept apart from ipc.js, which needs Electron, so the choice is checked on
// its own (tests/video-actions.test.js).

/** Whether a window is on screen now: not closed, not hidden, not minimized. */
export const onScreen = (w) => !w.isDestroyed() && w.isVisible() && !w.isMinimized();

/**
 * Listen in each of `all` (BrowserWindow.getAllWindows()) that `isAppWindow`
 * says is one of Office's app windows: `press(w, input)` for a mouse press and
 * `key(w, input)` for a key, each only while `w` is on screen. Answers the
 * listeners put on, as [webContents, event, fn], to be taken off when the
 * recording stops. Without `isAppWindow` nothing is listened to.
 *
 * @param {{ all: object[], isAppWindow: (w: object) => boolean, press: Function, key: Function }} o
 */
export function listenForPresses({ all, isAppWindow, press, key }) {
  const listeners = [];
  if (typeof isAppWindow !== 'function') return listeners;
  for (const w of all || []) {
    if (w.isDestroyed() || !isAppWindow(w)) continue;
    const wc = w.webContents;
    const fn = (_e, input) => {
      if (input?.type !== 'mouseDown' || !onScreen(w)) return;
      press(w, input);
    };
    wc.on('input-event', fn);
    listeners.push([wc, 'input-event', fn]);
    const keyFn = (_e, input) => {
      if (!onScreen(w)) return;
      key(w, input);
    };
    wc.on('before-input-event', keyFn);
    listeners.push([wc, 'before-input-event', keyFn]);
  }
  return listeners;
}
