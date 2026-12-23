// The computer held awake while a window is on air or recording (B134). A
// computer left alone puts its screen out and then sleeps, and either ends a
// broadcast or a recording. Electron's powerSaveBlocker is the only means
// used: it is a request that lasts as long as it is held, and no setting of
// the system is changed. It does not stop a lid being closed or a battery
// running flat.
//
// A window asks for itself (capture.awake), and what it asked for is let go
// on every way out: when it says it is over, when it closes, when its page
// crashes, and when its page is loaded again. The updates service reads
// `busy` from here too, so that its notice waits (S51).

/** The kinds: a picture going out or being recorded keeps the screen on, a sound alone only keeps the computer from sleeping. */
const KINDS = { picture: 'prevent-display-sleep', sound: 'prevent-app-suspension' };

/** The computer's own, from Electron's two modules (ipc.js gives them; no Electron is loaded here, so this is tested in Node). */
export const powerOf = ({ powerMonitor, powerSaveBlocker }) => ({
  kind: 'system',
  start: (type) => powerSaveBlocker.start(type),
  stop: (id) => powerSaveBlocker.stop(id),
  onBattery: () => powerMonitor.isOnBatteryPower(),
  whenOnBattery: (fn) => powerMonitor.on('on-battery', fn),
});

/**
 * @param {object} [o]
 * @param {ReturnType<typeof powerOf>} [o.power]
 * @param {(win: any) => void} [o.tell]  a window's hold went onto the battery after it began
 */
export function createAwake({ power = null, tell = () => {} } = {}) {
  /** win -> { win, kind, id, said, let } */
  const holds = new Map();
  const heard = new Set();
  let listening = false;
  let say = tell;
  let current = power;

  const changed = () => { for (const fn of heard) { try { fn(holds.size > 0); } catch { /* the listener's own */ } } };
  const quietly = (fn, other = null) => { try { return fn(); } catch { return other; } };

  const release = (win) => {
    const h = holds.get(win);
    if (!h) return;
    holds.delete(win);
    if (h.id !== null) quietly(() => current.stop(h.id));
    h.let();
    changed();
  };

  /** Let go when the window closes, its page crashes, or its page is loaded again (a new page asks for itself). */
  const watch = (win) => {
    const gone = () => release(win);
    const contents = win.webContents;
    win.once?.('closed', gone);
    contents?.once?.('render-process-gone', gone);
    contents?.once?.('did-navigate', gone);
    return () => {
      quietly(() => win.removeListener?.('closed', gone));
      quietly(() => contents?.removeListener?.('render-process-gone', gone));
      quietly(() => contents?.removeListener?.('did-navigate', gone));
    };
  };

  const listen = () => {
    if (listening) return;
    listening = true;
    quietly(() => current.whenOnBattery(() => {
      for (const h of holds.values()) if (!h.said) { h.said = true; quietly(() => say(h.win)); }
    }));
  };

  return {
    /**
     * What a window needs just now: 'picture', 'sound', or nothing.
     * @returns {{ held: string | null, battery: boolean }}  battery: this hold is on the battery, answered once for each hold
     */
    set(win, kind = null) {
      if (!win || win.isDestroyed?.()) return { held: null, battery: false };
      if (!KINDS[kind]) { release(win); return { held: null, battery: false }; }
      let h = holds.get(win);
      if (h && h.kind === kind) return { held: kind, battery: false };
      const id = quietly(() => current.start(KINDS[kind]));
      if (h) {
        // The new one is held before the old one goes, so there is no moment without.
        if (h.id !== null) quietly(() => current.stop(h.id));
        Object.assign(h, { kind, id });
      } else {
        h = { win, kind, id, said: false, let: watch(win) };
        holds.set(win, h);
        listen();
        changed();
      }
      const battery = !h.said && Boolean(quietly(() => current.onBattery(), false));
      if (battery) h.said = true;
      return { held: kind, battery };
    },

    /** Whether any window is on air or recording. */
    busy: () => holds.size > 0,
    /** What is held, for a check. */
    held: () => [...holds.values()].map((h) => h.kind),
    /** Told when the first window begins, or any lets go. */
    onChange(fn) { heard.add(fn); return () => heard.delete(fn); },
    /** How a window is told of the battery and the computer's own power (ipc.js); a check run has put a stand-in in its place before that (machine-fakes.js), and it stays. */
    use({ power: next, system, tell: how } = {}) { current = next || current || system || null; if (how) say = how; },
  };
}

/** One for the run. */
export const awake = createAwake();
