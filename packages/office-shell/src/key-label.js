// The keys a recording of the screen writes down (S31): a shortcut, as
// Ctrl+Shift+S, F2 or Alt+Down, so the film can show the one used and its
// dry run can be checked as text. What is typed is never written down: a
// letter, a figure or a sign pressed alone or with Shift is not a shortcut,
// nor is one made with AltGr (Ctrl and Alt together giving a sign), nor a
// key held down repeating. Pure, so a test reads it without Electron.

/** Keys that are a shortcut on their own: they move, open, close or confirm, and type nothing. */
const ALONE = new Set(['Escape', 'Enter', 'Tab', 'Delete', 'Insert', 'Home', 'End', 'PageUp', 'PageDown', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'ContextMenu']);

/** The keys that only change another. */
const MODIFIERS = new Set(['Control', 'Shift', 'Alt', 'AltGraph', 'Meta', 'OS', 'CapsLock', 'NumLock', 'ScrollLock', 'Fn']);

/** How a key is written in a shortcut. */
const NAMES = {
    ArrowUp: 'Up', ArrowDown: 'Down', ArrowLeft: 'Left', ArrowRight: 'Right', Escape: 'Esc', Delete: 'Del', Insert: 'Ins',
    PageUp: 'PgUp', PageDown: 'PgDn', ' ': 'Space', ContextMenu: 'Menu', Backspace: 'Backspace', Enter: 'Enter', Tab: 'Tab',
    Home: 'Home', End: 'End', '+': 'Plus',
};

const FUNCTION_KEY = /^F([1-9]|1[0-9]|2[0-4])$/;

/**
 * The shortcut a key press is, or null when it is no shortcut (typing).
 * `input` is Electron's before-input-event Input: { type, key, code,
 * control, alt, shift, meta, isAutoRepeat }.
 */
export function shortcutLabel(input, platform = 'win32') {
    if (!input || (input.type !== 'keyDown' && input.type !== 'rawKeyDown') || input.isAutoRepeat) return null;
    const key = String(input.key || '');
    if (!key || key === 'Unidentified' || key === 'Dead' || MODIFIERS.has(key)) return null;
    const ctrl = Boolean(input.control);
    const alt = Boolean(input.alt);
    const meta = Boolean(input.meta);
    const fn = FUNCTION_KEY.test(key);
    const single = [...key].length === 1;
    // AltGr is Ctrl and Alt together: a sign it gives is typing, a letter or figure with both is a shortcut.
    if (ctrl && alt && single && !/^[a-z0-9]$/i.test(key)) return null;
    if (!(ctrl || alt || meta || fn || ALONE.has(key))) return null;
    // A key that is neither one character nor named here (a media key, a dead key) is not written down.
    if (!single && !fn && !NAMES[key] && !ALONE.has(key)) return null;
    const parts = [];
    if (ctrl) parts.push(platform === 'darwin' ? 'Control' : 'Ctrl');
    if (alt) parts.push(platform === 'darwin' ? 'Option' : 'Alt');
    if (input.shift) parts.push('Shift');
    if (meta) parts.push(platform === 'darwin' ? 'Cmd' : 'Win');
    // A letter is written as on its key, whatever Shift or Caps Lock made of it.
    const code = String(input.code || '');
    let name = NAMES[key] || key;
    if (single && /^Key[A-Z]$/.test(code)) name = code.slice(3);
    else if (single && /^Digit[0-9]$/.test(code)) name = code.slice(5);
    else if (single) name = NAMES[key] || key.toUpperCase();
    parts.push(name);
    return parts.join('+');
}
