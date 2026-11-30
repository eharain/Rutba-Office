// Video's audio library (owner, D-2026-11-22-10: "the audio library is a list
// of locally added files or remote playable audios and videos only nothing
// more than that").
//
// It is a list and nothing else: each entry is a sound or video file on this
// computer, or the address of one that plays from the web. An entry goes onto
// the timeline as sound. The list is kept with the person's settings, not in
// a project, so it is there for every project on this computer.
//
// This file is the list's own logic, with no window in it, so a test reads it.

/** The settings key the list is kept under. */
export const AUDIO_LIBRARY_KEY = 'video.audioLibrary';

/** The file endings that play as sound: sound files, and video files for their sound. */
export const SOUND_ENDINGS = ['mp3', 'm4a', 'aac', 'wav', 'flac', 'ogg', 'opus'];
export const VIDEO_ENDINGS = ['mp4', 'm4v', 'mov', 'webm', 'mkv', 'ogv'];
export const PLAYABLE_ENDINGS = [...SOUND_ENDINGS, ...VIDEO_ENDINGS];

/** A path's or an address's ending, in small letters, without its dot. */
export function endingOf(name) {
    const clean = String(name || '').split(/[?#]/)[0];
    const m = /\.([A-Za-z0-9]{1,5})$/.exec(clean);
    return m ? m[1].toLowerCase() : '';
}

/** What a file or an address plays as by its ending: 'audio', 'video' or null. */
export function playableKind(name) {
    const e = endingOf(name);
    if (SOUND_ENDINGS.includes(e)) return 'audio';
    if (VIDEO_ENDINGS.includes(e)) return 'video';
    return null;
}

/** A file's name without its folders. */
export const baseName = (p) => String(p || '').split(/[\\/]/).filter(Boolean).pop() || '';

/**
 * Why an address cannot be an entry, or null: only https addresses are
 * fetched, as with a web page used as a picture source. `allowLoopback` is
 * for the checks' own local server.
 */
export function refuseAddress(raw, { allowLoopback = false } = {}) {
    let u;
    try { u = new URL(String(raw || '').trim()); } catch { return 'not-an-address'; }
    if (u.protocol === 'https:') return null;
    if (allowLoopback && u.protocol === 'http:' && u.hostname === '127.0.0.1') return null;
    return 'not-https';
}

/** The name an address is listed by: its file's name, else its host. */
export function addressName(raw) {
    try {
        const u = new URL(String(raw).trim());
        let last = u.pathname.split('/').filter(Boolean).pop() || '';
        try { last = decodeURIComponent(last); } catch { /* kept as it is written */ }
        return last || u.hostname;
    } catch {
        return String(raw || '');
    }
}

const sameFile = (a, b) => String(a).replace(/\\/g, '/').toLowerCase() === String(b).replace(/\\/g, '/').toLowerCase();

/** The list as it was kept, with anything that is not an entry left out. */
export function normaliseLibrary(raw) {
    const out = [];
    const seen = new Set();
    for (const e of Array.isArray(raw) ? raw : []) {
        if (!e || typeof e !== 'object' || !e.id || seen.has(e.id)) continue;
        if (e.kind === 'file' && typeof e.path === 'string' && e.path) {
            out.push({ id: String(e.id), kind: 'file', path: e.path, name: String(e.name || baseName(e.path)) });
        } else if (e.kind === 'remote' && typeof e.url === 'string' && !refuseAddress(e.url, { allowLoopback: true })) {
            out.push({ id: String(e.id), kind: 'remote', url: e.url, name: String(e.name || addressName(e.url)), ...(typeof e.file === 'string' && e.file ? { file: e.file } : {}) });
        } else continue;
        seen.add(String(e.id));
    }
    return out;
}

/** An id no entry of the list has. */
function freshId(list) {
    const taken = new Set(list.map((e) => e.id));
    let n = list.length + 1;
    while (taken.has(`a${n}`)) n += 1;
    return `a${n}`;
}

/**
 * Files from this computer added to the list. A file already listed is not
 * listed twice, and a file that is neither sound nor video is left out.
 * Answers { list, added: the new entries, skipped: the paths left out }.
 */
export function addFileEntries(list, paths) {
    let out = [...list];
    const added = [];
    const skipped = [];
    for (const p of Array.isArray(paths) ? paths : []) {
        if (!p || !playableKind(p)) { if (p) skipped.push(p); continue; }
        if (out.some((e) => e.kind === 'file' && sameFile(e.path, p))) continue;
        const entry = { id: freshId(out), kind: 'file', path: String(p), name: baseName(p) };
        out = [...out, entry];
        added.push(entry);
    }
    return { list: out, added, skipped };
}

/**
 * An address added to the list. Answers { list, entry }, or { list, error }
 * with 'not-an-address', 'not-https' or 'listed' and the list as it was.
 */
export function addRemoteEntry(list, address, { allowLoopback = false } = {}) {
    const url = String(address || '').trim();
    const error = refuseAddress(url, { allowLoopback });
    if (error) return { list, error };
    if (list.some((e) => e.kind === 'remote' && e.url === url)) return { list, error: 'listed' };
    const entry = { id: freshId(list), kind: 'remote', url, name: addressName(url) };
    return { list: [...list, entry], entry };
}

/** The list without one entry. Nothing on any timeline changes: a clip keeps its file. */
export const removeEntry = (list, id) => list.filter((e) => e.id !== id);

/** The list with the file a remote entry was fetched into remembered, so it is fetched once. */
export const rememberFile = (list, id, file) => list.map((e) => (e.id === id && e.kind === 'remote' ? { ...e, file } : e));

/**
 * Why an entry's sound could not be had, as the person is told it:
 *   'gone'   the file is not where it was;
 *   'fetch'  it could not be fetched from the web;
 *   'play'   it cannot be played on this computer.
 * And 'cancelled', which is the person's own doing and is not said.
 */
export const SOUND_PROBLEMS = ['gone', 'fetch', 'play'];

const soundProblem = (reason, cause = null) => Object.assign(new Error(reason), { reason, cause });

/**
 * An entry's file and its sound, decoded: its own file, or the one its
 * address is fetched into, once. Throws an error whose `reason` is one of
 * SOUND_PROBLEMS or 'cancelled'.
 *
 * The window's own doings are handed in, so a test reads this without one:
 *   exists(path) -> boolean          the file is there
 *   fetchRemote(url) -> { path }     the address fetched into a file
 *   decode(path) -> buffer | null    the file's sound; null or a throw when it has none that plays
 *   remember(path)                   the file an address was fetched into, to be kept with the entry
 *   forget(path)                     a load that failed is not kept, so the next asking reads the file again
 *   stopped() -> boolean             the person stopped the fetch
 *   folder                           the library's own folder for fetched sound (webAudioFolder)
 */
export async function entrySound(entry, { exists, fetchRemote, decode, remember = () => {}, forget = () => {}, stopped = () => false, folder = null } = {}) {
    let file = entry?.kind === 'remote' ? entry.file : entry?.path;
    if (entry?.kind === 'remote') {
        const have = Boolean(file && (await exists(file)));
        // A sound fetched before the library had a folder of its own sits
        // beside some project (B11): fetched again into the library folder,
        // so a later project never leans on another's folder. When the web
        // cannot be reached, the old file still plays.
        const astray = have && folder && !inFolder(file, folder);
        if (!have || astray) {
            let made = null;
            try {
                made = await fetchRemote(entry.url);
            } catch (err) {
                if (astray && !stopped()) return playable(file, decode, forget);
                throw soundProblem(stopped() ? 'cancelled' : 'fetch', err);
            }
            if (stopped()) throw soundProblem('cancelled');
            if (!made?.path) throw soundProblem('fetch');
            file = made.path;
            remember(file);
        }
    } else if (!(file && (await exists(file)))) {
        throw soundProblem('gone');
    }
    return playable(file, decode, forget);
}

/** A file's sound decoded, or the 'play' problem; a load that failed is not kept. */
async function playable(file, decode, forget) {
    let buffer = null;
    try { buffer = await decode(file); } catch { buffer = null; }
    if (!buffer) {
        forget(file);
        throw soundProblem('play');
    }
    return { file, buffer };
}

/** Whether a file is inside a folder (or one under it), either slash, any case. */
export function inFolder(file, folder) {
    const norm = (p) => String(p || '').replace(/[\\/]+/g, '/').replace(/\/$/, '').toLowerCase();
    const f = norm(folder);
    return Boolean(f) && norm(file).startsWith(`${f}/`);
}

/** The entries whose name holds `query`, any case. */
export function searchEntries(list, query) {
    const q = String(query || '').trim().toLowerCase();
    return q ? list.filter((e) => e.name.toLowerCase().includes(q)) : list;
}

/**
 * The one folder sound fetched from the web is kept in: the library is the
 * person's for every project, so its files are too, under their Music (else
 * their Videos) in the suite's own folder, never beside one project. `paths`
 * is what the shell says the person's folders are.
 */
export function webAudioFolder(paths, folder) {
    const sep = paths?.separator || '\\';
    return `${paths?.music || paths?.videos || ''}${sep}${folder}`;
}
